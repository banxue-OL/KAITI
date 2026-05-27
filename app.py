from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import sqlite3
import time
import requests
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import re
from fuzzywuzzy import fuzz
import asyncio
import aiohttp

# ===================== 基础配置 =====================
AI_API_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
AI_API_KEY = "sk-ded5355d1f9041709f4e78dd19af5f16"
AI_MODEL = "qwen-turbo"

OPENALEX_API = "https://api.openalex.org/works"
CROSSREF_API = "https://api.crossref.org/works"
CORE_API = "https://api.core.ac.uk/v3/search/works"
PUBSCHOLAR_API = "https://pubscholar.cn/api/search"
# ==================================================

app = Flask(__name__)
CORS(app)
DB_FILE = os.path.join(os.path.dirname(__file__), "kaiti_code.db")
sync_session = requests.Session()
sync_session.timeout = 10

# 首页路由
@app.route('/')
def index():
    return send_file(os.path.join(os.path.dirname(__file__), "index.html"))

# 初始化数据库
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS code_list
                 (code TEXT PRIMARY KEY, code_type TEXT, max_times INTEGER, used_times INTEGER, expire_ts INTEGER)''')
    c.execute('''CREATE TABLE IF NOT EXISTS device_bind
                 (code TEXT PRIMARY KEY, fingerprint TEXT, bind_ts INTEGER)''')
    conn.commit()
    conn.close()

init_db()

def get_now_ts():
    return int(time.time())

# 激活码校验逻辑（原样保留）
def check_code(code, fingerprint):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    now_ts = get_now_ts()

    c.execute("SELECT code_type, max_times, used_times, expire_ts FROM code_list WHERE code=?", (code,))
    code_data = c.fetchone()
    if not code_data:
        conn.close()
        return {"status": 0, "msg": "激活码不存在"}
    
    code_type, max_times, used_times, expire_ts = code_data

    if code_type != "pro" and now_ts > expire_ts:
        conn.close()
        return {"status": 0, "msg": "激活码已过期"}

    if used_times >= max_times:
        conn.close()
        return {"status": 0, "msg": "使用次数已用完"}

    c.execute("SELECT fingerprint FROM device_bind WHERE code=?", (code,))
    bind_data = c.fetchone()
    if bind_data:
        if bind_data[0] != fingerprint:
            conn.close()
            return {"status": 0, "msg": "该激活码已绑定其他设备"}
    else:
        c.execute("INSERT INTO device_bind (code, fingerprint, bind_ts) VALUES (?, ?, ?)",
                  (code, fingerprint, now_ts))
        conn.commit()

    conn.close()
    return {
        "status": 1,
        "msg": "激活成功",
        "code_type": code_type,
        "remain": max_times - used_times
    }

# AI统一调用入口 + 格式清洗
def common_ai_call(prompt):
    headers = {
        "Authorization": f"Bearer {AI_API_KEY}",
        "Content-Type": "application/json"
    }
    try:
        res = sync_session.post(
            AI_API_URL,
            headers=headers,
            json={
                "model": AI_MODEL,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0.1,
                "max_tokens": 12000
            },
            timeout=180
        )
        
        if res.status_code != 200:
            return {"status": 0, "msg": f"AI调用失败：{res.text}"}
            
        rep = res.json()
        if "choices" not in rep or not rep["choices"]:
            return {"status": 0, "msg": "AI返回格式异常"}
            
        content = rep["choices"][0]["message"]["content"]
        content = content.replace("**", "").replace("\"", "").replace("'", "").replace("#", "").replace("*", "").replace("```","").strip()
        return {"status": 1, "content": content}
    except Exception as e:
        return {"status": 0, "msg": f"AI调用失败：{str(e)}"}

# ===================== 多数据源检索（已修复异步错误） =====================
async def search_openalex(query, limit=50):
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=30)) as session:
        try:
            params = {
                "search": query,
                "filter": "type:journal-article,from_publication_date:2021-01-01",
                "per_page": limit,
                "sort": "relevance_score:desc",
                "mailto": "test@qq.com"
            }
            async with session.get(OPENALEX_API, params=params) as res:
                if res.status != 200:
                    return []
                data = await res.json()
                results = []
                for item in data.get("results", []):
                    if not item.get("doi"):
                        continue
                    results.append({
                        "doi": item["doi"].replace("https://doi.org/", ""),
                        "title": item.get("title", ""),
                        "authors": ", ".join([f"{a['family_name']} {a['given_name']}" for a in item.get("authorships", [])[:3]]),
                        "journal": item.get("host_venue", {}).get("display_name", ""),
                        "year": item.get("publication_year", ""),
                        "citations": item.get("cited_by_count", 0),
                        "is_core": item.get("host_venue", {}).get("is_oa", False),
                        "abstract": item.get("abstract", ""),
                        "source": "openalex"
                    })
                return results
        except Exception:
            return []

async def verify_crossref(doi):
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=10)) as session:
        try:
            async with session.get(f"{CROSSREF_API}/{doi}") as res:
                return res.status == 200
        except Exception:
            return False

async def check_core(doi):
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=10)) as session:
        try:
            params = {"q": f"doi:{doi}", "limit": 1}
            async with session.get(CORE_API, params=params) as res:
                if res.status != 200:
                    return False
                data = await res.json()
                return data.get("totalHits", 0) > 0
        except Exception:
            return False

async def search_pubscholar(query, limit=30):
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=15)) as session:
        try:
            params = {
                "q": query,
                "type": "journal",
                "start_year": 2021,
                "end_year": 2026,
                "page": 1,
                "size": limit
            }
            async with session.get(PUBSCHOLAR_API, params=params) as res:
                if res.status != 200:
                    return []
                data = await res.json()
                results = []
                for item in data.get("data", {}).get("list", []):
                    if not item.get("doi"):
                        continue
                    results.append({
                        "doi": item["doi"],
                        "title": item.get("title", ""),
                        "authors": ", ".join([a["name"] for a in item.get("authors", [])[:3]]),
                        "journal": item.get("journal", ""),
                        "year": item.get("year", ""),
                        "citations": item.get("cited_count", 0),
                        "is_core": item.get("is_core", False),
                        "abstract": item.get("abstract", ""),
                        "source": "pubscholar"
                    })
                return results
        except Exception:
            return []

async def calculate_trust_score(paper):
    score = 0
    if await verify_crossref(paper["doi"]):
        score += 40
    else:
        return 0
    if await check_core(paper["doi"]):
        score += 20
    if paper["source"] == "pubscholar":
        score += 20
    if paper["citations"] > 10:
        score += 10
    if paper["is_core"]:
        score += 10
    return score

# ===================== 真实参考文献生成 =====================
def generate_real_references(varX, varY, count=20):
    async def main():
        openalex_papers = await search_openalex(f"{varX} {varY}", limit=50)
        pubscholar_papers = await search_pubscholar(f"{varX} {varY}", limit=30)
        all_papers = openalex_papers + pubscholar_papers

        seen_dois = set()
        unique_papers = []
        for paper in all_papers:
            if paper["doi"] not in seen_dois:
                seen_dois.add(paper["doi"])
                unique_papers.append(paper)

        scores = await asyncio.gather(*[calculate_trust_score(p) for p in unique_papers])
        trusted = []
        for p, s in zip(unique_papers, scores):
            if s >= 60:
                p["trust_score"] = s
                trusted.append(p)

        trusted.sort(key=lambda x: x["trust_score"], reverse=True)

        cn = []
        en = []
        for p in trusted:
            if p["source"] == "pubscholar" or any('\u4e00' <= c <= '\u9fff' for c in p["title"]):
                cn.append(p)
            else:
                en.append(p)

        final = cn[:12] + en[:8]
        refs = []
        for i, p in enumerate(final):
            ref_line = f"[{i+1}] {p['authors']}. {p['title']}[J]. {p['journal']}, {p['year']}."
            ref_line += f' <a href="https://doi.org/{p["doi"]}" target="_blank">点击查看原文（可信度{p["trust_score"]}分）</a>'
            refs.append(ref_line)

        return {"status": 1, "content": "\n".join(refs), "papers": final}

    return asyncio.run(main())

# ===================== 基于真实文献写综述 =====================
def generate_literature_review(varX, varY, papers):
    if not papers or len(papers) < 10:
        return {"status": 0, "msg": "文献数量不足"}
    ctx = "\n".join([f"文献{i+1}：{p['title']}\n摘要：{p['abstract'][:500]}" for i, p in enumerate(papers[:15])])
    prompt = f"""
请基于以下真实文献，撰写《{varX}对{varY}的影响研究》标准文献综述。
严格分三大块：国外研究现状、国内研究现状、研究述评。
每块不少于300字，总字数1200字以上。
内容必须基于真实文献，自动标注引用[1][2]。

参考文献摘要：
{ctx}
"""
    return common_ai_call(prompt)

# ===================== 完整开题报告 =====================
def generate_full_thesis(topic, school, varX, varY):
    ref_result = generate_real_references(varX, varY, 20)
    if ref_result["status"] != 1:
        return ref_result
    review = generate_literature_review(varX, varY, ref_result["papers"])
    if review["status"] != 1:
        return review

    base = common_ai_call(f"""
写一份硕士开题报告，题目：{topic}，院校：{school}，变量X：{varX}，Y：{varY}。
包含：研究背景、研究意义、研究内容、研究方法、创新点、难点。
学术化、结构清晰、3000字左右。
""")

    if base["status"] != 1:
        return base

    full = f"{base['content']}\n\n2. 国内外文献综述\n{review['content']}"
    return {"status": 1, "content": full, "refs": ref_result["content"]}

# ===================== Word导出 =====================
def create_academic_word(school, title, content, refs):
    doc = Document()
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.4)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)

    normal = doc.styles['Normal']
    normal.font.name = "宋体"
    normal.font.size = Pt(12)
    normal.paragraph_format.first_line_indent = Cm(0.74)
    normal.paragraph_format.line_spacing = Pt(26)

    doc.add_heading(title, level=1).alignment = WD_ALIGN_PARAGRAPH.CENTER

    for line in content.split("\n"):
        line = line.strip()
        if not line: continue
        if line.startswith(("一、","二、","三、","四、","五、")):
            p = doc.add_heading(line, level=1)
            p.runs[0].font.size = Pt(16)
            p.runs[0].bold = True
        elif line.startswith(("1.","2.","3.","4.","5.")) and len(line)<60:
            p = doc.add_heading(line, level=2)
            p.runs[0].font.size = Pt(14)
            p.runs[0].bold = True
        else:
            doc.add_paragraph(line)

    doc.add_page_break()
    doc.add_heading("参考文献", level=1)
    for r in refs.split("\n"):
        r = r.strip()
        if len(r)>10:
            clean = r.split("<a href")[0].strip()
            doc.add_paragraph(clean)

    fn = os.path.join(os.path.dirname(__file__), f"{title}.docx")
    doc.save(fn)
    return fn

# ===================== 接口 =====================
@app.route("/api/activate", methods=["POST"])
def activate():
    d = request.json
    return jsonify(check_code(d.get("code"), d.get("fingerprint")))

@app.route("/api/generate", methods=["POST"])
def generate():
    data = request.json
    type = data.get("type", "")
    varX = data.get("x", "")
    varY = data.get("y", "")
    topic = data.get("title", "")
    school = data.get("school", "")
    prompt = data.get("prompt", "")

    if type == "ref" and varX and varY:
        return jsonify(generate_real_references(varX, varY, 20))
    elif topic and varX and varY and school:
        return jsonify(generate_full_thesis(topic, school, varX, varY))
    elif prompt:
        return common_ai_call(prompt)
    return jsonify({"status":0, "msg":"请求内容为空，请填写完整信息"})

@app.route("/api/download", methods=["POST"])
def download():
    try:
        d = request.json
        f = create_academic_word(
            d.get("school","某某大学"), 
            d.get("title","开题报告"), 
            d.get("content",""), 
            d.get("refs","")
        )
        return send_file(f, as_attachment=True)
    except Exception as e:
        return jsonify({"status":0,"msg":f"导出失败：{str(e)}"}),500

# 激活码
def add_code(code, t, mt, ed):
    now = get_now_ts()
    et = 9999999999 if t=="pro" else now+ed*86400
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR IGNORE INTO code_list VALUES (?,?,?,0,?)", (code,t,mt,et))
    conn.commit()
    conn.close()

add_code("NEICE-50",    "test", 50, 7)
add_code("JICHU-1",     "base", 1, 30)
add_code("SHENGJI-10",  "pro",  10, 0)
add_code("ApolloAdmin2026", "admin", 9999, 0)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)