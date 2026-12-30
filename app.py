#!/usr/bin/env python3
"""铁标 IRONBID Agent — 招标文件解读智能体（展示版）

零依赖：纯 Python 标准库。启动：python3 app.py [--port 8765]
上传 docx/md/txt 招标文件，自动提取响应清单、否决级风险、时间节点与答疑池。
解析与勾选符号还原逻辑源自 bid-reader v1.0.2（同作者）。
"""
import argparse, csv, io, json, re, zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CHECKED = {"F0FE","F052","F0FD","F0FC","F078","F054","00FE"}
UNCHECKED = {"F0A8","F06F","F0A1","F071","00A8","F0A3"}
FONT_CHECKED = {"wingdings 2": {"0052","0050","0051","0053"}}
FONT_UNCHECKED = {"wingdings 2": {"00A3"}}

CATEGORIES = [
    ("资格要求", r"资格|法人|营业执照|注册资本|业绩|建造师|社保|失信|联合体|财务报告|资质"),
    ("否决/废标", r"否决|废标|无效投标|不予受理|取消.{0,4}资格|作废"),
    ("时间节点", r"\d{4}年\d{1,2}月\d{1,2}日|截止|开标|报名|踏勘|答疑|有效期|工期|供货期"),
    ("保证金", r"保证金|保函"),
    ("报价规则", r"报价|限价|基准价|大写金额|单价|总价|付款|预付款|尾款|违约金"),
    ("文件编制", r"正本|副本|密封|签字|盖章|格式|装订|电子版|U盘"),
    ("评审评分", r"评标|评审|得分|扣.{0,3}分|商务分|技术分|综合评估|最低投标价"),
    ("实质性要求", r"实质性|星号|负偏离|必须|不得|严禁"),
]
REJECT_RE = re.compile(r"否决|废标|无效|不予受理|取消.{0,4}资格|作废标|不得参加|不得进入")
MUST_RE = re.compile(r"必须|不得|应当|须|严禁|不少于|不超过|不低于|不高于")
DATE_RE = re.compile(r"\d{4}年\d{1,2}月\d{1,2}日(?:\d{1,2}时\d{0,2}分?)?")
MONEY_RE = re.compile(r"(?:保证金|限价)[^。；]{0,20}?(\d+(?:\.\d+)?)\s*(万元|元|%)")

def norm(s): return re.sub(r"[ \t]+", " ", s.replace("\u3000"," ").replace("\xa0"," ")).strip()

def para_text(p):
    out = []
    for el in p.iter():
        if el.tag == W+"t" and el.text: out.append(el.text)
        elif el.tag == W+"sym":
            font = (el.get(W+"font") or "").lower(); code = (el.get(W+"char") or "").upper()
            if code in CHECKED or code in FONT_CHECKED.get(font, set()): out.append("[V]")
            elif code in UNCHECKED or code in FONT_UNCHECKED.get(font, set()): out.append("[_]")
            elif code: out.append(f"[?{code}]")
    return norm("".join(out))

def read_docx(data: bytes):
    z = zipfile.ZipFile(io.BytesIO(data))
    root = ET.fromstring(z.read("word/document.xml"))
    lines, ti = [], 0
    body = root.find(W+"body")
    for child in body:
        if child.tag == W+"p":
            t = para_text(child)
            if t: lines.append((f"P{len(lines)+1}", t))
        elif child.tag == W+"tbl":
            ti += 1
            for ri, row in enumerate(child.findall(W+"tr"), 1):
                cells = [para_text(p) for p in row.iter(W+"p")]
                t = norm(" | ".join(c for c in cells if c))
                if t: lines.append((f"T{ti}.R{ri}", t))
    return lines

def read_text(data: bytes):
    for enc in ("utf-8-sig", "gb18030"):
        try: text = data.decode(enc); break
        except UnicodeDecodeError: continue
    else: text = data.decode("utf-8", "replace")
    return [(f"L{i+1}", norm(l)) for i, l in enumerate(text.splitlines()) if norm(l)]

def analyze(lines, filename):
    items, seen = [], set()
    for loc, text in lines:
        if len(text) < 8 or text.startswith("#"): continue
        cats = [name for name, pat in CATEGORIES if re.search(pat, text)]
        if not cats: continue
        key = text[:60]
        if key in seen: continue
        seen.add(key)
        level = "否决级" if REJECT_RE.search(text) else ("重要" if MUST_RE.search(text) else "一般")
        items.append({"loc": loc, "category": cats[0], "categories": cats,
                      "level": level, "text": text,
                      "dates": DATE_RE.findall(text)})
    # 答疑池：同类数值多处不一致（保证金/限价）、业绩连接词冲突
    qa = []
    money = {}
    for loc, text in lines:
        for m in MONEY_RE.finditer(text):
            kind = "保证金" if "保证金" in text[max(0,m.start()-6):m.start()+4] else "限价"
            money.setdefault(kind, {}).setdefault(m.group(1)+m.group(2), []).append(loc)
    for kind, vals in money.items():
        if len(vals) > 1:
            detail = "；".join(f"{v}（{'、'.join(l)}）" for v, l in vals.items())
            qa.append({"type": f"{kind}数值不一致", "detail": detail,
                       "rule": "R-01/R-11 示例：门槛按高响应并进答疑池请招标人书面澄清"})
    has_or = [l for l,t in lines if "业绩" in t and "或" in t]
    has_and = [l for l,t in lines if "业绩" in t and "同时" in t]
    if has_or and has_and:
        qa.append({"type": "业绩条件连接词不一致（或/且）",
                   "detail": f"一处写“或”（{'、'.join(has_or)}），另一处要求同时满足（{'、'.join(has_and)}）",
                   "rule": "R-01 扩展示例：按两个条件同时满足准备，并进答疑池澄清"})
    timeline = [{"loc": i["loc"], "dates": i["dates"], "text": i["text"]}
                for i in items if i["dates"]]
    stats = {"lines": len(lines), "items": len(items),
             "reject": sum(1 for i in items if i["level"]=="否决级"),
             "important": sum(1 for i in items if i["level"]=="重要"),
             "timeline": len(timeline), "qa": len(qa)}
    return {"filename": filename, "stats": stats, "items": items,
            "timeline": timeline, "qa": qa}

def to_markdown(r):
    s = r["stats"]
    out = [f"# 铁标 IRONBID 解读报告：{r['filename']}", "",
           f"解析 {s['lines']} 行，响应清单 {s['items']} 条，其中否决级 {s['reject']} 条、"
           f"重要 {s['important']} 条；时间节点 {s['timeline']} 条；答疑池 {s['qa']} 条。", "",
           "## 响应清单", "", "| 出处 | 类别 | 级别 | 条目 |", "|---|---|---|---|"]
    for i in r["items"]:
        out.append(f"| {i['loc']} | {i['category']} | {i['level']} | {i['text']} |")
    out += ["", "## 答疑池", ""]
    out += [f"- **{q['type']}**：{q['detail']}。处理：{q['rule']}" for q in r["qa"]] or ["- 无"]
    out += ["", "> 本报告由铁标 IRONBID Agent 展示版生成，条目出处可回源文件核查；"
            "完整规则库与人工复核见商业版。"]
    return "\n".join(out)

def to_csv(r):
    buf = io.StringIO(); w = csv.writer(buf)
    w.writerow(["出处","类别","级别","条目","日期"])
    for i in r["items"]:
        w.writerow([i["loc"], i["category"], i["level"], i["text"], "、".join(i["dates"])])
    return buf.getvalue()

def parse_multipart(body: bytes, ctype: str):
    m = re.search(r"boundary=([^;]+)", ctype)
    if not m: return None, None
    boundary = m.group(1).strip().strip('"').encode()
    for part in body.split(b"--"+boundary):
        if b"filename=" not in part: continue
        head, _, data = part.partition(b"\r\n\r\n")
        fn = re.search(rb'filename="([^"]*)"', head)
        name = fn.group(1).decode("utf-8","replace") if fn else "upload"
        return name, data.rstrip(b"\r\n-")
    return None, None

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def send_bytes(self, data, ctype, code=200):
        self.send_response(code); self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data))); self.end_headers()
        self.wfile.write(data)
    def do_GET(self):
        if self.path in ("/", "/index.html"):
            self.send_bytes((ROOT/"index.html").read_bytes(), "text/html; charset=utf-8")
        elif self.path == "/api/demo":
            p = ROOT/"examples"/"示例招标文件-虚构脱敏.md"
            r = analyze(read_text(p.read_bytes()), p.name)
            self.send_bytes(json.dumps(r, ensure_ascii=False).encode(), "application/json; charset=utf-8")
        else: self.send_bytes(b"not found", "text/plain", 404)
    def do_POST(self):
        body = self.rfile.read(int(self.headers.get("Content-Length", 0)))
        if self.path == "/api/analyze":
            name, data = parse_multipart(body, self.headers.get("Content-Type",""))
            if not data:
                return self.send_bytes(json.dumps({"error":"没有收到文件"}).encode(),
                                       "application/json; charset=utf-8", 400)
            try:
                lines = read_docx(data) if name.lower().endswith(".docx") else read_text(data)
                r = analyze(lines, name)
            except Exception as e:
                return self.send_bytes(json.dumps({"error":f"解析失败：{e}"},
                    ensure_ascii=False).encode(), "application/json; charset=utf-8", 400)
            self.send_bytes(json.dumps(r, ensure_ascii=False).encode(), "application/json; charset=utf-8")
        elif self.path in ("/api/export.md", "/api/export.csv"):
            r = json.loads(body)
            if self.path.endswith(".md"):
                self.send_bytes(to_markdown(r).encode(), "text/markdown; charset=utf-8")
            else:
                self.send_bytes(("\ufeff"+to_csv(r)).encode(), "text/csv; charset=utf-8")
        else: self.send_bytes(b"not found", "text/plain", 404)

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--port", type=int, default=8765)
    args = ap.parse_args()
    print(f"铁标 IRONBID Agent 已启动：http://127.0.0.1:{args.port}")
    ThreadingHTTPServer(("127.0.0.1", args.port), Handler).serve_forever()
