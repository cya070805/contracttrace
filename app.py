# -*- coding: utf-8 -*-
"""
ContractTrace 原型（零依赖，标准库 http.server）
    python app.py            -> http://127.0.0.1:8765
"""
import json
import os
import re
import shutil
import html
import datetime as dt
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote_plus, quote

import engine
import llm

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "资料")
WORK = os.path.join(ROOT, "资料_在线")
RUNS = os.path.join(ROOT, "runs_app")      # 原型自己的运行目录，与代码包里的 runs/ 快照互不干扰
PORT = int(os.environ.get("PORT", "8765"))

PILL = {"已取得": "ok", "确认": "ok", "待确认": "warn", "冲突": "bad", "缺失": "bad"}
LEVEL = {"高": "bad", "中": "warn", "低": "ok"}


def ensure_work():
    if not os.path.isdir(WORK):
        shutil.copytree(SRC, WORK)
        shutil.rmtree(os.path.join(WORK, "__pycache__"), ignore_errors=True)


def latest():
    p = os.path.join(RUNS, "latest.json")
    if not os.path.exists(p):
        return None
    d = json.load(open(p, encoding="utf-8"))["dir"]
    t = os.path.join(d, "trace.json")
    return json.load(open(t, encoding="utf-8")) if os.path.exists(t) else None


def e(s):
    return html.escape(str(s))


def num(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def pills(status):
    return f'<span class="pill {PILL.get(status, "warn")}">{e(status)}</span>'


def src_row(s, sub=False):
    why = f'<div class="why">批注：{e(s["why"])}</div>' if s.get("why") else ""
    return (f'<div class="src{" sub" if sub else ""}">'
            f'<div class="srchead"><span class="eid">{e(s["eid"])}</span>'
            f'<span class="meta">{e(s.get("label") or s["kind"])}</span></div>'
            f'<div class="quote">「{e(s["quote"])}」</div>{why}</div>')


def render_evidence(f, limit=6):
    """按“同一说法”分组：只展示每组最新的一条，更早的折叠成一次点击。"""
    srcs = f["sources"]
    groups = f.get("groups") or []
    if not groups:
        return "".join(src_row(s) for s in srcs[:limit])
    out = []
    for g in groups[:limit]:
        members = g.get("members") or g["ids"]
        rep = srcs[members[0]]
        others = members[1:]
        out.append(src_row(rep))
        if others:
            inner = "".join(src_row(srcs[i], sub=True) for i in others)
            out.append(
                f'<details class="more"><summary>更早的 {len(others)} 条相同说法（'
                f'{"、".join(e(srcs[i]["eid"]) for i in others)}）</summary>{inner}</details>')
    rest = len(groups) - limit
    if rest > 0:
        out.append(f'<div class="muted">另有 {rest} 组较早的说法未展开</div>')
    return "".join(out)


def render_clauses(tr):
    out = []
    for c in tr["clauses"]:
        blocks, total = [], 0
        for k in c["facts"]:
            f = tr["facts"].get(k)
            if not f:
                continue
            groups = f.get("groups") or []
            for g in groups[:2]:
                members = g.get("members") or g["ids"]
                blocks.append(src_row(f["sources"][members[0]]))
                total += 1
        src_html = "".join(blocks) or '<div class="src muted">本条为基础条款，无单一事实来源</div>'
        law_html = "".join(
            f'<div class="law"><b>{e(engine.LAW[l]["name"])}</b>　{e(engine.LAW[l]["text"])}'
            f'<div class="muted">用途：{e(engine.LAW[l]["use"])}</div></div>' for l in c["laws"])
        risk_obj = [r for r in tr["risks"] if r["id"] in c["risks"]]
        risk_html = "".join(
            f'<div class="riskline"><span class="pill {LEVEL.get(r["level"],"warn")}">{e(r["level"])}</span> '
            f'<b>{e(r["id"])}</b> {e(r["title"])}<div class="muted">{e(r["suggest"])}</div></div>'
            for r in risk_obj) or '<div class="muted">无未处理风险</div>'
        body = "".join(f"<p>{e(line)}</p>" for line in c["text"].split("\n"))
        out.append(f"""
<article class="clause">
  <header>
    <h3>{e(c["title"])}</h3>
    {pills(c["status"])}
    <span class="tag">{len(c["facts"])} 项事实 · {len(c["laws"])} 条法源 · {len(c["risks"])} 个风险</span>
  </header>
  <div class="body">{body}</div>
  <div class="note">律师提示：{e(c["note"])}</div>
  <details>
    <summary>查看依据材料（{total} 条，已合并重复）· 法源 · 风险</summary>
    <div class="cols">
      <div><h4>依据材料</h4>{src_html}</div>
      <div><h4>法律依据</h4>{law_html}</div>
      <div><h4>风险</h4>{risk_html}</div>
    </div>
  </details>
</article>""")
    return "".join(out)


def render_facts(tr):
    rows = []
    for k, f in tr["facts"].items():
        srcs = render_evidence(f)
        decide = ""
        if f["status"] == "冲突":
            decide = (f'<div class="decision">定稿口径：<b>{e(num(f["decision"]))}</b>　{e(f["decision_reason"])}'
                      f'<div class="muted">出现的取值：{e(" / ".join(str(v) for v in f["values"]))}</div></div>')
        rows.append(f"""
<tr>
  <td class="k">{e(f["label"])}</td>
  <td class="v"><b>{e(num(f["value"]))}</b><span class="muted">{e(f["unit"])}</span></td>
  <td>{pills(f["status"])}</td>
  <td class="srcs">{srcs}{decide}</td>
</tr>""")
    return f"""<table class="facts">
<thead><tr><th>事实</th><th>取值</th><th>状态</th><th>证据链（重复说法已合并，点开可看更早记录）</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table>"""


def render_risks(tr):
    cards = []
    for r in tr["risks"]:
        laws = "".join(f'<div class="law"><b>{e(engine.LAW[l]["name"])}</b>　{e(engine.LAW[l]["text"])}</div>'
                       for l in r["laws"])
        cards.append(f"""
<article class="risk">
  <header><span class="pill {LEVEL.get(r["level"],"warn")}">{e(r["level"])}风险</span>
    <h4>{e(r["id"])}　{e(r["title"])}</h4></header>
  <div class="grid2">
    <div><div class="lab">命中材料</div><div class="mono">{e("、".join(r["evidence"]))}</div>
         <div class="lab">判断依据</div><div>{e(r["detail"])}</div></div>
    <div><div class="lab">处理建议</div><div>{e(r["suggest"])}</div>
         <div class="lab">法律依据</div>{laws}</div>
  </div>
</article>""")
    return "".join(cards)


def diff_block(before, after):
    import difflib
    b, a = before.split("\n"), after.split("\n")
    sm = difflib.SequenceMatcher(None, b, a)
    left, right = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            left += [f'<p class="same">{e(l)}</p>' for l in b[i1:i2]]
            right += [f'<p class="same">{e(l)}</p>' for l in a[j1:j2]]
        elif tag == "replace":
            left += [f'<p class="del">{e(l)}</p>' for l in b[i1:i2]]
            right += [f'<p class="ins">{e(l)}</p>' for l in a[j1:j2]]
        elif tag == "delete":
            left += [f'<p class="del">{e(l)}</p>' for l in b[i1:i2]]
        elif tag == "insert":
            right += [f'<p class="ins">{e(l)}</p>' for l in a[j1:j2]]
    return "".join(left), "".join(right)


def render_diff(tr):
    d = tr.get("diff") or {}
    if not d.get("changed"):
        return ('<div class="empty">当前版本与上一版没有条款变化。'
                '在「材料编辑」里改一句话，再点「重新生成」，这里会出现变更单。</div>')
    blocks = []
    for c in d["changed"]:
        before, after = diff_block(c["before"], c["after"])
        blocks.append(f"""
<article class="clause">
  <header><h3>{e(c['id'])}　{e(c['title'])}</h3>
    {pills(c['status_before'])} <span class="arrow">→</span> {pills(c['status_after'])}</header>
  <div class="cols2"><div><h4>变更前</h4>{before}</div><div><h4>变更后</h4>{after}</div></div>
</article>""")
    head = (f'<div class="banner">本次变更来源：<b>{e("、".join(d.get("files_changed") or []))}</b>'
            f'　影响条款：<b>{e("、".join(c["id"] for c in d["changed"]))}</b></div>')
    return head + "".join(blocks)


CSS = """
*{box-sizing:border-box}body{margin:0;background:#f6f5f2;color:#1a1a1a;
font:15px/1.75 -apple-system,"PingFang SC","Microsoft YaHei",system-ui,sans-serif}
a{color:#0d4f4a}
.top{background:#10241f;color:#f2efe9;padding:18px 32px;display:flex;align-items:center;gap:18px;flex-wrap:wrap}
.top h1{font-size:19px;margin:0;font-weight:600;letter-spacing:.5px}
.top .sub{opacity:.7;font-size:13px}
.top .grow{flex:1}
.btn{background:#d9c9a3;color:#10241f;border:0;padding:8px 16px;border-radius:4px;
font:600 14px/1.4 inherit;cursor:pointer;text-decoration:none;display:inline-block}
.btn:hover{background:#e8dcbd}
.btn.ghost{background:transparent;color:#f2efe9;border:1px solid #4a5f58}
.banner{margin:18px 32px;padding:12px 16px;background:#fdf3d8;border-left:4px solid #c9922b;font-size:14px}
.tabs{display:flex;gap:2px;margin:0 32px;border-bottom:1px solid #ddd8cc}
.tabs button{background:none;border:0;padding:12px 18px;font:500 14px/1 inherit;color:#666;cursor:pointer;
border-bottom:2px solid transparent}
.tabs button.on{color:#10241f;border-bottom-color:#10241f;font-weight:700}
.panel{display:none;padding:24px 32px 60px;max-width:1420px}
.panel.on{display:block}
.stats{display:flex;gap:26px;margin-bottom:18px;font-size:13px;color:#555}
.stats b{display:block;font-size:22px;color:#10241f;font-weight:600}
.clause,.risk{background:#fff;border:1px solid #e6e1d5;border-radius:6px;padding:20px 24px;margin-bottom:16px;
box-shadow:0 1px 2px rgba(0,0,0,.03)}
.clause header{display:flex;align-items:center;gap:12px;margin-bottom:8px}
.clause h3{font-size:16px;margin:0;font-weight:600}
.tag{font-size:12px;color:#8a8474;margin-left:auto}
.body p{margin:6px 0;text-align:justify}
.note{font-size:13px;color:#7a7263;border-top:1px dashed #e6e1d5;padding-top:8px;margin-top:10px}
details summary{cursor:pointer;font-size:13px;color:#0d4f4a;margin-top:10px}
.cols{display:grid;grid-template-columns:1.2fr 1fr .9fr;gap:20px;margin-top:12px;font-size:13px}
.cols h4,.cols2 h4{font-size:12px;text-transform:uppercase;letter-spacing:.08em;color:#8a8474;margin:8px 0}
.cols2{display:grid;grid-template-columns:1fr 1fr;gap:20px;font-size:13px}
.src{border-left:2px solid #e6e1d5;padding:4px 10px;margin-bottom:8px}
.src.sub{opacity:.82;margin-left:14px;border-left-color:#efece3}
.srchead{display:flex;align-items:baseline;gap:6px;flex-wrap:wrap}
.why{margin-top:5px;font-size:12px;color:#5a5447;background:#faf7ef;border-left:2px solid #d9c9a3;
padding:4px 8px;border-radius:2px}
details.more{margin:-3px 0 10px 12px}
details.more summary{font-size:12px;color:#0d4f4a;cursor:pointer;padding:2px 0}
.eid{font-family:ui-monospace,Consolas,monospace;background:#10241f;color:#f2efe9;padding:1px 6px;
border-radius:3px;font-size:11px}
.meta{font-size:11px;color:#8a8474;margin-left:6px}
.quote{color:#3a3630;font-size:12.5px;margin-top:2px}
.law{font-size:12.5px;margin-bottom:8px;color:#3a3630}
.riskline{font-size:13px;margin-bottom:10px}
.pill{display:inline-block;padding:2px 9px;border-radius:99px;font-size:11.5px;font-weight:600;
white-space:nowrap}
.pill.ok{background:#dff0e6;color:#1f6b45}.pill.warn{background:#fdf0d0;color:#8a6210}
.pill.bad{background:#fbe0dd;color:#9c2f21}
table.facts{width:100%;border-collapse:collapse;background:#fff;border:1px solid #e6e1d5;font-size:13px}
table.facts th{text-align:left;padding:10px 12px;background:#efece3;font-weight:600;font-size:12px;
letter-spacing:.04em;color:#5a5447}
table.facts td{padding:12px;border-top:1px solid #efece3;vertical-align:top}
table.facts td.k{font-weight:600;width:150px}
table.facts td.v{width:130px}
table.facts td.srcs{color:#4a463e}
.decision{margin-top:8px;padding:8px 10px;background:#fdf3d8;border-radius:4px;font-size:12.5px}
.risk header{display:flex;align-items:center;gap:10px;margin-bottom:10px}
.risk h4{margin:0;font-size:15px}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:26px;font-size:13px}
.lab{font-size:11px;letter-spacing:.08em;color:#8a8474;margin:10px 0 2px;text-transform:uppercase}
.mono{font-family:ui-monospace,Consolas,monospace;font-size:12px}
.muted{color:#8a8474;font-size:12px}
.arrow{color:#8a8474}
p.del{background:#fbe0dd;text-decoration:line-through;padding:2px 4px;margin:4px 0}
p.ins{background:#dff0e6;padding:2px 4px;margin:4px 0}
p.same{margin:4px 0;color:#4a463e}
.empty{padding:40px;text-align:center;color:#8a8474;background:#fff;border:1px dashed #ddd8cc;border-radius:6px}
.editor{width:100%;min-height:320px;font-family:ui-monospace,Consolas,monospace;font-size:13px;
border:1px solid #ddd8cc;border-radius:4px;padding:14px;background:#fff;line-height:1.7}
.row{display:flex;gap:12px;align-items:center;margin:14px 0}
select{padding:8px;border:1px solid #ddd8cc;border-radius:4px;font:inherit;background:#fff}
.dl{display:flex;gap:12px;flex-wrap:wrap;margin:16px 0}
.footer{color:#8a8474;font-size:12px;padding:0 32px 40px}
"""

JS = """
function tab(i,btn){document.querySelectorAll('.panel').forEach((p,j)=>p.classList.toggle('on',i===j));
document.querySelectorAll('.tabs button').forEach((b,j)=>b.classList.toggle('on',i===j));}
function loadMat(f){fetch('/api/material?f='+encodeURIComponent(f)).then(r=>r.text())
 .then(t=>{document.getElementById('mt').value=t;});}
"""


def page(tr, flash=""):
    if not tr:
        return f"<html><body style='font-family:sans-serif;padding:40px'>尚未生成，请先运行 engine.py</body></html>"
    d = tr.get("diff") or {}
    changed = [c["id"] for c in d.get("changed", [])]
    banner = ""
    if flash:
        banner = f'<div class="banner">{e(flash)}</div>'
    elif changed:
        banner = (f'<div class="banner">检测到材料变更：<b>{e("、".join(d.get("files_changed") or []))}</b>'
                  f'　→　条款 <b>{e("、".join(changed))}</b> 已随之更新，状态与来源见各条。</div>')
    high = len([r for r in tr["risks"] if r["level"] == "高"])
    conf = len([f for f in tr["facts"].values() if f["status"] == "冲突"])
    t = dt.datetime.fromisoformat(tr["generated_at"]).strftime("%Y-%m-%d %H:%M")
    opts = "".join(
        f'<option value="{e(x)}"{" selected" if x.startswith("03_") else ""}>{e(x)}</option>'
        for x in sorted(os.listdir(WORK)) if x.endswith((".md", ".json")))
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>ContractTrace · 园区配套服务合作协议</title><style>{CSS}</style></head><body>
<div class="top">
  <div><h1>ContractTrace　合同起草与条款溯源</h1>
  <div class="sub">卡在“多来源、多版本、多口径”之间时，让每条条款都说得清它从哪来</div></div>
  <div class="grow"></div>
  <span class="sub">版本 {e(tr['version'])}　·　{t}</span>
  <a class="btn" href="/rerun">重新生成</a>
  <a class="btn ghost" href="/download/docx">下载 DOCX</a>
</div>
{banner}
<div class="tabs">
  <button class="on" onclick="tab(0,this)">合同草稿</button>
  <button onclick="tab(1,this)">事实与来源</button>
  <button onclick="tab(2,this)">冲突与风险</button>
  <button onclick="tab(3,this)">版本变更</button>
  <button onclick="tab(4,this)">材料编辑</button>
</div>
<div class="panel on">
  <div class="stats">
    <div><b>{len(tr['evidence'])}</b>材料片段</div>
    <div><b>{len(tr['facts'])}</b>抽取事实</div>
    <div><b>{len(tr['clauses'])}</b>起草条款</div>
    <div><b>{len(tr['risks'])}</b>风险项（{high} 项高）</div>
    <div><b>{conf}</b>处口径冲突</div>
    <div><b>{llm.stats()["cached_calls"] if llm.available() else 0}</b>条 LLM 批注</div>
  </div>
  {render_clauses(tr)}
</div>
<div class="panel">{render_facts(tr)}</div>
<div class="panel">{render_risks(tr)}</div>
<div class="panel">{render_diff(tr)}</div>
<div class="panel">
  <p class="muted">选择一份材料，直接修改文字后点保存：系统会重新抽取事实、重算条款，并生成变更单。</p>
  <form method="post" action="/edit">
    <div class="row">
      <select id="mf" name="f" onchange="loadMat(this.value)">{opts}</select>
      <button class="btn" type="submit">保存并重新生成</button>
      <a class="btn ghost" style="color:#10241f;border-color:#ccc" href="/reset">恢复初始材料</a>
      <span class="muted">改完点保存：事实、条款、风险、变更单会一起重算</span>
    </div>
    <textarea class="editor" id="mt" name="text">{e(open(os.path.join(WORK, '03_电话及会议纪要.md'), encoding='utf-8').read())}</textarea>
  </form>
</div>
<div class="footer">ContractTrace · 初赛原型 · 材料来源：小浣熊杯 FDE 黑客松 · 题号 01</div>
<script>{JS}</script></body></html>"""


class H(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        b = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(b)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        if u.path == "/":
            ensure_work()
            self._send(200, page(latest(), q.get("flash", [""])[0]))
        elif u.path == "/rerun":
            ensure_work()
            engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?flash=已重新生成：事实、条款、风险与变更单均已刷新"})
        elif u.path == "/reset":
            ensure_work()
            shutil.rmtree(WORK, ignore_errors=True)
            ensure_work()
            engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?flash=材料已恢复为初始状态"})
        elif u.path == "/download/docx":
            d = json.load(open(os.path.join(RUNS, "latest.json"), encoding="utf-8"))["dir"]
            p = os.path.join(d, "合同草稿.docx")
            data = open(p, "rb").read()
            self._send(200, data,
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       {"Content-Disposition": 'attachment; filename="contract_trace.docx"'})
        elif u.path == "/api/trace":
            self._send(200, json.dumps(latest(), ensure_ascii=False), "application/json; charset=utf-8")
        elif u.path == "/api/material":
            ensure_work()
            fn = q.get("f", ["03_电话及会议纪要.md"])[0]
            fp = os.path.join(WORK, os.path.basename(fn))
            if not os.path.exists(fp):
                self._send(404, "not found")
                return
            self._send(200, open(fp, encoding="utf-8").read(), "text/plain; charset=utf-8")
        else:
            self._send(404, "not found")

    def do_POST(self):
        n = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(n).decode("utf-8")
        parts = dict(p.split("=", 1) for p in body.split("&") if "=" in p)
        fn = unquote_plus(parts.get("f", "03_电话及会议纪要.md"))
        txt = unquote_plus(parts.get("text", ""))
        ensure_work()
        if fn.endswith(".json"):
            try:
                json.loads(txt)
            except Exception as ex:
                self._send(303, "", extra={"Location": "/?flash=" + quote(f"JSON 格式不合法，未保存：{ex}")})
                return
        with open(os.path.join(WORK, fn), "w", encoding="utf-8") as f:
            f.write(txt)
        _, tr, diff = engine.run(WORK, RUNS)
        msg = (f"已保存 {fn} 并重新生成：影响条款 {('、'.join(c['id'] for c in diff['changed'])) or '无'}"
               if diff["changed"] else f"已保存 {fn}，条款未发生变化")
        self._send(303, "", extra={"Location": "/?flash=" + quote(msg)})

    def log_message(self, fmt, *args):
        print(f"{dt.datetime.now():%H:%M:%S}  {fmt % args}")


if __name__ == "__main__":
    ensure_work()
    if latest() is None:
        engine.run(WORK, RUNS)
    print(f"ContractTrace 原型 -> http://127.0.0.1:{PORT}")
    ThreadingHTTPServer(("127.0.0.1", PORT), H).serve_forever()
