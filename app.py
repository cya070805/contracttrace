# -*- coding: utf-8 -*-
"""
ContractTrace 原型（零依赖，标准库 http.server）
    python app.py            -> http://127.0.0.1:8765
"""
import json
import os
import re
import io
import shutil
import html
import datetime as dt
import email.parser
import email.policy
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote_plus, quote

import engine
import llm
import exporters

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "资料")
WORK = os.path.join(ROOT, "资料_在线")
RUNS = os.path.join(ROOT, "runs_app")      # 原型自己的运行目录，与代码包里的 runs/ 快照互不干扰
PORT = int(os.environ.get("PORT", "8765"))
HOST = os.environ.get("HOST", "127.0.0.1")   # 容器/公网部署时设 HOST=0.0.0.0

PILL = {"已确认": "ok", "待确认": "warn"}

ALLOWED = (".docx", ".pdf", ".json", ".md", ".txt", ".csv")


def parse_upload(body, ctype):
    """解析 multipart/form-data，返回 [(filename, bytes)]。"""
    if "multipart/form-data" not in ctype:
        return []
    raw = ("Content-Type: " + ctype + "\r\nMIME-Version: 1.0\r\n\r\n").encode("utf-8") + body
    msg = email.parser.BytesParser(policy=email.policy.default).parsebytes(raw)
    out = []
    if not msg.is_multipart():
        return out
    for part in msg.iter_parts():
        fn = part.get_filename()
        if not fn:
            continue
        data = part.get_payload(decode=True) or b""
        out.append((os.path.basename(fn), data))
    return out
LEVEL = {"高": "bad", "中": "warn", "低": "ok"}


def ensure_work():
    """材料目录没准备好时，从赛题样例复制一份。

    "没准备好"包括两种：目录不存在；目录被部署脚本预先 mkdir 出来但一个文件都没有
    （后者会让 engine 分析出 0 条事实，页面上就只剩骨架）。
    已经跑过一次（runs_app/latest.json 存在）就不再补，免得用户删光材料的意图被打断。
    """
    ig = shutil.ignore_patterns("_dump.txt", "__pycache__", "*.pyc", ".DS_Store")
    if not os.path.isdir(WORK):
        shutil.copytree(SRC, WORK, ignore=ig)
        return
    try:
        names = [x for x in os.listdir(WORK) if not x.startswith(("_", "."))]
    except OSError:
        return
    if names or os.path.exists(os.path.join(RUNS, "latest.json")):
        return
    shutil.copytree(SRC, WORK, dirs_exist_ok=True, ignore=ig)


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


def fmt_val(v, unit=""):
    """值 + 单位；如果值本身已经带了单位就不再重复。"""
    s = num(v)
    if unit and not str(s).endswith(unit):
        s = f"{s}{unit}"
    return s


def friendly_err(s):
    """把底层报错翻成一句人能看懂的话。"""
    s = (s or "").strip() or "未知错误"
    m = re.match(r"HTTP (\d+)", s)
    if m:
        code = m.group(1)
        tips = {"400": "请求被拒绝（400），检查模型名是否可用",
                "401": "Key 无效或不被接受（401）",
                "402": "账户余额不足（402）",
                "403": "这个 Key 没有权限（403）",
                "404": "接口地址不对，或没有这个模型（404）",
                "429": "请求太频繁，稍后再试（429）",
                "500": "对方服务端出错（500）",
                "503": "对方服务繁忙（503）"}
        return tips.get(code, f"接口返回 HTTP {code}")
    low = s.lower()
    if "timed out" in low or "timeout" in low:
        return "连接超时：检查网络或接口地址"
    if "getaddrinfo" in low or "name or service" in low:
        return "域名解析失败：检查接口地址是否写错"
    if "unknown url" in low or "invalid url" in low:
        return "接口地址格式不对"
    if "connection" in low:
        return "连不上服务器：检查网络或接口地址"
    return s[:80]


def pills(status):
    return f'<span class="pill {PILL.get(status, "warn")}">{e(status)}</span>'


def src_row(s, sub=False):
    why = f'<div class="why">批注：{e(s["why"])}</div>' if s.get("why") else ""
    return (f'<details class="ev{" sub" if sub else ""}">'
            f'<summary><span class="caret">▶</span><span class="eid">{e(s["eid"])}</span>'
            f'<span class="meta">{e(s.get("label") or s["kind"])}</span></summary>'
            f'<div class="quote">「{e(s["quote"])}」</div>{why}</details>')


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
                f'<details class="more"><summary><span class="caret">▶</span>'
                f'来源</summary>{inner}</details>')
    rest = len(groups) - limit
    if rest > 0:
        out.append(f'<div class="muted">另有 {rest} 组较早的说法未展开</div>')
    return "".join(out)


def render_clauses(tr):
    out = []
    if not tr.get("clauses"):
        return ('<div class="empty">当前材料没有命中「园区配套服务合同」的条款模板，'
                '因此只输出事实确认清单。<br>请切到「事实与来源」查看这次需要确认的 '
                f'{len(tr.get("facts", {}))} 项事实及其出处。</div>')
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
<article class="clause" id="{e(c["id"])}">
  <header>
    <h3>{e(c["title"])}</h3>
    {pills(c["status"])}
    <span class="tag">{len(c["facts"])} 项事实 · {len(c["laws"])} 条法源 · {len(c["risks"])} 个风险</span>
  </header>
  <div class="body">{body}</div>
  <div class="note">律师提示：{e(c["note"])}</div>
  <details class="editc">
    <summary>✎ 编辑这一条</summary>
    <form method="post" action="/clause" onsubmit="keepScroll()">
      <input type="hidden" name="id" value="{e(c["id"])}">
      <textarea class="editor small" name="text">{e(c["text"])}</textarea>
      <div class="row">
        <button class="btn" type="submit">保存这一条</button>
        <span class="muted">如果改到金额 / 比例 / 期限这类事实，保存后会在「事实与来源」新增一条 <b>用户手动添加</b> 的记录</span>
      </div>
    </form>
  </details>
  <details>
    <summary>查看依据材料（{total} 条）</summary>
    <div class="cols">
      <div><h4>依据材料</h4>{src_html}</div>
      <div><h4>法律依据</h4>{law_html}</div>
      <div><h4>风险</h4>{risk_html}</div>
    </div>
  </details>
</article>""")
    return "".join(out)


def fact_risk_map(tr):
    m = {}
    for r in tr.get("risks", []):
        for k in r.get("facts") or []:
            if k in tr.get("facts", {}):
                m.setdefault(k, []).append(r)
    return m


def risk_cell(risks):
    if not risks:
        return '<span class="okbox">无</span>'
    level = "bad" if any(r["level"] == "高" for r in risks) else "warn"
    label = "高风险" if level == "bad" else "风险"
    parts = []
    for r in risks:
        detail = f'<div class="mutedsmall">{e(r["detail"])}</div>' if r.get("detail") else ""
        laws = "、".join(e(engine.LAW[l]["name"]) for l in r["laws"])
        parts.append(
            f'<div class="rf"><span class="pill {LEVEL.get(r["level"], "warn")}">{e(r["level"])}</span>'
            f'<b>{e(r["id"])}</b> {e(r["title"])}'
            f'<div class="muted">{e(r["suggest"])}</div>{detail}'
            f'<div class="mutedsmall">法律依据：{laws}</div></div>')
    return (f'<details class="rcell"><summary><span class="caret">▶</span>'
            f'<span class="rpill {level}">{len(risks)} 项{label}</span></summary>'
            f'<div class="riskinline">{"".join(parts)}</div></details>')


def render_orphan_risks(tr):
    fact_keys = set(tr.get("facts", {}))
    mapped = {r["id"] for r in tr.get("risks", [])
              if set(r.get("facts") or []) & fact_keys}
    orphan = [r for r in tr.get("risks", []) if r["id"] not in mapped]
    if not orphan:
        return ""
    cards = []
    for r in orphan:
        detail = f'<div class="muted">{e(r["detail"])}</div>' if r.get("detail") else ""
        laws = "、".join(e(engine.LAW[l]["name"]) for l in r["laws"])
        cards.append(
            f'<article class="risk"><header>'
            f'<span class="pill {LEVEL.get(r["level"], "warn")}">{e(r["level"])}风险</span>'
            f'<h4>{e(r["id"])}　{e(r["title"])}</h4></header>'
            f'<div>{e(r["suggest"])}</div>{detail}'
            f'<div class="mutedsmall">法律依据：{laws}</div></article>')
    return ('<h3 class="sec">其他风险（不对应具体事实）</h3>'
            '<div class="muted" style="margin-bottom:10px">'
            '这些风险来自条款写法本身，挂在条款上而不是某一条事实上。</div>'
            + "".join(cards))


def render_facts(tr):
    rows = []
    rmap = fact_risk_map(tr)
    for k, f in tr["facts"].items():
        srcs = render_evidence(f)
        hint = ""
        if f.get("conflict"):
            hint = (f'<div class="decision">存在两个口径：'
                    f'<b>{e(" / ".join(num(v) for v in f["values"]))}</b>　'
                    f'定稿取 <b>{e(num(f["decision"]))}</b>（{e(f["decision_reason"])}）</div>')
        elif f.get("missing"):
            hint = '<div class="decision">材料中没有给出取值，签署前必须补齐。</div>'
        rows.append(f"""
<tr>
  <td class="k">{e(f["label"])}</td>
  <td class="v"><b>{e(fmt_val(f["value"], f.get("unit", "")))}</b></td>
  <td>{pills(f["status"])}</td>
  <td class="srcs">{srcs}{hint}</td>
  <td class="risks">{risk_cell(rmap.get(k, []))}</td>
</tr>""")
    return f"""<div class="tablewrap"><table class="facts">
<colgroup><col class="c-fact"><col class="c-val"><col class="c-status"><col class="c-evi"><col class="c-risk"></colgroup>
<thead><tr><th>事实</th><th>取值</th><th>状态</th><th>证据链</th><th>风险冲突</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table></div>""" + render_orphan_risks(tr)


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


def render_history(tr):
    items = engine.load_history(WORK)
    if not items:
        return ('<div class="empty">还没有修改记录。去「合同草稿」点任意一条的「✎ 编辑这一条」，'
                '保存后这里会出现第 1 次更改，可以逐次撤回。</div>')
    last_seq = {}
    for r in items:
        if r.get("revoked"):
            continue
        for cid in (r.get("snapshots") or {}):
            last_seq[cid] = r["seq"]

    cards = []
    for r in reversed(items):
        seq = r["seq"]
        snaps = r.get("snapshots") or {}
        revoked = bool(r.get("revoked"))
        later = (not revoked) and any(last_seq.get(cid, 0) > seq for cid in snaps)
        direct = snaps.get(r.get("clause"))
        if direct:
            left, right = diff_block(direct.get("before", ""), direct.get("after", ""))
            diff_html = (f'<div class="cols2"><div><h4>这次之前</h4>{left}</div>'
                         f'<div><h4>这次之后</h4>{right}</div></div>')
        else:
            diff_html = ""
        aff = "".join(f'<span class="chip">{e(a["id"])}　{e(a["title"])}</span>'
                      for a in (r.get("affected") or []))
        fact_html = ""
        if r.get("facts"):
            fact_html = ('<div class="aff">写回事实页：' + "、".join(
                e(f"{h['label']}={h['value']}") for h in r["facts"]) + '</div>')
        title = e(r.get("title", ""))
        if revoked:
            head_title = f'<b class="struck">{title}</b><span class="chip revoked">已撤回</span>'
            buttons = f"""
    <form method="post" action="/restore" class="inline" onsubmit="keepScroll()">
      <input type="hidden" name="id" value="{e(r['id'])}">
      <button class="mini" type="submit">恢复这次更改</button>
    </form>"""
        else:
            head_title = f'<b>{title}</b>'
            only_label = "撤回此次（保留后续）" if later else "撤回此次"
            buttons = f"""
    <form method="post" action="/undo" class="inline" onsubmit="keepScroll()">
      <input type="hidden" name="id" value="{e(r['id'])}">
      <input type="hidden" name="mode" value="only">
      <button class="mini" type="submit">{only_label}</button>
    </form>
    <form method="post" action="/undo" class="inline" onsubmit="keepScroll()">
      <input type="hidden" name="id" value="{e(r['id'])}">
      <input type="hidden" name="mode" value="all">
      <button class="mini danger" type="submit">撤回此次及以后</button>
    </form>"""
        cards.append(f"""
<article class="change{' revoked' if revoked else ''}">
  <header>
    <span class="seq">第 {seq} 次修改</span>
    {head_title}
    <span class="muted">{e(r.get('at', ''))}</span>
    <span class="grow"></span>
    {buttons}
  </header>
  {('<div class="aff">同时联动：' + aff + '</div>') if aff else ''}
  {fact_html}
  {('<details><summary>看这次改了什么</summary>' + diff_html + '</details>') if diff_html else ''}
</article>""")
    head = (f'<div class="muted" style="margin-bottom:14px">共 {len(items)} 次更改，最新的在最上面。'
            f'撤回不会新增记录，只把那次划掉并标「已撤回」，随时可以恢复。'
            f'「撤回此次（保留后续）」只回退这一次改动，后面还有的修改保留。</div>')
    return head + "".join(cards)


def render_apikey(kmsg="", kok=False):
    """API Key 管理面板：留空不填就用内置 Key，填了立刻生效。"""
    src = llm.source()
    who = {"builtin": ("ok", "内置 Key（作者提供，可直接试用）"),
           "page": ("ok", "你在本页填写的 Key"),
           "env": ("ok", "环境变量 LLM_API_KEY"),
           "none": ("warn", "还没有可用的 Key：场景判定与批注退回规则模式")}[src]
    msg = ""
    if kmsg:
        msg = f'<div class="kmsg {"ok" if kok else "bad"}">{e(kmsg)}</div>'
    return f"""<div class="kp">
  <div class="kstate {who[0]}">
    <div class="kt">当前生效：{who[1]}</div>
  </div>
  {msg}
  <form method="post" action="/apikey" autocomplete="off">
    <div class="row"><span class="lab">API Key</span>
      <input type="password" name="api_key" spellcheck="false"
             placeholder="sk-…（留空 = 继续用当前 Key）"></div>
    <div class="hint">只写在本机 .user_key.json，不上传、也不会出现在导出的合同里。</div>
    <div class="row"><span class="lab">接口地址</span>
      <input type="text" name="base_url" spellcheck="false"
             placeholder="{e(llm.DEFAULT_BASE)}（可选，OpenAI 兼容端点）"></div>
    <div class="row"><span class="lab">模型名</span>
      <input type="text" name="model" spellcheck="false" placeholder="deepseek-chat（可选）"></div>
    <div class="btns">
      <button class="kb pri" type="submit" name="action" value="save">保存并使用</button>
      <button class="kb" type="submit" name="action" value="test">测试连接</button>
      <button class="kb gh" type="submit" name="action" value="clear"
              onclick="return confirm('清除后回到默认 Key，确定？')">清除，用默认</button>
    </div>
  </form>
  <div class="kfoot">
    优先级：本页填写 &gt; 环境变量 &gt; 内置 Key。填了就用你的，清掉就退回默认的，不用改代码。<br>
    已跑过的分析结果在磁盘缓存里（.cache/llm），换 Key 不会让它们作废、也不会重复计费；
    只有上传新材料、真的发起一次新分析时，才会用新 Key 去调用。
  </div>
</div>"""


CSS = """
.shared{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-top:14px;
padding:12px 14px;border:1px dashed #e6e1d5;border-radius:6px;background:#fbfaf6;
font-size:12.5px;color:#5a5447}
.shared b{color:#10241f}
*{box-sizing:border-box}body{margin:0;background:#ffffff;color:#1a1a1a;
font:15px/1.75 -apple-system,"PingFang SC","Microsoft YaHei",system-ui,sans-serif}
a{color:#0d4f4a}
.top{background:#4a7de0;padding:26px 24px 24px;display:flex;align-items:baseline;
gap:38px;flex-wrap:wrap}
.top h1{font-family:"Segoe UI","Helvetica Neue",Arial,"PingFang SC",sans-serif;
font-size:40px;font-weight:300;color:#fff;margin:0;letter-spacing:.4px;line-height:1.15}
.top h1 b{font-weight:700}
.tabs{display:flex;gap:4px}
.tabs button{background:none;border:0;padding:6px 10px 8px;font:14px/1 "SimSun","Songti SC",serif;
color:rgba(255,255,255,.78);cursor:pointer;border-bottom:2px solid transparent}
.tabs button.on{color:#fff;border-bottom-color:#fff;font-weight:600}
.scenbar{margin:18px 24px 6px;padding:0;font-size:17px;color:#1a1a1a;
display:flex;gap:14px;align-items:center;flex-wrap:wrap}
.scenbar b{color:#10241f;font-weight:700}
.scenbar .pill{font-size:13px;padding:4px 12px}
.dlbar{display:flex;align-items:center;gap:10px;margin:22px 0 8px;font-size:13px;color:#5a5447}
.dbtn{display:inline-block;padding:8px 20px;border:1px solid #10241f;border-radius:4px;
background:#10241f;color:#fff;text-decoration:none;font-size:13px;letter-spacing:.5px}
.dbtn:hover{background:#1c3a33}
.dbtn:nth-of-type(2),.dbtn:nth-of-type(3){background:#fff;color:#10241f}
.dbtn:nth-of-type(2):hover,.dbtn:nth-of-type(3):hover{background:#f2f7f5}
.btn{background:#d9c9a3;color:#10241f;border:0;padding:8px 16px;border-radius:4px;
font:600 14px/1.4 inherit;cursor:pointer;text-decoration:none;display:inline-block}
.btn:hover{background:#e8dcbd}
.btn.ghost{background:transparent;color:#f2efe9;border:1px solid #4a5f58}
.banner{margin:18px 32px;padding:12px 16px;background:#fdf3d8;border-left:4px solid #c9922b;font-size:14px}
.scenbar{margin:0 24px;padding:12px 0 2px;font-size:13.5px;color:#3a3630;
display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.scenbar b{color:#10241f}
article.change{background:#fff;border:1px solid #e6e1d5;border-radius:6px;padding:14px 18px;margin-bottom:12px}
article.change header{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:6px}
article.change header b{font-size:14px}
.seq{background:#10241f;color:#f2efe9;font-size:11.5px;padding:2px 8px;border-radius:3px}
.chip{display:inline-block;background:#f7f4ec;border:1px solid #e6e1d5;border-radius:3px;
padding:1px 7px;margin-right:6px;font-size:12px}
.chip.revoked{background:#fbe0dd;border-color:#f0d0cb;color:#9c2f21;margin-left:8px}
.struck{text-decoration:line-through;color:#8a8a8a;font-weight:400}
article.change.revoked{opacity:.72;background:#fbfaf7;border-style:dashed}
.aff{font-size:12.5px;color:#5a5447;margin:4px 0}
.grow{flex:1}
.panel{display:none;padding:24px 24px 60px;max-width:1420px}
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
details.ev{margin:0 0 6px;border-left:2px solid #efece3;padding-left:8px}
details.ev.sub{opacity:.85;margin-left:10px}
details.ev > summary{display:flex;align-items:baseline;gap:6px;cursor:pointer;list-style:none}
details.ev > summary::-webkit-details-marker{display:none}
details.ev[open] > summary .caret,.rcell[open] .caret{transform:rotate(90deg)}
.caret{font-size:9px;color:#8a8474;display:inline-block;transition:transform .12s}
details.more summary .caret{transform:none}
td.risks{vertical-align:top;word-break:break-word}
.okbox{display:inline-block;background:#dff0e6;color:#1f6b45;border-radius:3px;
padding:3px 14px;font-size:12px;font-weight:600}
.rpill{display:inline-block;border-radius:3px;padding:3px 10px;font-size:12px;font-weight:600}
.rpill.bad{background:#fbe0dd;color:#9c2f21}
.rpill.warn{background:#fdf0d0;color:#8a6210}
details.rcell summary{list-style:none;cursor:pointer;display:flex;align-items:center;gap:6px}
details.rcell summary::-webkit-details-marker{display:none}
.riskinline{margin-top:10px;font-size:12.5px;line-height:1.65;text-align:left}
.riskinline .rf{padding-bottom:9px;margin-bottom:9px;border-bottom:1px dashed #efece3}
.riskinline .rf:last-child{border-bottom:0;margin-bottom:0;padding-bottom:0}
.mutedsmall{color:#8a8474;font-size:12px;margin-top:3px}
.srchead{display:flex;align-items:baseline;gap:6px;flex-wrap:wrap}
.why{margin-top:5px;font-size:12px;color:#5a5447;background:#faf7ef;border-left:2px solid #d9c9a3;
padding:4px 8px;border-radius:2px}
details.more{margin:-3px 0 10px 12px}
details.more summary{font-size:12px;color:#8a8474;cursor:pointer;padding:2px 0;
list-style:none;display:flex;align-items:center;gap:5px}
details.more summary::-webkit-details-marker{display:none}
.eid{font-family:ui-monospace,Consolas,monospace;background:#10241f;color:#f2efe9;
padding:2px 8px;border-radius:3px;font-size:13px;font-weight:600;letter-spacing:.2px}
.meta{font-size:13px;color:#2f2b24;font-weight:600;margin-left:4px}
.quote{color:#2a2a2a;font-size:13.5px;font-weight:600;line-height:1.7;margin-top:4px}
.law{font-size:12.5px;margin-bottom:8px;color:#3a3630}
.riskline{font-size:13px;margin-bottom:10px}
.pill{display:inline-block;padding:2px 9px;border-radius:99px;font-size:11.5px;font-weight:600;
white-space:nowrap}
.pill.ok{background:#dff0e6;color:#1f6b45}.pill.warn{background:#fdf0d0;color:#8a6210}
.pill.bad{background:#fbe0dd;color:#9c2f21}
table.facts{width:100%;border-collapse:collapse;background:#fff;border:1px solid #e6e1d5;
font-size:13px;table-layout:fixed}
col.c-fact{width:104px}col.c-val{width:144px}col.c-status{width:80px}
col.c-evi{width:auto}col.c-risk{width:400px}
.tablewrap{overflow-x:auto;padding-bottom:6px}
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
.editor.small{min-height:150px;font-family:inherit;font-size:13.5px;margin:8px 0}
details.editc{margin-top:10px;border-top:1px dashed #e6e1d5;padding-top:8px}
details.editc summary{font-size:13px;color:#0d4f4a;cursor:pointer}
.row{display:flex;gap:12px;align-items:center;margin:14px 0}
select{padding:8px;border:1px solid #ddd8cc;border-radius:4px;font:inherit;background:#fff}
.dl{display:flex;gap:12px;flex-wrap:wrap;margin:16px 0}
.drop{border:2px dashed #cbc4b4;border-radius:8px;background:#fff;padding:34px;text-align:center;
cursor:pointer;transition:.15s;margin-bottom:10px}
.drop:hover,.drop.over{border-color:#0d4f4a;background:#f2f7f5}
.drop.small{padding:20px;margin-top:6px}
.drop.small b{font-size:14px}
.filelist{border:1px solid #e6e1d5;border-radius:6px;background:#fff;margin-bottom:10px;overflow:hidden}
.frow{display:flex;align-items:center;gap:10px;padding:10px 14px;border-top:1px solid #f1ede2;font-size:13px}
.frow:first-child{border-top:0}
.fic{width:18px;text-align:center}
.fname{flex:1;font-family:ui-monospace,Consolas,monospace;font-size:12.5px;word-break:break-all}
.fsize{color:#8a8474;font-size:12px;width:62px;text-align:right}
.mini{font-size:12px;padding:3px 10px;border-radius:3px;border:1px solid #d8d2c4;background:#fff;
color:#10241f;cursor:pointer;text-decoration:none;white-space:nowrap}
.mini:hover{background:#f2f7f5;border-color:#0d4f4a}
.mini.off{color:#b5ae9f;border-color:#eee;cursor:default;background:#faf9f5}
.mini.danger{color:#9c2f21;border-color:#f0d0cb}
.mini.danger:hover{background:#fbe0dd;border-color:#9c2f21}
.inline{display:inline;margin:0}
.edname{font-size:13px;color:#5a5447}
.drop b{display:block;font-size:15px;margin-bottom:6px;color:#10241f}
h3.sec{font-size:15px;margin:26px 0 8px;color:#10241f}
.kp{max-width:760px}
.kstate{border:1px solid #e6e1d5;border-left:4px solid #b9b19d;border-radius:6px;
background:#fbfaf6;padding:13px 18px;margin-bottom:22px}
.kstate.ok{border-left-color:#1f6b45;background:#f4faf6}
.kstate.warn{border-left-color:#c9922b;background:#fdf8ec}
.kstate .kt{font-size:14px;font-weight:600;color:#10241f}
.kmsg{padding:10px 14px;border-radius:5px;font-size:13px;margin-bottom:18px}
.kmsg.ok{background:#eaf6ef;color:#1f6b45;border:1px solid #cfe8da}
.kmsg.bad{background:#fbece9;color:#9c2f21;border:1px solid #f0d0cb}
.kp .row{display:flex;align-items:center;gap:14px;margin-bottom:14px}
.kp .lab{width:76px;flex:none;font-size:13px;color:#5a5447;text-align:right}
.kp input{flex:1;padding:9px 12px;border:1px solid #ddd6c7;border-radius:5px;background:#fff;
color:#10241f;font-family:ui-monospace,Consolas,monospace;font-size:13px}
.kp input::placeholder{color:#b5ae9f}
.kp input:focus{outline:0;border-color:#4a7de0;box-shadow:0 0 0 3px rgba(74,125,224,.13)}
.kp .hint{font-size:12px;color:#8a8474;margin:-6px 0 16px 90px}
.kp .btns{display:flex;gap:10px;margin:20px 0 0 90px;flex-wrap:wrap}
.kb{padding:8px 20px;border:1px solid #d8d2c4;border-radius:5px;background:#fff;color:#10241f;
font-family:inherit;font-size:13px;cursor:pointer}
.kb:hover{background:#f2f7f5;border-color:#0d4f4a}
.kb.pri{background:#4a7de0;border-color:#4a7de0;color:#fff}
.kb.pri:hover{background:#3d6ed0;border-color:#3d6ed0}
.kb.gh{color:#8a8474}
.kb.gh:hover{color:#9c2f21;border-color:#f0d0cb;background:#fdf4f2}
.kfoot{font-size:12px;color:#8a8474;line-height:1.9;margin-top:26px;padding-top:14px;
border-top:1px dashed #e6e1d5}
"""

JS = """
function tab(i,btn){document.querySelectorAll('.panel').forEach((p,j)=>p.classList.toggle('on',i===j));
document.querySelectorAll('.tabs button').forEach((b,j)=>b.classList.toggle('on',i===j));}
function keepScroll(){try{sessionStorage.setItem('ct_scroll',String(window.scrollY));}catch(e){}}
function restoreScroll(){
  try{var y=sessionStorage.getItem('ct_scroll');
    if(y!==null){sessionStorage.removeItem('ct_scroll');window.scrollTo(0,parseInt(y,10));}
  }catch(e){}
}
window.addEventListener('load', restoreScroll);
(function(){
  var t=parseInt(document.body.getAttribute('data-tab')||'0',10)||0;
  if(!t) return;
  var ps=document.querySelectorAll('.panel'), bs=document.querySelectorAll('.tabs button');
  if(!ps[t]) return;
  for(var i=0;i<ps.length;i++) ps[i].classList.toggle('on', i===t);
  for(var j=0;j<bs.length;j++) bs[j].classList.toggle('on', j===t);
})();
(function(){
  function setupDrop(dzId, inputId, statusId){
    var dz=document.getElementById(dzId), fi=document.getElementById(inputId), st=document.getElementById(statusId);
    if(!dz||!fi) return;
    var mode=dz.getAttribute('data-mode')||'append';
    dz.addEventListener('click',function(e){ if(e.target===fi) return; fi.click(); });
    ['dragenter','dragover'].forEach(function(t){dz.addEventListener(t,function(e){e.preventDefault();dz.classList.add('over');});});
    ['dragleave','drop'].forEach(function(t){dz.addEventListener(t,function(e){e.preventDefault();dz.classList.remove('over');});});
    dz.addEventListener('drop',function(e){upload(e.dataTransfer.files);});
    fi.addEventListener('change',function(){upload(fi.files);});
    function upload(files){
      if(!files||!files.length) return;
      var fd=new FormData();
      for(var i=0;i<files.length;i++) fd.append('files',files[i],files[i].name);
      st.textContent='正在上传并分析…（首次约 10~30 秒）';
      dz.style.opacity=.6;
      fetch('/upload?mode='+mode,{method:'POST',body:fd})
        .then(function(){location.href='/?mode='+mode;})
        .catch(function(){st.textContent='上传失败，请重试';dz.style.opacity=1;});
    }
  }
  setupDrop('drop','files','dzstatus');
  setupDrop('drop2','files2','dzstatus2');
})();
"""


def file_row(name):
    p = os.path.join(WORK, name)
    try:
        size = os.path.getsize(p)
    except OSError:
        size = 0
    size_s = f"{size / 1024:.0f} KB" if size >= 1024 else f"{size} B"
    ext = os.path.splitext(name)[1].lower().lstrip(".")
    icon = {"docx": "📄", "pdf": "📕", "json": "🧾", "md": "📝", "txt": "📝", "csv": "📊"}.get(ext, "📄")
    # 材料本身不支持网页上原地改：要改就追加一版新文件（版本链才干净）
    keep = '<span class="mini off" title="材料只读，要改请追加一版新文件">只读</span>'
    return (f'<div class="frow"><span class="fic">{icon}</span>'
            f'<span class="fname">{e(name)}</span>'
            f'<span class="fsize">{size_s}</span>{keep}'
            f'<form method="post" action="/delete" class="inline" '
            f'onsubmit="return confirm(\'删除这份材料并重新分析？\')">'
            f'<input type="hidden" name="f" value="{e(name)}">'
            f'<button class="mini danger" type="submit">删除</button></form></div>')


def page(tr, flash="", ed="", tab=0, kmsg="", kok=False):
    if not tr:
        return f"<html><body style='font-family:sans-serif;padding:40px'>尚未生成，请先运行 engine.py</body></html>"
    d = tr.get("diff") or {}
    changed = [c["id"] for c in d.get("changed", [])]
    banner = ""
    if flash:
        banner = f'<div class="banner">{e(flash)}</div>'
    elif changed and (d.get("files_changed") or []):
        banner = (f'<div class="banner">材料有变化：<b>{e("、".join(d.get("files_changed") or []))}</b>'
                  f'　→　条款 <b>{e("、".join(changed))}</b> 已随之更新</div>')
    high = len([r for r in tr["risks"] if r["level"] == "高"])
    conf = len([f for f in tr["facts"].values() if f.get("conflict")])
    green = len([f for f in tr["facts"].values() if f["status"] == "已确认"])
    notes = sum(1 for f in tr["facts"].values() for s in f["sources"] if s.get("why"))
    scenario = tr.get("scenario") or "未判定场景"
    t = dt.datetime.fromisoformat(tr["generated_at"]).strftime("%Y-%m-%d %H:%M")
    try:
        files = [x for x in sorted(os.listdir(WORK)) if not x.startswith(("_", "."))]
    except OSError:
        files = []
    file_rows = "".join(file_row(x) for x in files) or '<div class="empty">当前没有材料</div>'
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>ContractTrace · 园区配套服务合作协议</title><style>{CSS}</style></head>
<body data-tab="{tab}">
<div class="top">
  <h1>Contract<b>Trace</b></h1>
  <div class="tabs">
    <button class="on" onclick="tab(0,this)">合同草稿</button>
    <button onclick="tab(1,this)">事实与来源</button>
    <button onclick="tab(2,this)">版本变更</button>
    <button onclick="tab(3,this)">材料管理</button>
    <button onclick="tab(4,this)">API Key 管理</button>
  </div>
</div>
<div class="scenbar">
  <b>{e(scenario)}</b>
  <span class="pill ok">已确认 {green}</span>
  <span class="pill warn">待确认 {len(tr['facts']) - green}</span>
</div>
<div class="panel on">
  <div class="stats">
    <div><b>{len(tr['evidence'])}</b>材料片段</div>
    <div><b>{len(tr['facts'])}</b>抽取事实</div>
    <div><b>{len(tr['clauses'])}</b>起草条款</div>
    <div><b>{len(tr['risks'])}</b>风险项（{high} 项高）</div>
    <div><b>{conf}</b>处口径冲突</div>
    <div><b>{notes}</b>条 LLM 批注</div>
  </div>
  {render_clauses(tr)}
  <div class="dlbar">
    <span>下载本稿</span>
    <a class="dbtn" href="/download/docx">DOCX</a>
    <a class="dbtn" href="/download/word">Word</a>
    <a class="dbtn" href="/download/pdf">PDF</a>
  </div>
</div>
<div class="panel">{render_facts(tr)}</div>
<div class="panel">{render_history(tr)}</div>
<div class="panel">
  <h3 class="sec">① 上传一批新材料（重新开始）</h3>
  <p class="muted">换一批材料时用这里：会<b>清空当前这批</b>，重新判定场景、重新决定要确认哪些事实。
    支持 .docx / .pdf / .json / .md / .txt（只要文字，不要扫描件）。</p>
  <div class="drop" id="drop" data-mode="replace">
    <b>把新材料拖到这里</b>
    <div class="muted">或点击选择文件（可多选）</div>
    <input type="file" id="files" multiple accept=".docx,.pdf,.json,.md,.txt,.csv" hidden>
    <div class="muted" id="dzstatus"></div>
  </div>

  <h3 class="sec">② 当前这批材料（{len(files)} 份）</h3>
  <div class="filelist">{file_rows}</div>
  <div class="drop small" id="drop2" data-mode="append">
    <b>＋ 再加几份到这个分析里</b>
    <div class="muted">追加不会清空已有材料（可多选）</div>
    <input type="file" id="files2" multiple accept=".docx,.pdf,.json,.md,.txt,.csv" hidden>
    <div class="muted" id="dzstatus2"></div>
  </div>
  <div class="shared">
    <span>材料是<b>全站共用</b>的一份：你换上来一批，别人打开看到的也是这一批。</span>
    <a class="mini" href="/reset"
       onclick="return confirm('恢复成赛题样例材料？当前这批材料会被清空，版本变更记录也会一起清掉。')">恢复为赛题样例</a>
  </div>
</div>
<div class="panel">{render_apikey(kmsg, kok)}</div>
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
            if "reset" in q:
                shutil.rmtree(WORK, ignore_errors=True)
                ensure_work()
                lp = os.path.join(RUNS, "latest.json")
                if os.path.exists(lp):
                    os.remove(lp)
                engine.run(WORK, RUNS)
                self._send(303, "", extra={"Location": "/?flash=" + quote("材料已恢复为赛题样例")})
                return
            flash = q.get("flash", [""])[0]
            if not flash:
                mode = q.get("mode", [""])[0]
                if mode == "replace":
                    flash = "已用新材料重新开始分析"
                elif mode == "append":
                    flash = "已把新文件加进当前这批材料并重新分析"
            ed = q.get("ed", [""])[0]
            try:
                tab = max(0, min(4, int(q.get("tab", ["0"])[0] or 0)))
            except ValueError:
                tab = 0
            kmsg = q.get("kmsg", [""])[0]
            kok = q.get("kok", ["0"])[0] == "1"
            self._send(200, page(latest(), flash, ed, tab, kmsg, kok))
        elif u.path == "/rerun":
            ensure_work()
            engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?flash=已重新生成：事实、条款、风险与变更单均已刷新"})
        elif u.path == "/reset":
            # 恢复演示：材料和运行快照一起清掉，重新从 资料/ 生成，避免和上一批比对出假的"变更"
            shutil.rmtree(WORK, ignore_errors=True)
            shutil.rmtree(RUNS, ignore_errors=True)
            ensure_work()
            engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?tab=3&flash="
                                       + quote("已恢复为赛题样例材料")})
        elif u.path == "/download/docx":
            d = json.load(open(os.path.join(RUNS, "latest.json"), encoding="utf-8"))["dir"]
            p = os.path.join(d, "合同草稿.docx")
            data = open(p, "rb").read()
            self._send(200, data,
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       {"Content-Disposition": 'attachment; filename="contract_trace.docx"'})
        elif u.path in ("/download/word", "/download/pdf"):
            d = json.load(open(os.path.join(RUNS, "latest.json"), encoding="utf-8"))["dir"]
            tr = json.load(open(os.path.join(d, "trace.json"), encoding="utf-8"))
            meta = {"at": dt.datetime.fromisoformat(tr["generated_at"]).strftime("%Y-%m-%d %H:%M")}
            is_pdf = u.path.endswith("pdf")
            try:
                if is_pdf:
                    p = os.path.join(d, "合同草稿.pdf")
                    exporters.to_pdf(p, tr["clauses"], tr["facts"], tr["risks"], meta)
                    ctype, name = "application/pdf", "合同草稿.pdf"
                else:
                    p = os.path.join(d, "合同草稿.doc")
                    exporters.to_doc(p, tr["clauses"], tr["facts"], tr["risks"], meta)
                    ctype, name = "application/msword", "合同草稿.doc"
            except Exception as ex:
                print("!! 导出失败:", ex)
                self._send(500, f"导出失败：{ex}".encode("utf-8"), "text/plain; charset=utf-8")
                return
            data = open(p, "rb").read()
            self._send(200, data, ctype,
                       {"Content-Disposition":
                        "attachment; filename=contract_trace%s; filename*=UTF-8''%s"
                        % (".pdf" if is_pdf else ".doc", quote(name))})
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
        u = urlparse(self.path)
        path = u.path
        q = parse_qs(u.query)
        n = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(n)
        if path == "/upload":
            self._handle_upload(raw, q.get("mode", ["replace"])[0])
            return
        body = raw.decode("utf-8")
        parts = dict(p.split("=", 1) for p in body.split("&") if "=" in p)
        fn = unquote_plus(parts.get("f", "03_电话及会议纪要.md"))
        ensure_work()

        if path == "/apikey":
            act = unquote_plus(parts.get("action", "save")).strip() or "save"
            k = unquote_plus(parts.get("api_key", "")).strip()
            b = unquote_plus(parts.get("base_url", "")).strip()
            m = unquote_plus(parts.get("model", "")).strip()
            if act == "clear":
                llm.clear_user()
                ok = llm.available()
                msg = ("已清除你自己填的 Key，回到默认 Key" if ok
                       else "已清除；现在没有可用的 Key，退回规则模式")
            elif act == "test":
                # 先测后存：测通了才写进 .user_key.json，测不通不动现在的设置
                out = (llm.ping(k, b, m) or "").strip()
                if out:
                    if k or b or m:
                        llm.save_user(k, b, m)
                    ok = True
                    msg = (f"连接成功（{llm.MODEL}），已保存并生效；返回 {out[:40]}"
                           if (k or b or m) else f"连接成功（{llm.MODEL}）；返回 {out[:40]}")
                else:
                    ok = False
                    msg = "连接失败：" + friendly_err(llm.LAST_ERROR) + (
                        "（未保存，仍在用原来的 Key）" if (k or b or m) else "")
            else:
                if k:
                    llm.save_user(k, b, m)
                elif b or m:
                    llm.save_user(llm.KEY, b, m)   # 只改了地址/模型：沿用当前 Key
                if not llm.available():
                    ok, msg = False, "还没有可用的 Key：请在 API Key 一栏填入后保存"
                elif k:
                    ok = True
                    msg = f"已保存并生效：{llm.mask()}"
                elif b or m:
                    ok, msg = True, f"已保存接口设置，沿用同一个 Key：{llm.mask()}"
                else:
                    ok, msg = True, "没有填新 Key，继续用当前这个"
            self._send(303, "", extra={"Location": "/?tab=4&kok=%d&kmsg=%s"
                                       % (1 if ok else 0, quote(msg))})
            return

        if path == "/delete":
            target = os.path.join(WORK, os.path.basename(fn))
            if os.path.exists(target):
                os.remove(target)
            _, tr, diff = engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?flash=" + quote(
                f"已删除 {fn}　剩余 {len([x for x in os.listdir(WORK) if not x.startswith('_')])} 份材料"
                f"　识别事实 {len(tr['facts'])} 项")})
            return

        if path == "/clause":
            cid = unquote_plus(parts.get("id", "")).strip()
            txt = unquote_plus(parts.get("text", "")).replace("\r\n", "\n").strip()
            if not cid or not txt:
                self._send(303, "", extra={"Location": "/?flash=" + quote("条款内容为空，未保存")})
                return
            tr0 = latest() or {}
            facts0 = tr0.get("facts", {})
            schema0 = tr0.get("schema", [])
            prev_texts = {c["id"]: c["text"] for c in (tr0.get("clauses") or [])}
            prev_title = {c["id"]: c["title"] for c in (tr0.get("clauses") or [])}

            hits = engine.detect_manual_facts(txt, schema0, facts0)
            if hits:
                known = {}
                for m in engine.load_manual_items(WORK):
                    for f in m.get("facts", []):
                        known.setdefault(f.get("key"), set()).add(str(f.get("value")))
                hits = [h for h in hits if str(h["value"]) not in known.get(h["key"], set())]

            items = engine.load_history(WORK)
            hid = engine.next_change_id(items)
            ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            noop = (txt.strip() == (prev_texts.get(cid) or "").strip())
            if noop:
                # 文本没变，只当成一次"确认"：不记更改，只把事实写回事实页
                if hits:
                    same = any(x.text.strip() == txt for x in engine.load_manual(WORK))
                    if not same:
                        engine.append_manual(WORK, txt, cid, facts=hits, change_id="", ts=ts)
                engine.run(WORK, RUNS)
                msg = f"{prev_title.get(cid, cid)} 内容未改动"
                msg += ("；已确认：" + "、".join(f"{h['label']}={h['value']}" for h in hits)
                        if hits else "；没有可确认的事实")
                self._send(303, "", extra={"Location": "/?flash=" + quote(msg)})
                return
            rec = dict(id=hid, seq=len(items) + 1, at=ts, kind="edit",
                       clause=cid, title=prev_title.get(cid, cid),
                       snapshots={cid: dict(before=prev_texts.get(cid, ""), after=txt, direct=True)},
                       facts=hits, affected=[])
            items.append(rec)
            engine.save_history(WORK, items)
            if hits:
                same = any(x.text.strip() == txt for x in engine.load_manual(WORK))
                if not same:
                    engine.append_manual(WORK, txt, cid, facts=hits, change_id=hid, ts=ts)

            _, tr1, _ = engine.run(WORK, RUNS)
            new_texts = {c["id"]: c["text"] for c in (tr1.get("clauses") or [])}
            for k, v in new_texts.items():
                if k == cid or prev_texts.get(k) == v:
                    continue
                rec["affected"].append(dict(id=k, title=prev_title.get(k, k),
                                            before=prev_texts.get(k, ""), after=v))
                rec["snapshots"][k] = dict(before=prev_texts.get(k, ""), after=v, direct=False)
            engine.save_history(WORK, items)

            msg = f"第 {rec['seq']} 次更改：{rec['title']}"
            if rec["affected"]:
                msg += f"（联动 {len(rec['affected'])} 条：{'、'.join(a['id'] for a in rec['affected'])}）"
            if hits:
                msg += "；事实页新增：" + "、".join(f"{h['label']}={h['value']}" for h in hits)
            self._send(303, "", extra={"Location": "/?flash=" + quote(msg)})
            return

        if path == "/undo":
            hid = unquote_plus(parts.get("id", "")).strip()
            mode = unquote_plus(parts.get("mode", "only")).strip()
            items = engine.load_history(WORK)
            idx = next((i for i, r in enumerate(items) if r.get("id") == hid), -1)
            if idx < 0:
                self._send(303, "", extra={"Location": "/?flash=" + quote("没有找到这次更改")})
                return
            ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            rec = items[idx]
            if mode == "all":
                n = 0
                for r in items[idx:]:
                    if not r.get("revoked"):
                        r["revoked"] = True
                        r["revoked_at"] = ts
                        r.pop("revert", None)
                        n += 1
                engine.save_history(WORK, items)
                engine.run(WORK, RUNS)
                self._send(303, "", extra={"Location": "/?flash=" + quote(
                    f"已撤回第 {rec.get('seq')} 次及之后共 {n} 次更改")})
                return

            # 只撤回这一次：后面还有改到同一批条款的，先算好反向补丁再标撤回
            later_cids = set()
            for r in items[idx + 1:]:
                if r.get("revoked"):
                    continue
                for cid, snap in (r.get("snapshots") or {}).items():
                    if snap.get("direct"):
                        later_cids.add(cid)
            tr0 = latest() or {}
            cur = {c["id"]: c["text"] for c in (tr0.get("clauses") or [])}
            revert, skipped = {}, 0
            for cid, snap in (rec.get("snapshots") or {}).items():
                if cid not in later_cids:
                    continue
                text = cur.get(cid)
                if text is None:
                    continue
                new, _a, b = engine.reverse_delta(text, snap.get("before", ""), snap.get("after", ""))
                skipped += b
                if new != text:
                    revert[cid] = new
            rec["revoked"] = True
            rec["revoked_at"] = ts
            if revert:
                rec["revert"] = revert
            engine.save_history(WORK, items)
            engine.run(WORK, RUNS)
            msg = f"已撤回第 {rec.get('seq')} 次更改"
            if revert:
                msg += f"；{len(revert)} 条条款的后续修改已保留"
            if skipped:
                msg += f"；{skipped} 行被后续修改覆盖，保持不变"
            self._send(303, "", extra={"Location": "/?flash=" + quote(msg)})
            return

        if path == "/restore":
            hid = unquote_plus(parts.get("id", "")).strip()
            items = engine.load_history(WORK)
            rec = next((r for r in items if r.get("id") == hid), None)
            if rec is None:
                self._send(303, "", extra={"Location": "/?flash=" + quote("没有找到这次更改")})
                return
            rec["revoked"] = False
            rec.pop("revoked_at", None)
            rec.pop("revert", None)
            engine.save_history(WORK, items)
            engine.run(WORK, RUNS)
            self._send(303, "", extra={"Location": "/?flash=" + quote(
                f"已恢复第 {rec.get('seq')} 次更改")})
            return

        self._send(404, "not found")

    def _handle_upload(self, raw, mode="replace"):
        ctype = self.headers.get("Content-Type", "")
        files = parse_upload(raw, ctype)
        good = [(fn, data) for fn, data in files if fn.lower().endswith(ALLOWED) and data]
        if not good:
            self._send(303, "", extra={"Location": "/?flash=" + quote(
                "没有识别到可用文件：只支持 .docx / .pdf / .json / .md / .txt")})
            return
        if mode == "replace":
            shutil.rmtree(WORK, ignore_errors=True)
        os.makedirs(WORK, exist_ok=True)
        names = []
        for fn, data in good:
            safe = re.sub(r"[^\w\u4e00-\u9fa5.\-()（） ]", "_", fn)
            with open(os.path.join(WORK, safe), "wb") as f:
                f.write(data)
            names.append(safe)
        if mode == "replace":
            # 换一批材料 = 重开一段历史，不与上一组的快照比对
            lp = os.path.join(RUNS, "latest.json")
            if os.path.exists(lp):
                os.remove(lp)
        _, tr, diff = engine.run(WORK, RUNS)
        verb = "重新开始" if mode == "replace" else "追加到当前分析"
        msg = (f"{verb}：{len(names)} 份材料（{'、'.join(names[:3])}{' 等' if len(names) > 3 else ''}）"
               f"　场景：{tr.get('scenario') or '—'}　事实 {len(tr['facts'])} 项")
        if mode == "append" and diff.get("changed"):
            msg += f"　影响条款 {'、'.join(c['id'] for c in diff['changed'])}"
        self._send(303, "", extra={"Location": "/?mode=" + mode + "&flash=" + quote(msg)})

    def log_message(self, fmt, *args):
        print(f"{dt.datetime.now():%H:%M:%S}  {fmt % args}")


if __name__ == "__main__":
    ensure_work()
    if latest() is None:
        engine.run(WORK, RUNS)
    print(f"ContractTrace 原型 -> http://{HOST}:{PORT}", flush=True)
    ThreadingHTTPServer((HOST, PORT), H).serve_forever()
