# -*- coding: utf-8 -*-
"""
ContractTrace · 合同起草与溯源引擎
材料摄入 -> 事实抽取 -> 冲突/风险识别 -> 条款化草稿 -> 条款级溯源 -> 版本快照与变更单

用法：
    python engine.py --materials 资料 --out runs
"""
import os
import re
import json
import hashlib
import argparse
import datetime as dt
from dataclasses import dataclass, field
from typing import List, Dict, Optional

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

import llm

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


# --------------------------------------------------------------------------
# 1. 证据模型
# --------------------------------------------------------------------------
@dataclass
class Evidence:
    eid: str
    source: str          # 文件名
    kind: str            # 邮件 / 聊天 / 纪要 / 合同 / 模板 / 清单
    ts: str              # 2026-11-23 16:35
    speaker: str         # 发件人 / 发言人 / ''
    role: str
    ref: str             # MAIL-02 / MSG-06 / TEL-01 / A01 第4.2条
    text: str
    attachments: List[str] = field(default_factory=list)
    title: str = ""      # 邮件主题 / 合同版本说明
    party: str = ""      # 甲方 / 乙方 / 双方

    def quote(self, n=120):
        t = re.sub(r"\s+", " ", self.text).strip()
        return t[:n] + ("…" if len(t) > n else "")

    def label(self):
        """一句话说清这条材料是什么，例如：甲方 · 陈昕（财务） · 11-25 11:42。"""
        if self.kind == "用户确认":
            return f"用户手动添加 · {self.ts}"
        bits = []
        if self.party:
            bits.append(self.party)
        if self.speaker:
            who = self.speaker
            if len(who) > 18:
                who = who.split("、")[0] + " 等"
            role = self.role
            if role and self.party and role.startswith(self.party):
                role = role[len(self.party):]
            bits.append(who + (f"（{role}）" if role else ""))
        elif self.title:
            bits.append(self.title)
        if self.ts:
            bits.append(self.ts)
        return " · ".join(b for b in bits if b) or self.kind


def _doc_lines(path):
    doc = Document(path)
    return [(p.text.strip(), p.style.name) for p in doc.paragraphs if p.text.strip()]


def parse_emails(path, fname):
    evs, cur, buf = [], None, []
    def flush():
        nonlocal cur, buf
        if cur and buf:
            cur.text = "\n".join(buf)
            evs.append(cur)
        cur, buf = None, []
    for text, style in _doc_lines(path):
        m = re.match(r"^(MAIL-\d+)\s*(.*)$", text)
        if m and style.startswith("Heading"):
            flush()
            cur = Evidence(eid="", source=fname, kind="邮件", ts="", speaker="", role="",
                           ref=m.group(1), text="", title=m.group(2).strip())
            continue
        if cur is None:
            continue
        m2 = re.match(r"^(发送时间|发件人|收件人|抄送|附件)[\s　]*(.*)$", text)
        if m2:
            k, v = m2.group(1), m2.group(2).strip()
            if k == "发送时间":
                cur.ts = v.replace(" UTC+08:00", "").strip()[:16]
            elif k == "发件人":
                nm = re.match(r"([^（(]+)[（(]([^）)]+)[）)]", v)
                cur.speaker = nm.group(1).strip() if nm else v
                cur.role = nm.group(2).strip() if nm else ""
                cur.party = "甲方" if "甲方" in cur.role else ("乙方" if "乙方" in cur.role else "")
            elif k == "抄送":
                buf.append(f"抄送：{v}")
            elif k == "附件":
                cur.attachments.append(v.split("/")[-1])
                buf.append(f"[附件] {v}")
            continue
        buf.append(text)
    flush()
    return evs


def parse_chat(path, fname):
    data = json.load(open(path, encoding="utf-8"))
    evs = []
    for m in data.get("messages", []):
        role = m.get("speaker", {}).get("role", "")
        evs.append(Evidence(
            eid="", source=fname, kind="聊天",
            ts=m.get("timestamp", "").replace("T", " ")[:16],
            speaker=m.get("speaker", {}).get("name", ""),
            role=role,
            ref=m.get("message_id", ""),
            text=m.get("content", ""),
            attachments=[a.get("file_name", "") for a in m.get("attachments", [])],
            party="甲方" if "甲方" in role else ("乙方" if "乙方" in role else ""),
            title=m.get("conversation", ""),
        ))
    return evs


def parse_minutes(path, fname):
    txt = open(path, encoding="utf-8").read()
    evs = []
    for block in re.split(r"\n##\s+", "\n" + txt):
        m = re.match(r"^(TEL|MTG)-(\d+)\s*(.*)", block.strip())
        if not m:
            continue
        head = block.strip().split("\n")[0]
        ts = ""
        mt = re.search(r"\*\*时间\*\*\s*　?\s*(\d{4}) 年 (\d{1,2}) 月 (\d{1,2}) 日\s*(\d{1,2}:\d{2})", block)
        if mt:
            ts = f"{mt.group(1)}-{int(mt.group(2)):02d}-{int(mt.group(3)):02d} {mt.group(4)}"
        people = ""
        mp = re.search(r"\*\*参与人\*\*\s*　?\s*(.+)", block)
        if mp:
            people = mp.group(1).strip()
        body = "\n".join(l.strip("- ").strip().replace("**", "")
                         for l in block.split("\n")[1:] if l.strip().startswith("-"))
        evs.append(Evidence(eid="", source=fname, kind="纪要", ts=ts,
                            speaker=people, role="", ref=f"{m.group(1)}-{m.group(2)}",
                            text=f"{m.group(3)}\n{body}",
                            title=m.group(3).strip(), party="双方"))
    return evs


def parse_contract(path, fname):
    lines = _doc_lines(path)
    version = "V1" if "V1" in fname else ("V2" if "V2" in fname else
              ("模板" if "模板" in fname else ("清单" if "清单" in fname else "?")))
    kind = "模板" if version == "模板" else ("清单" if version == "清单" else "合同")
    party = "甲方" if version == "模板" else "乙方"
    title = {"V1": "V1 待审稿", "V2": "V2 待审稿",
             "模板": "起草模板", "清单": "服务清单（讨论稿）"}.get(version, version)
    evs, ts = [], ""
    for text, style in lines:
        if text.startswith("发送时间"):
            ts = text.split("　")[-1].strip()
            continue
        m = re.match(r"^第\s*([\d.]+)\s*条[\s　]*(.*)$", text)
        if m:
            body = m.group(2)
            parts = body.split("　")
            ctitle = parts[0] if len(parts) > 1 else ""
            content = "　".join(parts[1:]) if len(parts) > 1 else body
            evs.append(Evidence(eid="", source=fname, kind=kind, ts=ts, speaker="", role="",
                                ref=f"A{version} 第{m.group(1)}条", text=f"{ctitle}　{content}",
                                title=title, party=party))
            continue
        if style.startswith("Normal") and "【" not in text and len(text) < 40:
            continue
        if text.startswith("甲方") or text.startswith("乙方") or text.startswith("附件"):
            evs.append(Evidence(eid="", source=fname, kind=kind, ts=ts, speaker="", role="",
                                ref=f"A{version}", text=text, title=title, party=party))
        elif kind == "清单":
            evs.append(Evidence(eid="", source=fname, kind=kind, ts=ts, speaker="", role="",
                                ref="A04", text=text, title=title, party=party))
        elif kind == "模板":
            evs.append(Evidence(eid="", source=fname, kind=kind, ts=ts, speaker="", role="",
                                ref="A02", text=text, title=title, party=party))
    return evs


def _chunk_text(text, size=220):
    blocks, cur = [], ""
    for line in re.split(r"\n\s*\n", text):
        line = line.strip()
        if not line:
            continue
        if len(cur) + len(line) <= size:
            cur = (cur + "\n" + line).strip()
        else:
            if cur:
                blocks.append(cur)
            cur = line
    if cur:
        blocks.append(cur)
    return blocks


def parse_generic(path, fname, kind="文档"):
    """任意纯文本材料：按段落切成证据片段，交给 LLM 抽取。"""
    ext = os.path.splitext(fname)[1].lower()
    if ext == ".pdf":
        try:
            from pypdf import PdfReader
            reader = PdfReader(path)
            text = "\n\n".join((pg.extract_text() or "") for pg in reader.pages)
        except Exception as e:
            print(f"!! PDF 解析失败 {fname}: {e}")
            return []
    elif ext == ".docx":
        text = "\n\n".join(t for t, _ in _doc_lines(path))
    else:
        text = open(path, encoding="utf-8", errors="ignore").read()
    evs = []
    for i, blk in enumerate(_chunk_text(text), 1):
        evs.append(Evidence(eid="", source=fname, kind=kind, ts="", speaker="", role="",
                            ref=f"{os.path.splitext(fname)[0]}#{i}", text=blk,
                            title=os.path.splitext(fname)[0], party=""))
    return evs


def _looks_like_emails(path):
    try:
        return any(t.startswith("MAIL-") for t, _ in _doc_lines(path))
    except Exception:
        return False


def _looks_like_contract(path):
    try:
        return any(re.match(r"^第\s*[\d.]+\s*条", t) for t, _ in _doc_lines(path))
    except Exception:
        return False


# --------------------------------------------------------------------------
# 人工介入：律师在草稿里改条款 → 沉淀成"用户确认"证据 + 条款覆盖
# --------------------------------------------------------------------------
MANUAL_FILE = "_manual.json"
OVERRIDE_FILE = "_clauses.json"


def load_manual_items(materials_dir):
    p = os.path.join(materials_dir, MANUAL_FILE)
    if not os.path.exists(p):
        return []
    try:
        items = json.load(open(p, encoding="utf-8")).get("items", [])
    except Exception:
        return []
    # 被撤回的更改所产生的人工确认，一并视为失效；恢复该次更改后自动回来
    revoked = {r.get("id") for r in load_history(materials_dir) if r.get("revoked")}
    if revoked:
        items = [m for m in items if m.get("change") not in revoked]
    return items


def load_manual(materials_dir):
    evs = []
    for m in load_manual_items(materials_dir):
        evs.append(Evidence(eid="", source=MANUAL_FILE, kind="用户确认",
                            ts=m.get("ts", ""), speaker=m.get("speaker", "律师"),
                            role="", ref=m.get("id", ""), text=m.get("text", ""),
                            title=m.get("clause", ""), party="用户"))
    return evs


HISTORY_FILE = "_history.json"


def load_history(materials_dir):
    p = os.path.join(materials_dir, HISTORY_FILE)
    if not os.path.exists(p):
        return []
    try:
        return json.load(open(p, encoding="utf-8")).get("items", [])
    except Exception:
        return []


def save_history(materials_dir, items):
    p = os.path.join(materials_dir, HISTORY_FILE)
    json.dump({"items": items}, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def next_change_id(items):
    return f"H{len(items) + 1:02d}"


def load_overrides(materials_dir):
    """条款覆盖 = 变更历史里仍生效的"直接修改"的最新 after。

    被撤回的记录不参与；如果撤回时留下了反向补丁（因为后面还有修改），
    补丁最后叠加，保证"只回退这一次、保留后续"。
    """
    items = load_history(materials_dir)
    ov = {}
    if items:
        for rec in items:
            if rec.get("revoked"):
                continue
            for cid, snap in (rec.get("snapshots") or {}).items():
                if snap.get("direct") and snap.get("after") is not None:
                    ov[cid] = {"text": snap["after"], "at": rec.get("at", "")}
        for rec in items:
            if rec.get("revoked") and rec.get("revert"):
                for cid, txt in rec["revert"].items():
                    ov[cid] = {"text": txt, "at": rec.get("revoked_at", "")}
        return ov
    p = os.path.join(materials_dir, OVERRIDE_FILE)
    if not os.path.exists(p):
        return {}
    try:
        return json.load(open(p, encoding="utf-8"))
    except Exception:
        return {}


def append_manual(materials_dir, text, clause_id="", facts=None, ts=None, change_id=""):
    """把律师在草稿里的手动修改记为一条人工确认证据；facts 是这次确定下来的事实。"""
    p = os.path.join(materials_dir, MANUAL_FILE)
    data = {"items": []}
    if os.path.exists(p):
        try:
            data = json.load(open(p, encoding="utf-8"))
        except Exception:
            data = {"items": []}
    items = data.setdefault("items", [])
    ts = ts or dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    mid = f"MANUAL-{len(items) + 1:02d}"
    items.append(dict(id=mid, ts=ts, clause=clause_id, change=change_id,
                      text=text.strip()[:600], speaker="律师",
                      facts=facts or []))
    json.dump(data, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return mid


MANUAL_DETECT_SYSTEM = (
    "你是合同审查助手。下面是律师修改后的某一条条款正文，以及这份合同当前的事实清单。"
    "请判断：改后的条款**是否已经明确写出**了清单里某些事实的取值。"
    "要求：\n"
    "- 只报条款里确实写明的（补上了当事人全称、写死了比例、明确了日期/地点/标准）；\n"
    "- 条款正文已经写清楚的内容（服务事项与范围、金额、期限、日期、管辖地），"
    "即使还有附件未签，也算这条事实已由律师确认；\n"
    "- 条款里仍是“待补 / 待定 / 另行确认 / 【】”的，不要报；\n"
    "- key 必须来自给定清单；value 只给取值本身（金额用万元数字，比例用百分数数字，日期写成 2026-11-27 这种）。\n"
    "输出 JSON：{\"facts\":[{\"key\":\"party_b\",\"value\":\"资阳园区综合服务有限公司\"}]}，没有就返回空数组。"
)


def detect_manual_facts(text, schema, current, use_llm=True):
    """判断这次条款修改确定了哪些事实：优先 LLM，失败退回正则比对。"""
    keys = {s["key"]: s for s in (schema or FACT_SPECS)}
    if use_llm:
        payload = {"条款正文": text,
                   "事实清单": [{"key": s["key"], "label": s["label"]} for s in keys.values()]}
        out = llm.ask_json("manual", MANUAL_DETECT_SYSTEM,
                           json.dumps(payload, ensure_ascii=False))
        if out and isinstance(out.get("facts"), list):
            hits = []
            for it in out["facts"]:
                k = it.get("key")
                v = str(it.get("value", "")).strip()
                if k in keys and v and not is_placeholder(v):
                    hits.append(dict(key=k, value=_norm(k, v), label=keys[k]["label"]))
            if hits:
                return hits
    hits = []
    for c in facts_in_text(text):
        f = current.get(c.key) or {}
        old = [str(v) for v in f.get("values", [])]
        if is_placeholder(c.value):
            # 条款里写“未知/待补/【待确认】”不算确定，别当成一次人工确认
            continue
        if c.key in keys and str(c.value) not in old:
            hits.append(dict(key=c.key, value=_norm(c.key, str(c.value)),
                             label=f.get("label") or keys[c.key]["label"]))
    return hits


def save_override(materials_dir, clause_id, text, at=None):
    p = os.path.join(materials_dir, OVERRIDE_FILE)
    data = load_overrides(materials_dir)
    at = at or dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    data[clause_id] = dict(text=text, at=at)
    json.dump(data, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def facts_in_text(text):
    """从一段文字里抽出可能涉及的事实候选（用于判断律师改了哪些事实）。"""
    ev = Evidence(eid="TMP", source="", kind="用户确认", ts="", speaker="", role="",
                  ref="", text=text)
    return extract_candidates([ev])


def drop_manual_changes(materials_dir, change_ids):
    """撤掉某些次更改产生的人工确认记录。"""
    p = os.path.join(materials_dir, MANUAL_FILE)
    if not os.path.exists(p):
        return 0
    try:
        data = json.load(open(p, encoding="utf-8"))
    except Exception:
        return 0
    items = data.get("items", [])
    kept = [m for m in items if m.get("change") not in change_ids]
    removed = len(items) - len(kept)
    data["items"] = kept
    json.dump(data, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return removed


def reverse_delta(current, before, after):
    """把 before→after 这次改动从 current 里反向撤销，尽量保留 current 中的后续修改。

    返回 (新文本, 成功撤回的行数, 已被后续修改覆盖、没能撤回的行数)。
    """
    import difflib
    if current == after:
        return before, 1, 0
    b, a, c = before.split("\n"), after.split("\n"), current.split("\n")
    sm = difflib.SequenceMatcher(None, b, a)
    added, removed = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag in ("replace", "insert"):
            added.extend(x for x in a[j1:j2] if x.strip())
        if tag in ("replace", "delete"):
            removed.extend((i1, x) for x in b[i1:i2] if x.strip())
    out = list(c)
    undone = skipped = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        add_lines = [x for x in a[j1:j2] if x.strip()]
        rem_lines = [x for x in b[i1:i2] if x.strip()]
        # 这次新增的行如果已经被后续修改覆盖/删掉，整块跳过，避免把旧内容插回去造成重复
        if add_lines and not all(x in out for x in add_lines):
            skipped += len(add_lines) + len(rem_lines)
            continue
        for x in add_lines:
            out.remove(x)
        for x in rem_lines:
            pos = None
            for k in range(i1 - 1, -1, -1):
                if b[k] in out:
                    pos = out.index(b[k]) + 1
                    break
            out.insert(0 if pos is None else pos, x)
        undone += len(add_lines) + len(rem_lines)
    return "\n".join(out), undone, skipped


def load_evidence(materials_dir):
    evs = []
    for f in sorted(os.listdir(materials_dir)):
        p = os.path.join(materials_dir, f)
        if not os.path.isfile(p) or f.startswith("_") or f.startswith("~$") or f.startswith("."):
            continue
        ext = os.path.splitext(f)[1].lower()
        if ext not in (".docx", ".json", ".md", ".txt", ".pdf", ".csv"):
            continue
        try:
            if ext == ".docx":
                if _looks_like_emails(p):
                    evs += parse_emails(p, f)
                elif ("模板" in f or "清单" in f or "V1" in f or "V2" in f
                      or _looks_like_contract(p)):
                    evs += parse_contract(p, f)
                else:
                    evs += parse_generic(p, f)
            elif ext == ".json":
                data = json.load(open(p, encoding="utf-8"))
                if isinstance(data, dict) and "messages" in data:
                    evs += parse_chat(p, f)
                else:
                    evs += parse_generic(p, f)
            elif ext == ".md":
                txt = open(p, encoding="utf-8", errors="ignore").read()
                if re.search(r"^##\s+(TEL|MTG)-", txt, re.M):
                    evs += parse_minutes(p, f)
                else:
                    evs += parse_generic(p, f)
            else:  # .txt / .pdf / .csv
                evs += parse_generic(p, f)
        except Exception as e:
            print(f"!! 解析失败 {f}: {e}")
    # 律师在草稿里的手动确认，作为一类特殊证据参与抽取
    evs += load_manual(materials_dir)
    # 生成唯一 eid
    seen = {}
    for e in evs:
        base = e.ref or e.source
        seen[base] = seen.get(base, 0) + 1
        e.eid = base if seen[base] == 1 else f"{base}#{seen[base]}"
    evs.sort(key=lambda e: (e.ts or "9999", e.eid))
    return evs


# --------------------------------------------------------------------------
# 2. 事实抽取
# --------------------------------------------------------------------------
FACT_SPECS = [
    dict(key="party_b", label="乙方签约主体", unit="",
         pats=[r"乙方(?:全称|名称)?[：:]\s*([\u4e00-\u9fa5A-Za-z（）()]{2,40})",
               r"【(全称待补|全称待定)】", r"(签约主体资料[^。]{0,18})"]),
    dict(key="price", label="合同总价", unit="万元（含税）",
         pats=[r"人民币\s*(\d+(?:\.\d+)?)\s*万元", r"含税\s*(\d+(?:\.\d+)?)\s*万元",
               r"报价是含税\s*(\d+(?:\.\d+)?)\s*万元", r"合同(?:总)?金额\s*(?:为)?\s*(\d+(?:\.\d+)?)\s*万元"]),
    dict(key="term", label="服务期限", unit="个月",
         pats=[r"十二个月", r"(\d+)\s*个月", r"服务期一年", r"一年"]),
    dict(key="prepay", label="首付款比例", unit="%",
         pats=[r"首付款?[^0-9]{0,40}(\d+)\s*%", r"合同总价的\s*(\d+)\s*%",
               r"(\d+)\s*%.{0,8}首付", r"支付\s*(\d+)\s*%"]),
    dict(key="penalty", label="甲方逾期违约金", unit="%/日",
         pats=[r"每日按[^。，]{0,20}?(\d+(?:\.\d+)?)\s*%"]),
    dict(key="jurisdiction", label="争议管辖", unit="",
         pats=[r"由([^。，]{2,14}?)人民法院管辖"]),
    dict(key="onsite", label="紧急报修到场时限", unit="小时",
         pats=[r"(\d+)\s*小时(?:内)?到场"]),
    dict(key="sign_date", label="计划签署日", unit="",
         pats=[r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*周?[一二三四五六日]?\s*下午"]),
    dict(key="deliver", label="律师交稿时限", unit="",
         pats=[r"(\d{1,2}) 月 (\d{1,2}) 日\s*(\d{1,2}:\d{2})\s*前"]),
]

CONFIRM_PATS = [r"确认", r"同意", r"批准", r"已签署", r"达成一致"]
NEG_PATS = [r"(未|没|尚未|尚|待|不)确认", r"请先不要", r"待协商", r"另行协商"]
WEIGHT = {"合同": 3, "邮件": 2, "纪要": 2, "聊天": 1, "清单": 2, "模板": 0, "用户确认": 4}
# 冲突时取哪一个口径定稿：min = 取对甲方风险较低的口径
CONFLICT_POLICY = {"prepay": "min"}


@dataclass
class Candidate:
    key: str
    value: str
    ev: Evidence
    quote: str
    confirmed: bool
    weight: int


# 这些词都不是真实取值：律师在条款里写“未知/待定”只是标记待办，不能当事实确认
PLACEHOLDER_EXACT = {
    "无", "略", "空", "未知", "不详", "待定", "待补", "暂无", "未定", "未确定", "未提供",
    "n/a", "na", "tbd", "xxx", "xx", "？", "?", "-", "--", "—", "/", "略去",
}
PLACEHOLDER_SUB = (
    "待补", "待定", "待确认", "待提供", "待核", "待补充", "待落实",
    "不明确", "不确定", "未确定", "未提供", "无法确定", "无法提供", "暂缺", "未填写",
)


def is_placeholder(val):
    """取值是不是占位词/空壳（未知、待补、【待确认】、N/A…）。

    注意：只做整词匹配 + 少数明确词组，避免把“无锡”“园区空间”这类正当取值误杀。
    """
    t = ("" if val is None else str(val)).strip().lower()
    if not t:
        return True
    if any(ch in t for ch in "【】[]"):
        return True
    if t in PLACEHOLDER_EXACT:
        return True
    return any(w in t for w in PLACEHOLDER_SUB)


def _f(v, default=0.0):
    """把事实取值读成数字：容忍 "0.05%"、"0.5％"、"1,200"、"120万元" 这些写法。"""
    if isinstance(v, (int, float)):
        return float(v)
    try:
        t = str(v).strip().replace(",", "").replace("，", "")
        m = re.search(r"-?\d+(?:\.\d+)?", t)
        return float(m.group(0)) if m else default
    except (TypeError, ValueError):
        return default


def _norm(key, raw):
    v = raw.strip()
    if key in ("sign_date", "deliver"):
        m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}:\d{2}))?", v)
        if m:
            s = f"{int(m.group(2))}月{int(m.group(3))}日"
            return f"{s} {m.group(4)}" if m.group(4) else s
    if key == "prepay":
        m = re.search(r"(\d+)", v)
        return int(m.group(1)) if m else v
    if key == "price":
        m = re.search(r"(\d+(?:\.\d+)?)", v)
        return float(m.group(1)) if m else v
    if key == "penalty":
        m = re.search(r"(\d+(?:\.\d+)?)", v)
        return float(m.group(1)) if m else v
    if key == "onsite":
        m = re.search(r"(\d+)", v)
        return int(m.group(1)) if m else v
    if key == "term":
        if "十二" in v or "一年" in v:
            return 12
        m = re.search(r"(\d+)", v)
        return int(m.group(1)) if m else v
    return v


def sentence_around(text, s, e, maxlen=110):
    """截取命中词所在的整句（按中文句读切），避免把半句话当引文。"""
    boundaries = "。！？\n；："
    l = 0
    for i in range(s - 1, -1, -1):
        if text[i] in boundaries:
            l = i + 1
            break
    r = len(text)
    for i in range(e, len(text)):
        if text[i] in boundaries:
            r = i + 1
            break
    seg = text[l:r].strip(" \t\r\n")
    if len(seg) > maxlen:
        seg = seg[:maxlen] + "…"
    return seg


def extract_candidates(evs):
    cands: List[Candidate] = []
    for spec in FACT_SPECS:
        for ev in evs:
            text = ev.text
            for pat in spec["pats"]:
                for m in re.finditer(pat, text):
                    raw = m.group(1) if m.groups() else m.group(0)
                    if spec["key"] == "sign_date" and m.groups() and len(m.groups()) == 2:
                        raw = f"{int(m.group(1))}月{int(m.group(2))}日"
                    if spec["key"] == "deliver" and m.groups() and len(m.groups()) == 3:
                        raw = f"{int(m.group(1))}月{int(m.group(2))}日 {m.group(3)}"
                    val = _norm(spec["key"], raw)
                    if val in ("", None):
                        continue
                    window = text[max(0, m.start() - 45): m.end() + 45]
                    # 金额类：违约金、赔偿、保证金、定金不是合同总价
                    if spec["key"] == "price" and any(
                            w in window for w in ("违约金", "赔偿", "罚款", "保证金", "定金", "押金")):
                        continue
                    quote = sentence_around(text, m.start(), m.end())
                    neg = any(re.search(n, window) for n in NEG_PATS)
                    pos = any(re.search(c, window) for c in CONFIRM_PATS)
                    # 合同草稿本身不算“已确认”：那是对方发来的待审稿
                    # 律师在合同草稿里手动改并确认的内容，直接算已确认
                    confirmed = ((not is_placeholder(val))
                                 and ((ev.kind == "用户确认")
                                      or bool(pos and not neg and ev.kind != "合同")))
                    cands.append(Candidate(spec["key"], val, ev, quote, confirmed,
                                           WEIGHT.get(ev.kind, 1)))
    # 同一来源同一取值只保留一次（多个正则命中同一句话）
    seen, uniq = set(), []
    for c in cands:
        k = (c.key, c.ev.eid, str(c.value))
        if k in seen:
            continue
        seen.add(k)
        uniq.append(c)
    return uniq


def build_facts(evs, cands, schema=None):
    """按 schema（默认内置 8 项）汇总候选，产出两项状态：已确认 / 待确认。"""
    schema = schema or FACT_SPECS
    facts = {}
    for spec in schema:
        key = spec["key"]
        cs = [c for c in cands if c.key == key]
        if not cs:
            continue
        cs.sort(key=lambda c: (c.confirmed, c.ev.ts or "", c.weight), reverse=True)
        best = cs[0]
        best_value = best.value
        vals = []
        for c in cs:
            if c.value not in vals:
                vals.append(c.value)

        missing = False
        if key == "party_b":
            named = [c for c in cs if c.value not in ("全称待补", "全称待定")
                     and not c.value.startswith("签约主体资料")
                     and not is_placeholder(c.value)]
            if named:
                best_value = named[0].value
            else:
                missing = True
                best_value = "待补"

        conflict = len(vals) > 1 and not best.confirmed
        if key == "party_b":
            named_vals = []
            for c in cs:
                if (c.value not in ("全称待补", "全称待定")
                        and not str(c.value).startswith("签约主体资料")
                        and not is_placeholder(c.value)):
                    if c.value not in named_vals:
                        named_vals.append(c.value)
            conflict = len(named_vals) > 1
        # “已确认”= 有明确的确认表述，或至少两处独立材料互相印证；单份草案一律待确认
        independent = len({c.ev.eid for c in cs})
        settled = best.confirmed or independent >= 2
        status = "已确认" if (settled and not conflict and not missing) else "待确认"

        decision, reason = best.value, "取最新且证据权重最高的说法"
        if conflict:
            policy = CONFLICT_POLICY.get(key)
            if policy == "min":
                decision = min(vals)
                reason = "取对甲方风险较低的口径定稿，较高口径列为附条件谈判项"
            else:
                decision = best.value
                reason = "取证据权重最高且时间最新的说法"

        facts[key] = dict(key=key, label=spec["label"], unit=spec.get("unit", ""),
                          value=best_value,
                          decision=decision, decision_reason=reason,
                          status=status, confirmed=bool(best.confirmed),
                          conflict=conflict, missing=missing, values=vals,
                          sources=[dict(eid=c.ev.eid, source=c.ev.source, kind=c.ev.kind,
                                        ts=c.ev.ts, speaker=c.ev.speaker, role=c.ev.role,
                                        party=c.ev.party, title=c.ev.title,
                                        label=c.ev.label(), quote=c.quote,
                                        confirmed=c.confirmed, why="", group=-1, rep=True)
                                   for c in cs])
    return facts


# --------------------------------------------------------------------------
# 2.5 用 LLM 读证据、写来源说明、合并重复说法
# --------------------------------------------------------------------------
GROUP_SYSTEM = (
    "你是资深合同律师助理。用户会给你同一项合同事实在若干材料中的出现记录。"
    "你要做两件事："
    "1) 判断哪些记录表达的是同一个说法（内容相同，或只是措辞/格式不同），把它们归为一组；"
    "2) 为每一组写一句 18~30 字的中文说明，讲清这条材料在说什么、它在定稿中扮演什么角色"
    "（例如：构成 V2 口径、是旧版本内容、只是内部目标尚未确认、属于甲方审批依据）。"
    "严格约束："
    "- 只描述材料本身，不要换算比例或金额，不要复述原文，不要写“该材料表明”这类空话；"
    "- 不要给出法律结论、不要评价条款是否公平、不要说“可以直接沿用/无需修改”；"
    "- 说明要像律师写给同事的批注，简洁、具体、可核对。"
    "只输出 JSON：{\"groups\":[{\"ids\":[0,2],\"why\":\"...\"}]}，ids 是记录下标，必须覆盖全部记录。"
)


def _fallback_groups(f, srcs):
    """无 LLM 时的规则合并：同一取值 + 引文相似 → 同一组。"""
    groups = {}
    for i, s in enumerate(srcs):
        sig = (str(f["value"]), re.sub(r"\s+", "", s["quote"])[:18])
        groups.setdefault(sig, []).append(i)
    return [dict(ids=v, why="") for v in groups.values()]


# --------------------------------------------------------------------------
# 2.4 LLM 兜底抽取：覆盖规则抓不到的写法（“八成”“壹佰贰拾万元”）
# --------------------------------------------------------------------------
EXTRACT_SYSTEM = (
    "你是合同审查助手。用户会给出【材料片段】和一份【必须确认的事实清单】。\n"
    "请对清单里的每条事实，从材料中找出它的取值与出处：\n"
    "- 只抽材料里**明确出现**的内容，找不到就跳过，绝对不要推测或补全；\n"
    "- value 只要取值本身：金额写成万元数字，比例写成百分数数字，期限写成月数，"
    "时限写成小时数字，文本类写材料里的原短语（如“乙方所在地”）；\n"
    "- eid 必须来自输入里的 id 字段，不能编造；quote 摘材料原文，不超过 60 字。\n"
    "输出 JSON：{\"facts\":[{\"key\":\"...\",\"value\":\"...\",\"eid\":\"...\",\"quote\":\"...\"}]}"
)


def llm_extract(evs, schema=None):
    """按事实清单抽取；失败返回空列表，不影响主流程。"""
    # 没有 key 也能用缓存里已有的结果（ask_json 先查缓存再发请求）
    if os.environ.get('CT_NO_LLM') == '1':
        return []
    schema = schema or FACT_SPECS
    payload = {
        "事实清单": [{"key": s["key"], "label": s["label"],
                      "unit": s.get("unit", ""), "为什么必须确认": s.get("why", "")}
                     for s in schema],
        "材料片段": [{"id": e.eid, "kind": e.kind, "time": e.ts,
                      "speaker": (e.party + " " + e.speaker).strip(), "text": e.text[:280]}
                     for e in evs],
    }
    out = llm.ask_json("extract", EXTRACT_SYSTEM, json.dumps(payload, ensure_ascii=False))
    if not out or not isinstance(out.get("facts"), list):
        return []
    by_eid = {e.eid: e for e in evs}
    keys = {s["key"] for s in schema}
    cands = []
    for item in out["facts"]:
        key = item.get("key")
        eid = item.get("eid")
        if key not in keys or eid not in by_eid:
            continue
        val = _norm(key, str(item.get("value", "")).strip())
        if val in ("", None):
            continue
        quote = (item.get("quote") or "").strip()[:120] or by_eid[eid].quote(80)
        # 保守合并：LLM 候选只补覆盖，不赋“已确认”权威，权重低于任何书面材料
        cands.append(Candidate(key, val, by_eid[eid], quote, False, 1))
    return cands


# --------------------------------------------------------------------------
# 2.45 LLM 判定场景：这次要确认哪些事实
# --------------------------------------------------------------------------
SCENARIO_SYSTEM = (
    "你在帮一位业务人员清点材料：先判断这是什么场景，再列出『在落笔或签字之前必须确认的事实』。\n"
    "要求：\n"
    "- 数量 4~10 条，只列这份材料里真正决定结论的要素，不要泛泛而谈；\n"
    "- **只列可以填进合同空白的要素**（当事人、金额、比例、期限、时间、地点、范围、标准、数量），"
    "不要列条款写法、责任安排、风险评价这类内容；\n"
    "- key 用英文小写下划线；如果属于通用合同要素，尽量复用这些 key："
    "party_a、party_b、price、term、prepay、penalty、jurisdiction、onsite、sign_date、deliver、"
    "service_scope、acceptance、payment、termination、confidentiality、liability；\n"
    "- label 用 4~8 个中文字，unit 填单位（万元 / % / 个月 / 小时 / 日，可为空）；\n"
    "- why 用 20 字以内说明「不确认会有什么后果」，要具体。\n"
    "输出 JSON：{\"scenario\":\"场景名\",\"facts\":[{\"key\":\"...\",\"label\":\"...\",\"unit\":\"...\",\"why\":\"...\"}]}"
)


def propose_facts(evs):
    """让 LLM 根据材料判定场景与关键事实清单；无 key 时返回 None。"""
    if not evs:
        return None
    payload = [{"id": e.eid, "kind": e.kind, "time": e.ts,
                "speaker": (e.party + " " + e.speaker).strip(), "text": e.text[:240]}
               for e in evs[:60]]
    out = llm.ask_json("schema", SCENARIO_SYSTEM, json.dumps(payload, ensure_ascii=False))
    if not out or not isinstance(out.get("facts"), list):
        return None
    facts = []
    for f in out["facts"]:
        key = str(f.get("key", "")).strip()
        label = str(f.get("label", "")).strip()
        if not key or not label:
            continue
        facts.append(dict(key=key, label=label, unit=str(f.get("unit", "")).strip(),
                          why=str(f.get("why", "")).strip(), pats=[]))
    if not facts:
        return None
    return dict(scenario=str(out.get("scenario", "")).strip() or "未命名场景", facts=facts)


def merge_schema(base, proposed):
    """内置要素 + LLM 提出的场景要素。

    同一个 key：保留内置的抽取规则，但**用 LLM 给的场景化名称/单位/理由**
    （例如采购合同里 term 应叫"质保期"而不是"服务期限"）。
    内置没有的 key：直接追加。
    """
    pf = {f["key"]: f for f in (proposed or {}).get("facts", [])}
    out = []
    for s in base:
        p = pf.get(s["key"])
        if p:
            s2 = dict(s)
            s2["label"] = p.get("label") or s["label"]
            s2["unit"] = s.get("unit") or p.get("unit", "")
            s2["why"] = p.get("why", "")
            out.append(s2)
        else:
            out.append(dict(s))
    base_keys = {s["key"] for s in base}
    out += [f for k, f in pf.items() if k not in base_keys]
    return out


def enrich_and_group(facts, use_llm=True):
    for key, f in facts.items():
        srcs = f["sources"]
        groups = None
        if use_llm:
            payload = {
                "事实": f["label"],
                "当前状态": f["status"],
                "记录": [
                    {"id": i, "来源": s["eid"], "类型": s["kind"], "时间": s["ts"],
                     "说话人": f'{s["party"]} {s["speaker"]}'.strip(), "引文": s["quote"]}
                    for i, s in enumerate(srcs)
                ],
            }
            out = llm.ask_json("group", GROUP_SYSTEM,
                               json.dumps(payload, ensure_ascii=False))
            if out and isinstance(out.get("groups"), list):
                groups = []
                covered = set()
                for g in out["groups"]:
                    ids = [i for i in g.get("ids", []) if isinstance(i, int) and 0 <= i < len(srcs)]
                    if not ids:
                        continue
                    covered.update(ids)
                    groups.append({"ids": ids, "why": (g.get("why") or "").strip()})
                for i in range(len(srcs)):
                    if i not in covered:
                        groups.append({"ids": [i], "why": ""})
        if not groups:
            groups = _fallback_groups(f, srcs)

        # 组内按时间倒序，最新一条做代表；其余折叠
        for gi, g in enumerate(groups):
            members = sorted(g["ids"], key=lambda i: (srcs[i]["ts"] or "",), reverse=True)
            for rank, i in enumerate(members):
                srcs[i]["group"] = gi
                srcs[i]["rep"] = (rank == 0)
                srcs[i]["why"] = g.get("why", "")
            groups[gi]["rep_index"] = members[0]
            groups[gi]["members"] = members

        # 组之间：代表条目的时间倒序
        groups.sort(key=lambda g: (srcs[g["rep_index"]]["ts"] or ""), reverse=True)
        for gi, g in enumerate(groups):
            for i in g["ids"]:
                srcs[i]["group"] = gi
        f["groups"] = groups
    return facts


# --------------------------------------------------------------------------
# 3. 法源库
# --------------------------------------------------------------------------
LAW = {
    "470": dict(name="《民法典》第470条", text="合同内容由当事人约定，一般包括当事人姓名或名称和住所、标的、数量、质量、价款或者报酬、履行期限地点和方式、违约责任、解决争议的方法。",
                use="检查起草合同是否覆盖法定必备条款"),
    "509": dict(name="《民法典》第509条", text="当事人应当按照约定全面履行自己的义务，并遵循诚信原则，根据合同性质、目的和交易习惯履行通知、协助、保密等义务。",
                use="服务标准、配合义务、通知义务的落脚点"),
    "577": dict(name="《民法典》第577条", text="当事人一方不履行合同义务或者履行合同义务不符合约定的，应当承担继续履行、采取补救措施或者赔偿损失等违约责任。",
                use="乙方延期、未达服务标准的责任基础"),
    "585": dict(name="《民法典》第585条", text="当事人可以约定违约金；约定的违约金低于造成的损失的，可以请求增加；过分高于造成的损失的，可以请求适当减少。",
                use="对 0.5%/日 的单边高额违约金提出调整"),
    "591": dict(name="《民法典》第591条", text="一方违约后，对方应当采取适当措施防止损失扩大；未采取适当措施致使损失扩大的，不得就扩大的损失请求赔偿。",
                use="服务中断时甲方的减损义务与救济衔接"),
    "593": dict(name="《民法典》第593条", text="当事人一方因第三人的原因造成违约的，应当依法向对方承担违约责任；其与第三人之间的纠纷，依照法律规定或者按照约定处理。",
                use="击穿“合作单位原因不承担责任”的免责条款"),
    "563": dict(name="《民法典》第563条", text="因不可抗力致不能实现合同目的、一方明确表示或以行为表明不履行主要债务、迟延履行主要债务经催告后在合理期限内仍未履行等情形，当事人可以解除合同。",
                use="服务长期中断时的解除权设计"),
    "502": dict(name="《民法典》第502条", text="依法成立的合同，自成立时生效，但是法律另有规定或者当事人另有约定的除外。",
                use="生效条件与附件确认的先后关系"),
    "510": dict(name="《民法典》第510条", text="合同生效后，当事人就质量、价款或者报酬、履行地点等内容没有约定或者约定不明确的，可以协议补充；不能达成补充协议的，按照合同相关条款或者交易习惯确定。",
                use="附件一未提供、验收标准空白的补正路径"),
    "cpl35": dict(name="《民事诉讼法》第35条", text="合同或者其他财产权益纠纷的当事人可以书面协议选择被告住所地、合同履行地、合同签订地、原告住所地、标的物所在地人民法院管辖。",
                  use="把管辖从乙方所在地改到甲方住所地的合法性依据"),
    "465": dict(name="《民法典》第465条", text="依法成立的合同，受法律保护。依法成立的合同，仅对当事人具有法律约束力，但是法律另有规定的除外。",
                use="合同相对性：乙方不能拿“合作单位”当挡箭牌对甲方免责"),
    "496": dict(name="《民法典》第496条", text="采用格式条款订立合同的，提供方应遵循公平原则确定权利义务，并采取合理方式提示对方注意免除或减轻其责任等与对方有重大利害关系的条款；未履行提示或说明义务，致使对方没有注意或者理解该条款的，对方可以主张该条款不成为合同的内容。",
                use="对方模板中的免责、限额条款若未提示说明，可主张不成为合同内容"),
    "497": dict(name="《民法典》第497条", text="格式条款不合理地免除或者减轻提供方责任、加重对方责任、限制对方主要权利，或者排除对方主要权利的，该条款无效。",
                use="“合作单位原因一律不承担责任”属于典型的不合理免责"),
    "506": dict(name="《民法典》第506条", text="合同中的下列免责条款无效：（一）造成对方人身损害的；（二）因故意或者重大过失造成对方财产损失的。",
                use="巡检/配电类服务若因重大过失造成财产损失，免责条款不能对抗"),
    "533": dict(name="《民法典》第533条", text="合同成立后，合同的基础条件发生当事人在订立合同时无法预见的、不属于商业风险的重大变化，继续履行对一方明显不公平的，受不利影响方可以请求重新协商；协商不成的，可以请求人民法院或仲裁机构变更或者解除合同。",
                use="一年期服务合同的价格调整与重新协商机制"),
    "590": dict(name="《民法典》第590条", text="当事人一方因不可抗力不能履行合同的，根据不可抗力的影响，部分或者全部免除责任；应当及时通知对方并在合理期限内提供证明。",
                use="服务中断免责的边界：只有不可抗力，不含“合作单位掉链子”"),
    "770": dict(name="《民法典》第770条", text="承揽合同是承揽人按照定作人的要求完成工作，交付工作成果，定作人支付报酬的合同；承揽包括加工、定作、修理、复制、测试、检验等工作。",
                use="巡检、维护、维修在性质上接近承揽，可参照承揽合同规则"),
    "772": dict(name="《民法典》第772条", text="承揽人应当以自己的设备、技术和劳力完成主要工作，但当事人另有约定的除外；承揽人将其承揽的主要工作交由第三人完成的，应当就该第三人完成的工作成果向定作人负责，未经定作人同意的，定作人也可以解除合同。",
                use="专项维修外包给合作单位，乙方仍须对成果负责，甲方还可解除"),
    "773": dict(name="《民法典》第773条", text="承揽人可以将其承揽的辅助工作交由第三人完成；承揽人将其承揽的辅助工作交由第三人完成的，应当就该第三人完成的工作成果向定作人负责。",
                use="即便只是辅助工作外包，责任仍在乙方"),
    "781": dict(name="《民法典》第781条", text="承揽人交付的工作成果不符合质量要求的，定作人可以合理选择请求承揽人承担修理、重作、减少报酬、赔偿损失等违约责任。",
                use="没达到巡检/维护标准时的救济：减报酬、赔偿、重作"),
    "787": dict(name="《民法典》第787条", text="定作人在承揽人完成工作前可以随时解除合同，造成承揽人损失的，应当赔偿损失。",
                use="甲方在服务期内更换供应商的退出通道"),
    "929": dict(name="《民法典》第929条", text="有偿的委托合同，因受托人的过错造成委托人损失的，委托人可以请求赔偿损失；无偿的委托合同，因受托人的故意或者重大过失造成委托人损失的，委托人可以请求赔偿损失。",
                use="报修协调、代甲方对接维修单位时的受托人责任"),
    "esl14": dict(name="《电子签名法》第14条", text="可靠的电子签名与手写签名或者盖章具有同等的法律效力。",
                  use="线上签署与扫描件的效力说明"),
}


# --------------------------------------------------------------------------
# 4. 风险规则
# --------------------------------------------------------------------------
def find_ev(evs, ref):
    for e in evs:
        if e.eid == ref or e.ref == ref:
            return e
    return None


def detect_risks(evs, facts):
    risks = []

    def add(rid, title, level, eids, laws, clause, suggest, detail="", facts=None):
        risks.append(dict(id=rid, title=title, level=level, evidence=eids, laws=laws,
                          clause=clause, suggest=suggest, detail=detail, facts=facts or []))

    # R01 首付款比例冲突
    f = facts.get("prepay")
    if f and f["conflict"]:
        add("R01", "首付款比例存在两个版本，且尚未取得双方确认", "高",
            ["MAIL-01", "A01", "MAIL-03", "A03", "MSG-06", "MTG-01"], ["502", "510"], "C4",
            "正文按 50% 定稿（财务审批基础），80% 列为谈判项，只有书面确认后才生效",
            f"V1 与 MAIL-01 为 {f['values'][0]}%，V2 与 MAIL-03 为 {f['values'][-1]}%；财务在 MSG-06 明确“请先不要把 80% 当成审批通过的条件”。",
            facts=["prepay"])

    # R02 乙方主体信息缺失
    if facts.get("party_b", {}).get("missing"):
        add("R02", "乙方签约主体、住所、开票信息均未确定", "高",
            ["A01", "MAIL-02", "MSG-04", "TEL-01"], ["470"], "C1",
            "把主体信息设为签署前置条件：乙方书面提供并盖章确认后方可签署与开票",
            "材料中出现“【全称待补】”“等园区财务确认”“还在向财务核对”，说明签约主体尚未落定。",
            facts=["party_b"])

    # R03 免责条款
    if any("不承担任何责任" in e.text for e in evs):
        add("R03", "“合作单位原因导致中断，乙方不承担责任”条款可被击穿", "高",
            ["A01", "A03", "MSG-03"], ["593", "772", "773", "497"], "C6",
            "改为乙方对其合作单位的服务行为向甲方承担责任，并设置中断扣费与解除权",
            "乙方把专项维修外包给合作单位，但该合作单位属于《民法典》第593条意义上的第三人，乙方仍应向甲方承担违约责任。",
            facts=[])

    # R04 单边违约金
    pen = facts.get("penalty")
    if pen and _f(pen["value"]) >= 0.1:
        add("R04", "仅约定甲方逾期 0.5%/日 违约金，乙方延期却“另行协商”", "高",
            ["A01", "A03"], ["585", "577"], "C6",
            "改为双方对等费率并设上限，年化 182.5% 明显高于损失，存在被调整的风险",
            "0.5%/日折年化约 182.5%，远超司法实践通常参照的 LPR 四倍区间。",
            facts=["penalty"])

    # R05 管辖
    j = facts.get("jurisdiction")
    if j and "乙方" in str(j["value"]):
        add("R05", "争议由乙方所在地法院管辖，对甲方不利", "中",
            ["A01", "A03"], ["cpl35", "470"], "C7",
            "改为甲方住所地或合同履行地法院管辖",
            "合同履行地为甲方园区，选择甲方住所地符合《民事诉讼法》第35条列举的连接点。",
            facts=["jurisdiction"])

    # R06 附件一悬空
    referenced = any("附件一" in e.text for e in evs)
    provided = (any(("验收" in e.source) for e in evs)
                or any(e.kind == "清单" and "验收标准" in e.text for e in evs)
                or any(re.search(r"附件一[^。]{0,24}(已确认|已签章|签章|已签署|一并签章)", e.text) for e in evs))
    if referenced and not provided:
        add("R06", "第4.2条把验收标准挂到附件一，但附件一尚未提供", "高",
            ["A01", "MAIL-04", "A04"], ["510", "470"], "C5",
            "附件一作为签署前置条件；未确认前付款条件不成立，避免出现“无标准的验收”",
            "A04 只是讨论稿，MAIL-04 明确“附件一还在整理”。",
            facts=[])

    # R07 到场时限系内部目标
    on = facts.get("onsite")
    if on and on["status"] != "确认":
        add("R07", "“2 小时到场”是甲方生产部门的内部目标，尚未取得乙方承诺", "中",
            ["MSG-07", "MTG-01"], ["509", "470"], "C6",
            "写成甲方要求并留出乙方书面确认栏，未确认前不作为乙方义务",
            "周原在 MSG-07 说“两小时是我们内部提出的目标，还要和对方确认”，园区方只答“优先派单，时限未定”。",
            facts=["onsite"])

    # R08 服务期起算
    if any("自乙方进场之日起" in e.text for e in evs):
        add("R08", "服务期限自“乙方进场之日”起算，进场日未定，期限处于浮动状态", "中",
            ["A01", "A03"], ["510"], "C3",
            "锚定进场日：签署后 10 日内书面确认，逾期以甲方启用日为准",
            "期限起算点不确定会直接影响付款节奏与服务费计算区间。",
            facts=["term"])

    # R09 支付与验收脱钩
    if facts.get("prepay"):
        add("R09", "首付款比例偏高且与验收结果无关，甲方预付风险集中", "中",
            ["A03", "TEL-01", "MAIL-03"], ["509", "591"], "C4",
            "提高预付比例时同步要求履约保函或第三方担保，并把尾款与验收挂钩",
            "120 万元一年期中，80% 即 96 万元在服务尚未发生时支付。",
            facts=["prepay"])

    # R10 签署倒排
    add("R10", "签署日与律师交稿日倒排过紧，补件未完成即签署", "中",
        ["MAIL-02", "MTG-01"], ["502"], "C8",
        "把“附件一确认 + 乙方主体资料”列为签署前置条件，倒排交付清单",
        "计划 11 月 27 日周五下午签署，律师仅 11 月 26 日 17:30 前出一版，主体与附件一均未到位。",
        facts=["sign_date", "deliver"])

    return risks


# --------------------------------------------------------------------------
# 5. 条款化草稿
# --------------------------------------------------------------------------
def fmt(v, unit=""):
    if v is None:
        return "【待补】"
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return f"{v}{unit}"


def draft_clauses(facts, risks, evs):
    def st(*keys):
        vals = [facts[k]["status"] for k in keys if k in facts]
        if not vals or any(v != "已确认" for v in vals):
            return "待确认"
        return "已确认"

    def risk_ids(*rids):
        return [r for r in rids if any(x["id"] == r for x in risks)]

    price = facts.get("price", {}).get("value")
    prepay = facts.get("prepay", {}).get("decision", facts.get("prepay", {}).get("value"))
    term = facts.get("term", {}).get("value", 12)
    pen = facts.get("penalty", {}).get("value")
    prepay_confirmed = facts.get("prepay", {}).get("status") == "已确认" and not facts.get("prepay", {}).get("conflict")
    onsite_confirmed = facts.get("onsite", {}).get("status") == "已确认"
    attach_ready = not any(r["id"] == "R06" for r in risks)
    party_ready = facts.get("party_b", {}).get("status") == "已确认"

    C = []
    party_val = facts.get("party_b", {}).get("value") or "【全称待补】"
    if party_ready:
        c1_text = ("甲方：制造企业（案例称谓，以营业执照登记名称为准）；住所：【待补】。\n"
                   f"乙方：{party_val}；住所：以乙方加盖公章的书面资料为准；统一社会信用代码：【待补】；开户行及账号：【待补】。\n"
                   "双方确认：乙方主体信息已于签署前以加盖公章的书面文件提供，甲方据此签署并开票；"
                   "如乙方主体资料与前述不一致，以加盖公章的书面资料为准。")
    else:
        c1_text = ("甲方：制造企业（案例称谓，以营业执照登记名称为准）；住所：【待补】。\n"
                   "乙方：【全称待补】；住所：【待补】；统一社会信用代码：【待补】；开户行及账号：【待补】。\n"
                   "双方确认：本条乙方主体信息应由乙方于签署前以加盖公章的书面文件提供，甲方据此签署并开票；"
                   "乙方迟延提供的，甲方有权相应顺延签署与付款，且不构成甲方违约。")
    C.append(dict(
        id="C1", title="第一条　签约主体",
        text=c1_text,
        facts=["party_b"], laws=["470"], risks=risk_ids("R02"),
        status=st("party_b"),
        note=("主体信息已落定，可进入签署" if party_ready
              else "主体信息与开票信息均未落定，是本合同中唯一“无法自行填补”的空白。")))

    C.append(dict(
        id="C2", title="第二条　服务范围与服务标准",
        text=("2.1 乙方负责甲方园区公共配电设施巡检、装卸区维护及故障报修协调，具体服务事项与标准以附件一《服务内容及验收标准》为准。\n"
              "2.2 附件一应于签署前由双方确认并签章；附件一未确认的，第四条付款条件不成立，甲方不承担逾期付款责任。\n"
              "2.3 专项维修由乙方协调合作单位实施。乙方对其合作单位的选任、管理与服务行为向甲方承担责任。"),
        facts=[], laws=["470", "509", "593", "772"], risks=risk_ids("R03", "R06"),
        status=("已确认" if attach_ready else "待确认"),
        note=("附件一已签章，服务标准可作为验收依据" if attach_ready
              else "附件一只有讨论稿（A04），标准尚未成形。")))

    C.append(dict(
        id="C3", title="第三条　服务期限与进场",
        text=(f"3.1 服务期限为 {fmt(term)} 个月，自双方书面确认的进场之日起算。\n"
              "3.2 进场日应于签署后 10 日内由双方书面确认；逾期未确认的，以甲方书面通知的园区启用日为进场日。\n"
              "3.3 新区域启用前，双方应完成一次设施交接检查，检查记录作为附件二，交接未完成的区域不纳入计费范围。"),
        facts=["term"], laws=["510"], risks=risk_ids("R08"),
        status=st("term"), note="期限起算点已锚定，避免“进场日未定→服务期浮动”。"))

    if prepay_confirmed:
        c4_text = (f"4.1 合同总价为人民币 {fmt(price, ' 万元')}（含税），服务期一年。\n"
                   f"4.2 首付款：甲方于协议签署后五个工作日内支付合同总价的 {fmt(prepay, '%')}"
                   f"（即 {fmt(int((price or 0) * (prepay or 0) / 100), ' 万元')}）。该比例已由双方书面确认。\n"
                   "4.3 风险缓释：因首付比例提高，乙方应于签约同日提供同等金额的履约保函或第三方担保；未提供的，甲方按 50% 支付，其余转为验收后支付。\n"
                   "4.4 乙方应于每期收款前开具等额增值税专用发票，票面信息以第 1 条确认的开票资料为准。")
    else:
        c4_text = (f"4.1 合同总价为人民币 {fmt(price, ' 万元')}（含税），服务期一年。\n"
                   f"4.2 首付款：甲方于协议签署后五个工作日内支付合同总价的 {fmt(prepay, '%')}"
                   f"（即 {fmt(int((price or 0) * (prepay or 0) / 100), ' 万元')}）。\n"
                   "4.3 提高首付比例的处理：如双方书面确认将首付提高至 80%（96 万元），应同时满足下列条件后生效："
                   "①乙方提供同等金额的履约保函或第三方担保；②尾款与附件一验收结果挂钩；③甲方保留乙方根本违约时全额追回预付款的权利。\n"
                   "4.4 乙方应于每期收款前开具等额增值税专用发票，票面信息以第 1 条确认的开票资料为准。")
    C.append(dict(
        id="C4", title="第四条　合同价款与支付",
        text=c4_text,
        facts=["price", "prepay"], laws=["502", "509"], risks=risk_ids("R01", "R09"),
        status=st("price", "prepay"),
        note=("80% 已经双方书面确认，正文按 80% 定稿并同步加担保条款"
              if prepay_confirmed else
              "50% 定稿、80% 列为附条件谈判项，正文不出现“双重口径”")))

    C.append(dict(
        id="C5", title="第五条　验收与整改",
        text=("5.1 以附件一约定的服务标准为验收依据。乙方按月提交服务记录，内容包括巡检日期、异常与处理结果、报修响应与闭环时间。\n"
              "5.2 甲方在收到服务记录后 5 个工作日内完成验收；不合格项由乙方在 3 个工作日内整改并复验，复验仍不合格的按第 6.2 条处理。\n"
              "5.3 附件一签署前，甲方按服务记录与现场抽查进行阶段性验收，该阶段性验收不作为对最终标准的放弃。"),
        facts=[], laws=["509", "510"], risks=risk_ids("R06"),
        status=("已确认" if attach_ready else "待确认"),
        note=("附件一已签章，验收链路闭合" if attach_ready else "验收标准依赖附件一，签前必须落定。")))

    c6_onsite = ("6.5 紧急报修到场时限：乙方已书面确认 2 小时内到场，夜间联系人由园区值班经理担任。"
                 "超过时限未到场的，按 6.1 计违约金；当月累计超时 3 次的，甲方有权扣减当月服务费的 5%。"
                 if onsite_confirmed else
                 "6.5 紧急报修到场时限：甲方要求 2 小时内到场。该时限经乙方书面确认后生效；确认前按“优先派单、及时响应”执行。")
    C.append(dict(
        id="C6", title="第六条　违约责任与服务中断",
        text=(f"6.1 对等违约金：任何一方迟延履行付款或服务义务的，每逾期一日按应付未付金额或当期服务费的 0.05% 支付违约金；"
              f"单方累计不超过合同总价的 20%。（原稿为甲方 0.5%/日、乙方“另行协商”，本稿改为对等并设上限。）\n"
              "6.2 乙方延期或未达服务标准的，应继续履行、采取补救措施并赔偿甲方实际损失；违约金不足以弥补损失的，乙方应补足差额。\n"
              "6.3 服务中断：因乙方合作单位原因导致服务中断的，乙方仍应向甲方承担违约责任，不得以合作单位原因为由免责。"
              "中断超过 24 小时的，甲方有权按日扣减服务费；超过 72 小时的，甲方有权解除协议并要求赔偿。\n"
              "6.4 甲方逾期付款的，乙方应先书面催告；甲方在 10 个工作日内补正的，不视为违约，亦不计违约金。\n"
              + c6_onsite),
        facts=["penalty", "onsite"], laws=["585", "577", "591", "593", "772", "773", "590", "497"],
        risks=risk_ids("R03", "R04", "R07"), status=st("onsite"),
        note=("到场时限已取得乙方书面承诺，6.5 转为可执行条款"
              if onsite_confirmed else
              "三条高风险条款（单边违约金、第三方免责、时限未承诺）集中在本条处理。")))

    C.append(dict(
        id="C7", title="第七条　争议解决",
        text=("7.1 因本协议引起的争议，双方应先行协商；协商不成的，提交甲方住所地人民法院诉讼解决。\n"
              "7.2 争议解决期间，不影响本协议其他条款的继续履行。"),
        facts=["jurisdiction"], laws=["cpl35"], risks=risk_ids("R05"),
        status=st("jurisdiction"), note="由乙方所在地改为甲方住所地，履行地在甲方园区，连接点成立。"))

    gates = [
        "①乙方主体与开票资料齐备" + (f"（已完成：{facts.get('party_b', {}).get('value')}）" if party_ready else "（未完成）"),
        "②附件一经双方签章" + ("（已完成）" if attach_ready else "（未完成，现仅有讨论稿）"),
        "③紧急报修到场时限经乙方书面确认" + ("（已完成）" if onsite_confirmed else "（未完成）"),
    ]
    gates_txt = "8.3 签署前置条件：" + "；".join(gates) + "。"
    gates_txt += ("上述条件已全部满足，可按计划签署。"
                  if (party_ready and attach_ready and onsite_confirmed)
                  else "条件未齐备前，建议不进入签署。")
    C.append(dict(
        id="C8", title="第八条　生效、附件与待补材料",
        text=("8.1 本协议自双方加盖公章或合同专用章之日起生效，一式两份，双方各执一份，具有同等效力。\n"
              "8.2 附件清单：附件一《服务内容及验收标准》（" + ("已签章" if attach_ready else "待确认") +
              "）；附件二《设施交接检查记录》（待完成）；附件三《服务记录与验收表单》（模板）。\n"
              + gates_txt + "\n"
              "8.4 签署计划：计划 11 月 27 日（周五）下午签署；律师须于 11 月 26 日 17:30 前交付本稿。"),
        facts=["sign_date", "deliver", "party_b"], laws=["502", "470"], risks=risk_ids("R10", "R02"),
        status=st("sign_date", "deliver", "party_b"),
        note=("前置条件已全部满足，可进入签署流程"
              if (party_ready and attach_ready and onsite_confirmed)
              else "把倒排时间与前置条件写进正文，避免“带病签署”")))

    return C


# --------------------------------------------------------------------------
# 6. 渲染
# --------------------------------------------------------------------------
def clause_sources(c, facts):
    ids = []
    for k in c.get("facts", []):
        for s in facts.get(k, {}).get("sources", []):
            if s["eid"] not in ids:
                ids.append(s["eid"])
    return ids[:6]


def render_docx(path, clauses, facts, risks, evs):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(10.5)

    h = doc.add_heading("园区配套服务合作协议（谈判稿）", level=0)
    sub = doc.add_paragraph("ContractTrace 生成 · 条款级溯源版本　｜　生成时间："
                            + dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for c in clauses:
        doc.add_heading(c["title"], level=1)
        for line in c["text"].split("\n"):
            doc.add_paragraph(line)

    # 附录 A：待确认与待补材料
    doc.add_page_break()
    doc.add_heading("附录 A　待确认、待补材料清单", level=1)
    rows = [("编号", "事项", "状态", "来源", "影响")]
    for i, (k, f) in enumerate(facts.items(), 1):
        if f["status"] != "已确认":
            rows.append((f"Q{i}", f["label"], f["status"],
                         "、".join(s["eid"] for s in f["sources"][:4]),
                         "直接影响第一条/第四条/第六条定稿"))
    rows.append(("Q99", "附件一《服务内容及验收标准》", "待确认", "MAIL-04、A04",
                 "第二条、第五条无标准可依"))
    t = doc.add_table(rows=len(rows), cols=5)
    t.style = "Table Grid"
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            cell = t.cell(i, j)
            cell.text = str(v)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)

    # 附录 B：条款溯源表
    doc.add_heading("附录 B　条款溯源表", level=1)
    doc.add_paragraph("说明：每条条款均可回指到具体材料与法源，评委可据此逐条核对。")
    rows = [("条款", "状态", "依据材料", "法条", "风险")]
    for c in clauses:
        srcs = clause_sources(c, facts)
        rows.append((c["title"].split("　")[0], c["status"],
                     "、".join(srcs) or "模板条款",
                     "、".join(LAW[l]["name"].replace("《民法典》", "") for l in c["laws"]),
                     "、".join(c["risks"]) or "-"))
    t = doc.add_table(rows=len(rows), cols=5)
    t.style = "Table Grid"
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            cell = t.cell(i, j)
            cell.text = str(v)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)

    # 附录 C：风险与谈判要点
    doc.add_heading("附录 C　风险清单与谈判要点", level=1)
    for r in risks:
        p = doc.add_paragraph()
        p.add_run(f"[{r['id']}·{r['level']}] {r['title']}").bold = True
        doc.add_paragraph("命中材料：" + "、".join(r["evidence"]))
        doc.add_paragraph("法律依据：" + "、".join(LAW[l]["name"] for l in r["laws"]))
        doc.add_paragraph("处理建议：" + r["suggest"])
        if r["detail"]:
            doc.add_paragraph("判断依据：" + r["detail"])

    # 附录 D：法源索引
    doc.add_heading("附录 D　法源索引", level=1)
    for k, v in LAW.items():
        doc.add_paragraph(f"{v['name']}：{v['text']}（本稿用途：{v['use']}）")

    doc.save(path)


def render_markdown(path, clauses, facts, risks, evs, meta):
    L = [f"# 园区配套服务合作协议（谈判稿）", "",
         f"> ContractTrace 生成 · {meta['generated_at']} · 版本 {meta['version']}", "",
         "## 条款", ""]
    for c in clauses:
        L += [f"### {c['title']}", "", c["text"], "",
              f"- 状态：**{c['status']}**　|　依据材料：{'、'.join(clause_sources(c, facts)) or '模板条款'}　|　法源：{'、'.join(LAW[l]['name'] for l in c['laws'])}",
              f"- 风险：{'、'.join(c['risks']) or '-'}", f"- 备注：{c['note']}", ""]
    L += ["## 风险清单", ""]
    for r in risks:
        L += [f"### [{r['id']}·{r['level']}] {r['title']}", "",
              f"- 命中材料：{'、'.join(r['evidence'])}",
              f"- 法律依据：{'、'.join(LAW[l]['name'] for l in r['laws'])}",
              f"- 处理建议：{r['suggest']}"]
        if r["detail"]:
            L.append(f"- 判断依据：{r['detail']}")
        L.append("")
    open(path, "w", encoding="utf-8").write("\n".join(L))


# --------------------------------------------------------------------------
# 7. 版本与变更单
# --------------------------------------------------------------------------
def file_hashes(d):
    h = {}
    for f in sorted(os.listdir(d)):
        p = os.path.join(d, f)
        if os.path.isfile(p) and not f.startswith(("_", "~$", ".")):
            h[f] = hashlib.sha256(open(p, "rb").read()).hexdigest()[:16]
    return h


def diff_runs(prev_trace, cur_trace):
    if not prev_trace:
        return dict(changed=[], added=[], removed=[], files_changed=[],
                    summary="首次生成，无历史版本可比对")
    pc = {c["id"]: c for c in prev_trace["clauses"]}
    cc = {c["id"]: c for c in cur_trace["clauses"]}
    changed, added, removed = [], [], []
    for cid, c in cc.items():
        if cid not in pc:
            added.append(cid)
        elif pc[cid]["text"] != c["text"] or pc[cid]["status"] != c["status"]:
            changed.append(dict(id=cid, title=c["title"], before=pc[cid]["text"],
                                after=c["text"], status_before=pc[cid]["status"],
                                status_after=c["status"]))
    for cid in pc:
        if cid not in cc:
            removed.append(cid)
    pf = prev_trace.get("input_files", {})
    cf = cur_trace.get("input_files", {})
    files_changed = [f for f in cf if pf.get(f) != cf[f]]
    return dict(changed=changed, added=added, removed=removed,
                files_changed=files_changed,
                summary=f"变更文件 {files_changed or '无'}；条款变更 {[c['id'] for c in changed] or '无'}")


# --------------------------------------------------------------------------
# 8. 主流程
# --------------------------------------------------------------------------
def run(materials_dir, out_dir, tag=""):
    os.makedirs(out_dir, exist_ok=True)
    use_llm = os.environ.get("NO_LLM") != "1"
    evs = load_evidence(materials_dir)

    # 1) 先让 LLM 判断场景与"这次必须确认哪些事实"，再与内置要素合并
    proposed = propose_facts(evs) if use_llm else None
    schema = merge_schema(FACT_SPECS, proposed)
    scenario = (proposed or {}).get("scenario", "")

    # 2) 规则抽（覆盖内置要素，精确） + LLM 抽（覆盖场景要素，抗改写）
    #    人工确认的文本只按它声明的事实参与，不参与通用抽取，避免把历史条款里的旧值再抽回来
    core_evs = [e for e in evs if e.kind != "用户确认"]
    cands = extract_candidates(core_evs)
    if use_llm:
        extra = llm_extract(core_evs, schema)
        # 同一 (key, 证据) 已有规则候选时以规则为准，避免同义写法被误判成两个口径
        seen = {(c.key, c.ev.eid, str(c.value)) for c in cands}
        seen_pair = {(c.key, c.ev.eid) for c in cands}
        added = 0
        for c in extra:
            sig = (c.key, c.ev.eid, str(c.value))
            if sig in seen or (c.key, c.ev.eid) in seen_pair:
                continue
            cands.append(c)
            seen.add(sig)
            seen_pair.add((c.key, c.ev.eid))
            added += 1
        if added:
            print(f"[LLM] 补充 {added} 条候选（规则未覆盖的写法/场景要素）")

    # 律师在草稿里手动确认的事实：权重最高，直接覆盖材料里的旧口径
    manual_items = load_manual_items(materials_dir)
    if manual_items:
        ev_by_ref = {e.ref: e for e in evs if e.kind == "用户确认"}
        n_manual = 0
        for m in manual_items:
            ev = ev_by_ref.get(m.get("id"))
            if ev is None:
                continue
            for f in m.get("facts", []):
                key, val = f.get("key"), f.get("value")
                if not key or val in (None, ""):
                    continue
                cands.append(Candidate(key, _norm(key, str(val)), ev,
                                       (m.get("text", "") or str(val))[:110], True, 9))
                n_manual += 1
        if n_manual:
            print(f"[人工] 律师手动确认 {n_manual} 项事实")

    facts = build_facts(evs, cands, schema)
    facts = enrich_and_group(facts, use_llm=use_llm)
    risks = detect_risks(evs, facts)
    # 只有识别到"服务/采购类合同"的核心要素时，才套用园区服务合同的条款模板
    is_known_case = all(k in facts for k in ("price", "term", "prepay"))
    clauses = draft_clauses(facts, risks, evs) if is_known_case else []
    # 律师手动改过的条款覆盖模板文本
    overrides = load_overrides(materials_dir)
    for c in clauses:
        o = overrides.get(c["id"])
        if o:
            c["text"] = o["text"]
            c["edited_at"] = o.get("at", "")
            c["note"] = f"本条由律师于 {o.get('at', '')} 手动修订，模板不再覆盖"

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(out_dir, f"run_{stamp}")
    os.makedirs(run_dir, exist_ok=True)

    # 读取上一版
    prev = None
    latest_ptr = os.path.join(out_dir, "latest.json")
    if os.path.exists(latest_ptr):
        prev_dir = json.load(open(latest_ptr, encoding="utf-8"))["dir"]
        tp = os.path.join(prev_dir, "trace.json")
        if os.path.exists(tp):
            prev = json.load(open(tp, encoding="utf-8"))
            prev["dir"] = prev_dir

    trace = dict(generated_at=dt.datetime.now().isoformat(timespec="seconds"),
                 materials_dir=os.path.abspath(materials_dir),
                 scenario=scenario,
                 schema=[dict(key=s["key"], label=s["label"], unit=s.get("unit", ""),
                              why=s.get("why", "")) for s in schema],
                 input_files=file_hashes(materials_dir),
                 evidence=[e.__dict__ for e in evs],
                 facts=facts,
                 risks=risks,
                 clauses=clauses,
                 version=f"v{len(clauses)}.{stamp[-6:]}")
    diff = diff_runs(prev, trace)
    trace["diff"] = diff

    render_docx(os.path.join(run_dir, "合同草稿.docx"), clauses, facts, risks, evs)
    render_markdown(os.path.join(run_dir, "合同草稿.md"), clauses, facts, risks, evs, trace)
    json.dump(trace, open(os.path.join(run_dir, "trace.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    json.dump(diff, open(os.path.join(run_dir, "changelog.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    json.dump(dict(dir=os.path.abspath(run_dir), at=trace["generated_at"]),
              open(latest_ptr, "w", encoding="utf-8"), ensure_ascii=False)

    return run_dir, trace, diff


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--materials", default="资料")
    ap.add_argument("--out", default="runs")
    ap.add_argument("--tag", default="")
    a = ap.parse_args()
    run_dir, trace, diff = run(a.materials, a.out, a.tag)
    print("=" * 70)
    print("场景:", trace.get("scenario") or "（内置）",
          "| 材料:", len(trace["evidence"]), "| 事实:", len(trace["facts"]),
          "| 风险:", len(trace["risks"]), "| 条款:", len(trace["clauses"]))
    print("输出:", run_dir)
    print("变更:", diff["summary"])
    print("-" * 70)
    for f in trace["facts"].values():
        print(f"{f['status']}　{f['label']}：{f['value']}{f.get('unit','')}")
    if trace["clauses"]:
        print("-" * 70)
        for c in trace["clauses"]:
            print(f"{c['id']} [{c['status']}] {c['title']}")
    print("-" * 70)
    for r in trace["risks"]:
        print(f"{r['id']} [{r['level']}] {r['title']}")
    print("=" * 70)


if __name__ == "__main__":
    main()
