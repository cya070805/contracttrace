# -*- coding: utf-8 -*-
"""
LLM 适配层（DeepSeek / 任意 OpenAI 兼容端点）

- 无 key 时整体降级为规则模式，系统仍可完整运行；
- 所有调用带磁盘缓存（.cache/llm），同一输入不重复计费，也让结果可复现。
"""
import os
import json
import hashlib
import urllib.request
import urllib.error

ROOT = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(ROOT, ".cache", "llm")
CONFIG = os.path.join(ROOT, "config.json")


def _config():
    if os.path.exists(CONFIG):
        try:
            return json.load(open(CONFIG, encoding="utf-8"))
        except Exception:
            return {}
    return {}


_CFG = _config()
KEY = os.environ.get("LLM_API_KEY") or _CFG.get("api_key", "")
BASE = os.environ.get("LLM_BASE_URL") or _CFG.get("base_url",
                                                    "https://api.deepseek.com/chat/completions")
MODEL = os.environ.get("LLM_MODEL") or _CFG.get("model", "deepseek-chat")
LAST_ERROR = ""


def available():
    return bool(KEY)


def _cache_path(tag, system, user):
    h = hashlib.sha1((tag + "\x00" + system + "\x00" + user).encode("utf-8")).hexdigest()[:20]
    os.makedirs(CACHE_DIR, exist_ok=True)
    return os.path.join(CACHE_DIR, f"{tag}_{h}.json")


def chat(system, user, json_mode=True, temperature=0.0, timeout=90, retries=2):
    """返回文本；失败返回 None 并把原因写进 LAST_ERROR。"""
    global LAST_ERROR
    if not available():
        LAST_ERROR = "no api key"
        return None
    body = {
        "model": MODEL,
        "messages": [{"role": "system", "content": system},
                     {"role": "user", "content": user}],
        "temperature": temperature,
        "max_tokens": 2000,
    }
    if json_mode:
        body["response_format"] = {"type": "json_object"}
    data = json.dumps(body, ensure_ascii=False).encode("utf-8")
    for attempt in range(retries + 1):
        req = urllib.request.Request(
            BASE, data=data,
            headers={"Content-Type": "application/json", "Authorization": "Bearer " + KEY})
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                payload = json.loads(r.read().decode("utf-8"))
            return payload["choices"][0]["message"]["content"]
        except urllib.error.HTTPError as e:
            LAST_ERROR = f"HTTP {e.code}: {e.read()[:200].decode('utf-8', 'ignore')}"
        except Exception as e:
            LAST_ERROR = str(e)[:200]
    return None


def ask_json(tag, system, user, use_cache=True):
    """带缓存的 JSON 调用。缓存命中直接返回 dict。"""
    p = _cache_path(tag, system, user)
    if use_cache and os.path.exists(p):
        try:
            return json.load(open(p, encoding="utf-8"))
        except Exception:
            pass
    raw = chat(system, user, json_mode=True)
    if raw is None:
        return None
    try:
        obj = json.loads(raw)
    except Exception:
        # 容错：截取第一个 { 到最后一个 }
        s, e = raw.find("{"), raw.rfind("}")
        if s == -1 or e == -1:
            return None
        try:
            obj = json.loads(raw[s:e + 1])
        except Exception:
            return None
    if use_cache:
        json.dump(obj, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return obj


def stats():
    n = 0
    if os.path.isdir(CACHE_DIR):
        n = len([f for f in os.listdir(CACHE_DIR) if f.endswith(".json")])
    return {"available": available(), "model": MODEL, "cached_calls": n}
