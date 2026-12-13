# -*- coding: utf-8 -*-
"""
LLM 适配层（DeepSeek / 任意 OpenAI 兼容端点）

- 无 key 时整体降级为规则模式，系统仍可完整运行；
- 所有调用带磁盘缓存（.cache/llm），同一输入不重复计费，也让结果可复现。

Key 的优先级：环境变量 LLM_API_KEY > 页面「API Key 管理」里填的(.user_key.json) > 内置(config.json)
"""
import os
import json
import hashlib
import urllib.request
import urllib.error

ROOT = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(ROOT, ".cache", "llm")
CONFIG = os.path.join(ROOT, "config.json")          # 内置 Key（作者提供，不进仓库）
USER_FILE = os.path.join(ROOT, ".user_key.json")    # 页面里填的 Key，优先于内置
DEFAULT_BASE = "https://api.deepseek.com/chat/completions"


def _load(path):
    if os.path.exists(path):
        try:
            return json.load(open(path, encoding="utf-8"))
        except Exception:
            return {}
    return {}


_CFG = _load(CONFIG)


def _resolve():
    """优先级：页面里填的（显式动作）> 环境变量 > 内置 Key。"""
    ov = _load(USER_FILE)
    key = (ov.get("api_key") or os.environ.get("LLM_API_KEY") or _CFG.get("api_key") or "").strip()
    base = (ov.get("base_url") or os.environ.get("LLM_BASE_URL") or _CFG.get("base_url")
            or DEFAULT_BASE).strip()
    model = (ov.get("model") or os.environ.get("LLM_MODEL") or _CFG.get("model")
             or "deepseek-chat").strip()
    return key, base, model


KEY, BASE, MODEL = _resolve()
LAST_ERROR = ""


def reload():
    global KEY, BASE, MODEL
    KEY, BASE, MODEL = _resolve()


def source():
    """当前 Key 从哪来：page 页面填写 / env 环境变量 / builtin 内置 / none 没有。"""
    if (_load(USER_FILE).get("api_key") or "").strip():
        return "page"
    if (os.environ.get("LLM_API_KEY") or "").strip():
        return "env"
    if (_CFG.get("api_key") or "").strip():
        return "builtin"
    return "none"


def mask(k=""):
    k = (k or KEY or "").strip()
    if not k:
        return "未配置"
    return k[:6] + "…" + k[-4:] if len(k) > 14 else "已配置"


def save_user(api_key="", base_url="", model=""):
    """把用户在页面上填的 Key 写到本机 .user_key.json，并立即生效。"""
    api_key = (api_key or "").strip()
    if not api_key:
        clear_user()
        return
    d = {"api_key": api_key}
    if (base_url or "").strip():
        d["base_url"] = base_url.strip()
    if (model or "").strip():
        d["model"] = model.strip()
    json.dump(d, open(USER_FILE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    reload()


def clear_user():
    """删掉页面里填的 Key，回到内置 Key。"""
    try:
        if os.path.exists(USER_FILE):
            os.remove(USER_FILE)
    except OSError:
        pass
    reload()


def available():
    return bool(KEY)


def _cache_path(tag, system, user):
    h = hashlib.sha1((tag + "\x00" + system + "\x00" + user).encode("utf-8")).hexdigest()[:20]
    os.makedirs(CACHE_DIR, exist_ok=True)
    return os.path.join(CACHE_DIR, f"{tag}_{h}.json")


def _post(key, base, model, system, user, json_mode, temperature, timeout, retries):
    """真正发一次请求；返回文本，失败返回 None 并把原因写进 LAST_ERROR。"""
    global LAST_ERROR
    body = {
        "model": model,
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
            base, data=data,
            headers={"Content-Type": "application/json", "Authorization": "Bearer " + key})
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                payload = json.loads(r.read().decode("utf-8"))
            return payload["choices"][0]["message"]["content"]
        except urllib.error.HTTPError as e:
            LAST_ERROR = f"HTTP {e.code}: {e.read()[:200].decode('utf-8', 'ignore')}"
        except Exception as e:
            LAST_ERROR = str(e)[:200]
    return None


def chat(system, user, json_mode=True, temperature=0.0, timeout=90, retries=2):
    """返回文本；失败返回 None 并把原因写进 LAST_ERROR。"""
    global LAST_ERROR
    if not available():
        LAST_ERROR = "no api key"
        return None
    return _post(KEY, BASE, MODEL, system, user, json_mode, temperature, timeout, retries)


def ping(api_key="", base_url="", model="", timeout=25):
    """拿「待验证」的 key 真发一次调用：不写文件、不改当前生效状态。"""
    global LAST_ERROR
    k = (api_key or "").strip() or KEY
    b = (base_url or "").strip() or BASE
    m = (model or "").strip() or MODEL
    if not k:
        LAST_ERROR = "还没有可用的 API Key"
        return None
    return _post(k, b, m, "你是一个连通性探针，只输出 JSON。",
                 '只回复这一句：{"ok":true}', True, 0.0, timeout, 0)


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
    return {"available": available(), "model": MODEL, "cached_calls": n,
            "source": source(), "key": mask()}
