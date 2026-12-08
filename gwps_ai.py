# -*- coding: utf-8 -*-
"""联网增强（AI）客户端 —— 标准 OpenAI 兼容协议，任意厂商通用。

可用的服务举例（都只要 base_url + api_key + model 三项）：
  DeepSeek      https://api.deepseek.com/v1            deepseek-chat
  通义千问       https://dashscope.aliyuncs.com/compatible-mode/v1   qwen-plus / qwen-turbo
  智谱 GLM      https://open.bigmodel.cn/api/paas/v4     glm-4-flash（免费）
  Moonshot      https://api.moonshot.cn/v1              moonshot-v1-8k
  硅基流动       https://api.siliconflow.cn/v1           Qwen/Qwen2.5-7B-Instruct（免费）
  本地 Ollama    http://127.0.0.1:11434/v1               qwen2.5:7b（完全离线、零成本）

职责边界（硬约束）：
  · 只做「结构识别 / 要素抽取 / 校对建议」三件事；
  · **绝不参与版式几何**（字体、字号、行距、缩进、页边距一律由规则引擎决定）；
  · **绝不改写原文措辞**（校对只给建议，不落笔修改）；
  · 任何失败（未配置 / 断网 / 超时 / 返回不是 JSON）→ 返回 None，调用方自动降级为单机规则排版。

只用标准库 urllib（不引入 requests），保持 Python 3.8 + Win7 可打包。
"""
import json
import re
import urllib.error
import urllib.request

ROLES = ("title", "subtitle", "h1", "h2", "h3", "h4", "recipient", "body",
         "attachment", "issuer", "date", "other")

_SYS_STRUCT = (
    "你是党政机关公文排版助手，只做段落结构判定，**不得改写、不得增删任何文字**。\n"
    "对每个带编号的段落判定 role：\n"
    "  title=公文大标题（一般首行，如“关于……的通知”）\n"
    "  subtitle=副标题（紧跟大标题的居中短行）\n"
    "  h1=一级标题（以“一、”开头）  h2=二级标题（以“（一）”开头）\n"
    "  h3=三级标题（以“1.”开头）    h4=四级标题（以“（1）”开头）\n"
    "  recipient=主送机关（顶格、以全角冒号结尾的机关名）\n"
    "  attachment=附件说明（以“附件：”开头）\n"
    "  issuer=发文机关署名（落款）   date=成文日期（如 2026年12月8日）\n"
    "  body=正文段落  other=其它（版头标志、发文字号、页码等）\n"
    "只输出 JSON 数组，不要任何解释文字，元素形如 {\"i\":0,\"role\":\"title\"}。"
)

_SYS_FIELDS = (
    "从公文中抽取要素，只输出 JSON 对象，不要解释。键：\n"
    "  org_name=发文机关标志（版头红色大字处的机关全称），doc_number=发文字号（形如“××发〔年份〕序号”），\n"
    "  to=主送机关，issuer=落款发文机关署名，date=成文日期，cc=抄送机关，\n"
    "  print_org=印发机关，print_date=印发日期。\n"
    "缺失一律填空字符串；**不得编造、不得改写原文**。"
)

_SYS_PROOF = (
    "你是公文校对员。只找错别字、明显语病、标点误用，给出建议，**绝不直接改文件**。\n"
    "涉政表述、机构全称、法规名称、文号、数字一律不得改动，如可疑只标注不改。\n"
    "只输出 JSON 数组，元素形如 {\"para\":0,\"kind\":\"typo\",\"quote\":\"原文片段\","
    "\"suggest\":\"建议改成\",\"note\":\"原因\"}；没有发现问题就输出 []。"
)

_CHUNK = 60          # 每次最多送 60 段，避免长文超上下文
_MAX_CHARS = 12000   # 单次请求字符上限


class AIError(Exception):
    pass


# ---------------------------------------------------------------- 脱敏
_RE_IDCARD = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)|(?<!\d)\d{15}(?!\d)")
_RE_BANK = re.compile(r"(?<!\d)\d{16,19}(?!\d)")
_RE_PHONE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
_RE_TEL = re.compile(r"(?<!\d)0\d{2,3}-\d{7,8}(?!\d)")
_RE_MAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
_RE_MONEY = re.compile(r"\d[\d,]*(?:\.\d+)?\s*(?:万元|亿元|元)")


def _id_checksum(s):
    w = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    try:
        total = sum(int(s[i]) * w[i] for i in range(17))
    except ValueError:
        return False
    return "10X98765432"[total % 11] == s[17].upper()


def desensitize(text):
    """上传前脱敏：身份证 / 银行卡 / 手机号 / 座机 / 邮箱 / 金额 → 占位符。

    机关名称、文号、日期**保留**（结构识别必须靠它们）。
    返回 (脱敏后文本, 命中数量)。
    """
    if not text:
        return text, 0
    n = [0]

    def sub(_m, tag):
        n[0] += 1
        return "〔%s〕" % tag

    def _id_sub(m):
        s = m.group(0)
        # 18 位须过校验位才认身份证，否则留给银行卡规则（防卡号被截断残留尾数）
        if len(s) == 18 and not _id_checksum(s):
            return s
        return sub(m, "身份证")

    t = _RE_IDCARD.sub(_id_sub, text)
    t = _RE_BANK.sub(lambda m: sub(m, "卡号"), t)
    t = _RE_PHONE.sub(lambda m: sub(m, "手机号"), t)
    t = _RE_TEL.sub(lambda m: sub(m, "座机"), t)
    t = _RE_MAIL.sub(lambda m: sub(m, "邮箱"), t)
    t = _RE_MONEY.sub(lambda m: sub(m, "金额"), t)
    return t, n[0]


# ---------------------------------------------------------------- 传输
def _base(cfg):
    base = (cfg.get("ai_base_url") or "").strip().rstrip("/")
    if not base:
        raise AIError("未配置接口地址")
    if not base.endswith("/v1") and "/v" not in base.split("//")[-1]:
        base += "/v1"
    return base


def _key(cfg):
    return (cfg.get("ai_api_key") or "").strip()


def _timeout(cfg, default=30.0):
    try:
        return float(cfg.get("ai_timeout") or default)
    except (TypeError, ValueError):
        return default


def chat(cfg, messages, timeout=None):
    base = _base(cfg)
    key = _key(cfg)
    if not key and "127.0.0.1" not in base and "localhost" not in base:
        raise AIError("未配置 API Key")
    payload = {
        "model": (cfg.get("ai_model") or "").strip() or "deepseek-chat",
        "messages": messages,
        "temperature": 0.0,
        "stream": False,
    }
    req = urllib.request.Request(
        base + "/chat/completions",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={"Content-Type": "application/json",
                 "Authorization": "Bearer " + (key or "sk-local")},
        method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout or _timeout(cfg)) as r:
            data = json.loads(r.read().decode("utf-8", "ignore"))
    except urllib.error.HTTPError as e:
        body = ""
        try:
            body = e.read().decode("utf-8", "ignore")[:300]
        except Exception:
            pass
        raise AIError("HTTP %s：%s" % (e.code, body))
    except Exception as e:
        raise AIError("网络或接口异常：%s" % e)
    try:
        return data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise AIError("模型返回结构异常")


def available(cfg, timeout=8.0):
    """探测接口是否可用（GET /models）。"""
    try:
        base = _base(cfg)
    except AIError:
        return False, "未配置接口地址"
    key = _key(cfg)
    req = urllib.request.Request(base + "/models",
                                 headers={"Authorization": "Bearer " + (key or "sk-local")})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return (r.status == 200), ("接口可用" if r.status == 200 else "HTTP %s" % r.status)
    except urllib.error.HTTPError as e:
        # 401/403 说明地址通、只是 Key 不对；其它按不可用处理
        if e.code in (401, 403):
            return False, "接口可达，但 API Key 无效（HTTP %s）" % e.code
        return False, "HTTP %s" % e.code
    except Exception as e:
        return False, "连不上：%s" % e


def _extract_json(text):
    if not text:
        return None
    m = re.search(r"```(?:json)?\s*(.+?)```", text, re.S)
    if m:
        text = m.group(1)
    for oc, cc in (("[", "]"), ("{", "}")):
        s = text.find(oc)
        e = text.rfind(cc)
        if s != -1 and e != -1 and e > s:
            try:
                return json.loads(text[s:e + 1])
            except Exception:
                continue
    return None


def _mask(cfg, text):
    if cfg.get("ai_desensitize", True):
        return desensitize(text)
    return text, 0


# ---------------------------------------------------------------- 三个能力
def classify_structure(cfg, paragraphs, log=None):
    """输入段落文字列表 → [{'i':全局段序,'role':..}] 或 None（降级）。"""
    def note(m):
        if log:
            try:
                log(m)
            except Exception:
                pass

    paras = [(p or "").strip() for p in paragraphs]
    idxs = [i for i, t in enumerate(paras) if t]
    if not idxs:
        return None
    out = []
    for start in range(0, len(idxs), _CHUNK):
        part = idxs[start:start + _CHUNK]
        numbered = []
        for i in part:
            t = paras[i]
            if len(t) > 400:
                t = t[:400] + "…"
            numbered.append("%d|%s" % (i, t))
        body = "\n".join(numbered)
        if len(body) > _MAX_CHARS:
            body = body[:_MAX_CHARS]
        masked, _n = _mask(cfg, body)
        try:
            txt = chat(cfg, [{"role": "system", "content": _SYS_STRUCT},
                             {"role": "user", "content": masked}])
        except AIError as e:
            note("  > 联网增强不可用（%s），本次自动降级为单机规则排版。" % e)
            return None
        data = _extract_json(txt)
        if not isinstance(data, list):
            note("  > AI 返回的结构结果不是 JSON 数组，已忽略并降级为规则识别。")
            return None
        for it in data:
            if not isinstance(it, dict):
                continue
            try:
                i = int(it.get("i", -1))
            except (TypeError, ValueError):
                continue
            role = str(it.get("role", "other")).strip().lower()
            if i < 0 or i >= len(paras) or role not in ROLES:
                continue
            out.append({"i": i, "role": role})
    return out or None


def extract_fields(cfg, full_text, log=None):
    """抽取版头/落款要素 → dict 或 None（降级）。"""
    def note(m):
        if log:
            try:
                log(m)
            except Exception:
                pass

    if not (full_text or "").strip():
        return None
    masked, _n = _mask(cfg, full_text[:6000])
    try:
        txt = chat(cfg, [{"role": "system", "content": _SYS_FIELDS},
                         {"role": "user", "content": masked}])
    except AIError as e:
        note("  > 要素抽取失败（%s），版头/落款仍按界面填写为准。" % e)
        return None
    data = _extract_json(txt)
    if not isinstance(data, dict):
        return None
    keys = ("org_name", "doc_number", "to", "issuer", "date", "cc", "print_org", "print_date")
    return dict((k, str(data.get(k) or "").strip()) for k in keys)


def proofread(cfg, full_text, log=None):
    """校对建议 → [{'para','kind','quote','suggest','note'}] 或 None。"""
    def note(m):
        if log:
            try:
                log(m)
            except Exception:
                pass

    if not (full_text or "").strip():
        return None
    masked, n = _mask(cfg, full_text[:6000])
    try:
        txt = chat(cfg, [{"role": "system", "content": _SYS_PROOF},
                         {"role": "user", "content": masked}])
    except AIError as e:
        note("  > 校对建议获取失败（%s）。" % e)
        return None
    data = _extract_json(txt)
    if not isinstance(data, list):
        return None
    out = []
    for it in data:
        if isinstance(it, dict) and it.get("quote"):
            out.append({"para": it.get("para", ""), "kind": str(it.get("kind", "")),
                        "quote": str(it.get("quote", "")), "suggest": str(it.get("suggest", "")),
                        "note": str(it.get("note", ""))})
    if n:
        note("  > 校对建议中的敏感信息已脱敏（%d 处），请对照原文自行核对。" % n)
    return out
