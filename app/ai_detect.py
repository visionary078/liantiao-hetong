# -*- coding: utf-8 -*-
"""用 DeepSeek V4 Flash 从联条表抽出买卖变量。看不清的日期必须留空。"""
from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.request

from generator import (
    apply_product_to_records,
    calc_pieces,
    cargo_owner_fields,
    get_product_spec,
    guess_product,
    guess_year_month,
    load_config,
    make_doc_no,
    save_config,
)

DEFAULT_BASE = "https://api.siliconflow.cn/v1"
DEFAULT_MODEL = "deepseek-ai/DeepSeek-V4-Flash"

PROVIDERS = {
    "硅基流动": {
        "base_url": "https://api.siliconflow.cn/v1",
        "model": "deepseek-ai/DeepSeek-V4-Flash",
    },
    "DeepSeek官方": {
        "base_url": "https://api.deepseek.com",
        "model": "deepseek-v4-flash",
    },
}

# 扫描提示词。合同里要填的只有这些；表里没有的必须留空，程序再按范本生成。
# 编号、税额、中文大写、件数、货主卡号由程序计算，不要让模型编。
SYSTEM = """你是联条合同的阅读员。先看懂这张表在做哪几笔买卖，再把合同要填的数据全部交出来。不要只抠公式里的数字。
公司全称、货物名称（合同上的品名）、文件名每一张表都可能不同，也可能没写。按格子里的原文理解角色，不要套用任何示例公司或示例品名。
拿不准就留空。不要单凭文件名猜测材料。文件名和表里都没有写明的品名、公司、数字、日期，一律留空，留给人工在 Word 里改。不要为了把合同填满而去猜。
只输出一个 JSON，不要 markdown，不要写合同标题、条款或版式。程序会按购销合同、提货权转移通知书、过户入库单的格子把你给的数据填进去。
表里没有的字段用 "" 或 null。禁止推测，禁止补当月最后一天，禁止使用范本里的示例
（上海安围、青岛万盛嘉合、A01-27、B01-07、680、2950、2026年01月05日、2026年01月31日）。
公司名、品名必须是格子或文件名里的原文，不要改错字，不要把简称补成全称，不要翻译。

先分清这些东西，再输出：
- 哪些格子是公司（卖方、买方）。同一行从左到右通常是一条转手链，左边卖给右边。公司名可能和金额不在同一行，换行后仍然接成一条链。每一列公司都要单独成一笔，不要只交第一笔，也不要只交带星号的那几格。
- 这单货物叫什么。品名写在表头、文件名或某一格里都算。是什么就写什么，不限于「纤维复合材料」「复合纤维材料」「无机纤维材料」。
- 每一笔的数量、单位、含税单价、含税总金额。金额可以是「680吨*2950元/吨=2006000」或「680*2965=2016200」或「393*2800=1100400」。只有数量和单价、等号后面没有总额时，amount 留 null。
- 日期只有格子里写了完整年月日才填。看不清就空着。
- 顶部的业务量、留利、发票额度、网银额度、银行、对接人不是买卖，忽略。

字段：
- product：整张表的货物名称。原文没有就 ""。
- year、month：只有文件名或格子里写了年月才填整数，否则 null。
- records：从左到右每一环一笔。
  - seller：这一环卖方公司全称。第一环是最左边的根卖方；下一环卖方 = 上一环买方。
  - buyer：这一环买方公司全称。
  - product：这一环自己写了别的货物名称才填，否则 ""。
  - qty：数量。没有就 null。
  - unit_price：含税单价。没有就 null。
  - amount：含税总金额。没有写总额就 null。
  - seq：公司名末尾的序号（如「公司6」「公司15-1」里的 15）。没有序号就按从左到右 1、2、3。15-1 和 15-2 是两笔，不要用同一个 seq。
  - cancelled：这一格写了「取消」才是 true，否则 false。取消的环也要输出，下一环卖方仍是这一环买方。
  - contract_date：购销合同日期。原文没有完整日期就 ""。
  - notice_date：提货权转移通知书签发日。没有就 ""。
  - transfer_date：过户日，也是仓储费截止日。没有就 ""。

不要输出、也不要编这些（程序自己算）：合同编号、通知书编号、不含税价、税额、中文大写、件数、现货主/原货主卡号、仓储公司、地址、电话。

{"product":"","year":null,"month":null,"records":[{"seller":"","buyer":"","product":"","qty":null,"unit_price":null,"amount":null,"seq":1,"cancelled":false,"contract_date":"","notice_date":"","transfer_date":""}]}
"""


def _openai_url(base, path):
    """兼容官方（无 /v1）和硅基流动（带 /v1）两种 base_url。"""
    base = (base or DEFAULT_BASE).rstrip("/")
    path = path.lstrip("/")
    if base.endswith("/v1"):
        return base + "/" + path
    return base + "/v1/" + path


def provider_name(settings=None):
    s = settings or deepseek_settings()
    url = s.get("base_url") or ""
    if "siliconflow" in url:
        return "硅基流动"
    if "deepseek.com" in url:
        return "DeepSeek官方"
    return url or "自定义"


def deepseek_settings(config=None):
    config = config or load_config()
    ds = dict(config.get("deepseek") or {})
    key = (ds.get("api_key") or os.environ.get("DEEPSEEK_API_KEY") or "").strip()
    return {
        "api_key": key,
        "base_url": (ds.get("base_url") or DEFAULT_BASE).rstrip("/"),
        "model": ds.get("model") or DEFAULT_MODEL,
    }


def save_deepseek_settings(api_key=None, base_url=None, model=None, config=None):
    """写入本机用户配置，不碰仓库里的 config.json。"""
    cfg = config or load_config()
    ds = dict(cfg.get("deepseek") or {})
    if api_key is not None:
        ds["api_key"] = str(api_key).strip()
    if base_url:
        ds["base_url"] = str(base_url).strip().rstrip("/")
    if model:
        ds["model"] = str(model).strip()
    ds.setdefault("base_url", DEFAULT_BASE)
    ds.setdefault("model", DEFAULT_MODEL)
    cfg["deepseek"] = ds
    save_config(cfg)
    return cfg


def save_deepseek_key(api_key, config=None, base_url=None, model=None):
    return save_deepseek_settings(api_key=api_key, base_url=base_url, model=model, config=config)


def masked_key(api_key=None):
    k = (api_key if api_key is not None else deepseek_settings()["api_key"]) or ""
    k = str(k).strip()
    if not k:
        return ""
    if len(k) <= 10:
        return k[:3] + "****"
    return k[:7] + "****" + k[-4:]


def test_deepseek(api_key=None, config=None, base_url=None, model=None):
    settings = deepseek_settings(config)
    if api_key:
        settings["api_key"] = str(api_key).strip()
    if base_url:
        settings["base_url"] = str(base_url).strip().rstrip("/")
    if model:
        settings["model"] = str(model).strip()
    if not settings["api_key"]:
        raise RuntimeError("请先粘贴 API Key")
    # A models-list request does not prove the configured model can generate.
    _data, used_model = _chat(settings, "这是连接测试，没有业务数据。只输出一个合法 JSON 对象，records 为空数组。")
    return "连接测试通过 · " + provider_name(settings) + " · " + used_model



def rows_to_tsv(rows, max_rows=200, max_cols=40):
    lines = []
    for i, row in enumerate(rows[:max_rows], 1):
        cells = []
        for j, v in enumerate((row or [])[:max_cols], 1):
            if v is None or str(v).strip() == "":
                continue
            text = str(v).replace("\t", " ").replace("\n", " ").strip()
            if len(text) > 120:
                text = text[:120]
            cells.append(f"{_col(j)}{i}={text}")
        if cells:
            lines.append(" ".join(cells))
    return "\n".join(lines)


def _col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _model_fallbacks(settings):
    return [settings.get("model") or DEFAULT_MODEL]


def _speed_params(settings):
    """关掉思考模式，避免 V4 Flash 先想几分钟再填 JSON。"""
    extra = {"max_tokens": 8192, "temperature": 0}
    if "siliconflow" in (settings.get("base_url") or ""):
        extra["enable_thinking"] = False
    else:
        extra["thinking"] = {"type": "disabled"}
    return extra


def _parse_model_json(content):
    if not content:
        raise ValueError("模型没有返回内容")
    text = str(content).strip()
    if text.startswith("```"):
        text = text.strip("`")
        if text.lower().startswith("json"):
            text = text[4:]
        text = text.strip()
    return json.loads(text)


def _chat(settings, user_text):
    url = _openai_url(settings["base_url"], "chat/completions")
    models = _model_fallbacks(settings)
    last_err = None
    for model in models:
        body = {
            "model": model,
            "messages": [
                {"role": "system", "content": SYSTEM},
                {"role": "user", "content": user_text},
            ],
            "response_format": {"type": "json_object"},
        }
        body.update(_speed_params(settings))
        attempts = [body]
        stripped = dict(body)
        stripped.pop("enable_thinking", None)
        stripped.pop("thinking", None)
        if stripped != body:
            attempts.append(stripped)
        plain = dict(stripped)
        plain.pop("response_format", None)
        if plain != attempts[-1]:
            attempts.append(plain)
        for payload_obj in attempts:
            payload = json.dumps(payload_obj, ensure_ascii=False).encode("utf-8")
            req = urllib.request.Request(
                url,
                data=payload,
                headers={
                    "Authorization": "Bearer " + settings["api_key"],
                    "Content-Type": "application/json",
                },
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=45) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                msg = (data.get("choices") or [{}])[0].get("message") or {}
                content = msg.get("content") or ""
                return _parse_model_json(content), model
            except urllib.error.HTTPError as e:
                last_err = e
                detail = e.read().decode("utf-8", errors="ignore")[:400]
                if e.code in (400, 422) and payload_obj is not attempts[-1]:
                    continue
                if e.code in (400, 404) and model != models[-1]:
                    break
                raise RuntimeError(f"识别接口 HTTP {e.code}: {detail}") from e
            except Exception as e:
                last_err = e
                break
    raise RuntimeError(f"识别调用失败：{last_err}")


def _source_text(rows, filename="", extra_text=""):
    parts = [str(filename or ""), str(extra_text or "")]
    for row in rows or []:
        for v in row or []:
            if v is None:
                continue
            parts.append(str(v))
    raw = "\n".join(parts)
    compact = (
        raw.replace(",", "")
        .replace("，", "")
        .replace(" ", "")
        .replace("\t", "")
        .replace("\n", "")
    )
    return raw, compact


def _stated_year_month(text):
    """只认原文里写明的年月，没有就空。"""
    return guess_year_month(text)


def _date_if_written(value, compact):
    s = str(value or "").strip()
    if not s:
        return ""
    m = re.match(r"(\d{4})\s*[-/年]\s*(\d{1,2})\s*[-/月]\s*(\d{1,2})", s)
    if not m:
        return ""
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if not (1 <= mo <= 12 and 1 <= d <= 31):
        return ""
    written = (
        f"{y}年{mo}月{d}日",
        f"{y}年{mo:02d}月{d:02d}日",
        f"{y}年{mo:02d}月{d}日",
        f"{y}-{mo:02d}-{d:02d}",
        f"{y}/{mo}/{d}",
        f"{y}/{mo:02d}/{d:02d}",
        f"{mo}月{d}日",
        f"{mo:02d}月{d:02d}日",
    )
    if not any(p in compact for p in written):
        return ""
    return f"{y:04d}-{mo:02d}-{d:02d}"


def _num_written(n, compact):
    if n is None:
        return False
    try:
        n = float(n)
    except (TypeError, ValueError):
        return False
    if abs(n - round(n)) < 1e-6:
        return str(int(round(n))) in compact
    text = f"{n:.2f}".rstrip("0").rstrip(".")
    return text in compact or f"{n:.2f}" in compact


def _name_written(name, compact):
    s = re.sub(r"\s+", "", str(name or ""))
    return bool(s) and s in compact


def detect_records(rows, filename="", extra_text="", config=None):
    config = config or load_config()
    settings = deepseek_settings(config)
    if not settings["api_key"]:
        raise RuntimeError("未配置 DeepSeek API Key。请双击「启动.bat」，在启动页粘贴 Key 后保存。")

    tsv = rows_to_tsv(rows)
    if not tsv.strip():
        raise RuntimeError("当前表是空的。")
    user = (
        f"文件名：{filename}\n补充：{extra_text or ''}\n\n"
        f"表格非空格子（坐标=内容）：\n{tsv}"
    )
    data, model = _chat(settings, user)
    raw = data.get("records") or []
    _raw_src, compact = _source_text(rows, filename, extra_text)
    # 年月只认原文。品名优先用表里写明的货物名称；对上三种已知品类时才用它们的编号前缀。
    year, month = _stated_year_month(f"{filename} {extra_text or ''} {compact}")
    _sheet_raw, sheet_compact = _source_text(rows, filename="", extra_text=extra_text)
    known = guess_product(f"{extra_text or ''} {sheet_compact}", config) or ""
    stated = re.sub(r"\s+", "", str(data.get("product") or ""))
    # 品名必须写在表格里。文件名里的材料不算数，文件名经常对不上。
    if stated and not _name_written(stated, sheet_compact):
        stated = ""
    if stated:
        product = guess_product(stated, config) or stated
    else:
        product = known
    spec = get_product_spec(product, config)
    prices = config.get("piece_unit_prices") or {}
    unit = config.get("default_unit", "吨")
    allow_cancel = "取消" in compact
    records = []
    for i, item in enumerate(raw, 1):
        if not isinstance(item, dict):
            continue
        qty = item.get("qty")
        price = item.get("unit_price")
        amount = item.get("amount")
        try:
            qty = float(qty) if qty not in (None, "") else None
        except (TypeError, ValueError):
            qty = None
        try:
            price = float(price) if price not in (None, "") else None
        except (TypeError, ValueError):
            price = None
        try:
            amount = float(amount) if amount not in (None, "") else None
        except (TypeError, ValueError):
            amount = None
        if qty is not None and not _num_written(qty, compact):
            qty = None
        if price is not None and not _num_written(price, compact):
            price = None
        if amount is not None and not _num_written(amount, compact):
            amount = None
        if amount is None and qty and price:
            amount = round(qty * price, 2)
        seq = item.get("seq") or i
        try:
            seq = int(seq)
        except (TypeError, ValueError):
            seq = i
        seller = str(item.get("seller") or "").strip()
        buyer = str(item.get("buyer") or "").strip()
        if not _name_written(seller, compact):
            seller = ""
        if not _name_written(buyer, compact):
            buyer = ""
        row_product = re.sub(r"\s+", "", str(item.get("product") or ""))
        if row_product and not _name_written(row_product, sheet_compact):
            row_product = ""
        if row_product:
            row_known = guess_product(row_product, config) or ""
            prod = row_known or row_product
        else:
            prod = product
        row_spec = get_product_spec(prod, config)
        rec = {
            "seller": seller,
            "buyer": buyer,
            "product": prod,
            "qty": qty,
            "unit_price": price,
            "amount": amount,
            "unit": unit if qty is not None else "",
            "contract_no": make_doc_no(row_spec["contract_prefix"], year, month, seq, row_spec["seq_width"]) if prod else "",
            "contract_date": _date_if_written(item.get("contract_date"), compact),
            "notice_no": make_doc_no(row_spec["notice_prefix"], year, month, seq, row_spec["seq_width"]) if prod else "",
            "notice_date": _date_if_written(item.get("notice_date"), compact),
            "transfer_date": _date_if_written(item.get("transfer_date"), compact),
            "pieces": calc_pieces(amount, prod, prices) if amount else "",
            "cancelled": bool(item.get("cancelled")) and allow_cancel,
            "storage_card": "",
            "original_storage_card": "",
            "seq": seq,
            "source_row": item.get("source_row") or 0,
        }
        rec["storage_card"], rec["original_storage_card"] = cargo_owner_fields(rec)
        if rec["seller"] or rec["buyer"]:
            records.append(rec)

    if product:
        apply_product_to_records(records, product, year, month, config)

    empty_dates = sum(
        1
        for r in records
        if not r.get("contract_date") or not r.get("notice_date") or not r.get("transfer_date")
    )
    meta = {
        "year": year,
        "month": month,
        "transfer_date": "",
        "notice_date": "",
        "product": product,
        "products": list((config.get("product_presets") or {}).keys()),
        "piece_unit_prices": prices,
        "contract_prefix": spec["contract_prefix"],
        "notice_prefix": spec["notice_prefix"],
        "seq_width": spec["seq_width"],
        "filename": filename,
        "count": len(records),
        "model": model,
        "empty_dates": empty_dates,
        "warehouse": config.get("warehouse") or {},
    }
    return records, meta
