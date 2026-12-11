# -*- coding: utf-8 -*-
"""Excel 联条解析 + Word 文书生成。"""
from __future__ import annotations

import calendar
import copy
import json
import math
import os
import re
import shutil
import subprocess
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

from app_paths import bundle_dir, config_path as _config_path, templates_dir

ROOT = bundle_dir()
CONFIG_PATH = None  # 运行时用 config_path()，兼容打包后可写目录


def config_file():
    return _config_path()

DEFAULT_CONFIG = {
    "piece_unit_prices": {
        "纤维复合材料": 300000,
        "复合纤维材料": 300000,
        "无机纤维材料": 300000,
    },
    "vat_rate": 0.13,
    "default_product": "纤维复合材料",
    "default_unit": "吨",
    "contract_prefix": "QWFH",
    "notice_prefix": "HM",
    "seq_width": 2,
    "product_presets": {
        "纤维复合材料": {
            "contract_prefix": "QWFH",
            "notice_prefix": "HM",
            "seq_width": 2,
            "aliases": ["纤维复合材料", "纤维复合"],
        },
        "复合纤维材料": {
            "contract_prefix": "FHQWCL",
            "notice_prefix": "FHQWCL",
            "seq_width": 3,
            "aliases": ["复合纤维材料", "复合纤维", "复合材料"],
        },
        "无机纤维材料": {
            "contract_prefix": "WJXH",
            "notice_prefix": "WJXH",
            "seq_width": 2,
            "aliases": ["无机纤维材料", "无机纤维"],
        },
    },
    "warehouse": {
        "name": "上海菡曼国际货运代理有限公司",
        "address": "上海市青浦区香花桥街道新丹路389号",
        "contact": "周霞",
        "phone": "18721127846",
        "email": "mingding1900@163.com",
    },
    "deepseek": {
        "api_key": "",
        "base_url": "https://api.siliconflow.cn/v1",
        "model": "deepseek-ai/DeepSeek-V4-Flash",
    },
}


def load_config():
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    path = config_file()
    if path.exists():
        with open(path, "r", encoding="utf-8") as f:
            user = json.load(f)
        for k, v in user.items():
            if k == "product_presets" and isinstance(v, dict):
                dest = cfg.setdefault("product_presets", {})
                for name, spec in v.items():
                    if isinstance(spec, dict) and isinstance(dest.get(name), dict):
                        old_aliases = list(dest[name].get("aliases") or [])
                        dest[name].update(spec)
                        extra = spec.get("aliases")
                        if extra is not None:
                            dest[name]["aliases"] = list(dict.fromkeys(old_aliases + list(extra)))
                        else:
                            dest[name]["aliases"] = old_aliases
                    else:
                        dest[name] = spec
            elif isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    return cfg


def save_config(cfg):
    import tempfile
    path = config_file()
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, suffix=".tmp", delete=False) as stream:
        temp_path = Path(stream.name)
        json.dump(cfg, stream, ensure_ascii=False, indent=2)
    try:
        os.replace(temp_path, path)
    finally:
        temp_path.unlink(missing_ok=True)



# ---------------------------------------------------------------------------
# 金额中文大写
# ---------------------------------------------------------------------------
def num_to_chinese_capital(amount):
    amount = round(float(amount), 2)
    is_negative = amount < 0
    amount = abs(amount)
    yuan = int(amount)
    jiao_fen = round((amount - yuan) * 100)
    jiao, fen = jiao_fen // 10, jiao_fen % 10
    digits = "零壹贰叁肆伍陆柒捌玖"
    units = ["", "拾", "佰", "仟"]
    big_units = ["", "万", "亿"]

    def convert_group(num_str):
        result, zero_flag = "", False
        n = len(num_str)
        for idx, ch in enumerate(num_str):
            d = int(ch)
            pos = n - idx - 1
            if d == 0:
                zero_flag = True
            else:
                if zero_flag:
                    result += "零"
                    zero_flag = False
                result += digits[d] + units[pos]
        return result

    yuan_str = str(yuan)
    groups = []
    while yuan_str:
        groups.insert(0, yuan_str[-4:])
        yuan_str = yuan_str[:-4]

    result = ""
    for i, g in enumerate(groups):
        big_unit = big_units[len(groups) - i - 1]
        conv = convert_group(g)
        if conv:
            result += conv + big_unit
        elif big_unit and any(int(x) != 0 for x in g):
            result += big_unit
    result = result.replace("零零", "零")
    if result == "":
        result = "零"
    result += "元"
    if jiao == 0 and fen == 0:
        result += "整"
    else:
        if jiao > 0:
            result += digits[jiao] + "角"
        elif fen > 0:
            result += "零"
        if fen > 0:
            result += digits[fen] + "分"
        elif jiao > 0:
            result += "整"
    return ("负" if is_negative else "") + result


# ---------------------------------------------------------------------------
# Excel 解析
# ---------------------------------------------------------------------------
def is_company(v):
    if not isinstance(v, str):
        return False
    s = v.strip()
    if not s or s in ("公司名称", "卖方", "买方"):
        return False
    return "公司" in s or "厂" in s


def strip_seq(name):
    name = str(name).strip()
    m = re.match(r"^(.*(?:公司|厂))\s*[-]?\s*(\d+)(?:-\d+)?\s*$", name)
    if m:
        return m.group(1).strip(), int(m.group(2))
    return name, None


def clean_company_name(name):
    name = str(name).strip()
    name = re.sub(r"\s+\d+(?:\.\d+)?\s*吨?\s*$", "", name)
    name, seq = strip_seq(name)
    name = re.sub(r"[ \t]+", " ", name).strip()
    return name, seq


def parse_formula(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    s = (
        s.replace(",", "")
        .replace("，", "")
        .replace("＊", "*")
        .replace("×", "*")
        .replace("＝", "=")
        .replace(" ", "")
    )
    cancelled = "取消" in s
    m = re.search(
        r"([\d.]+)\s*吨?\s*\*\s*([\d.]+)\s*(?:元)?\s*/?\s*吨?\s*=\s*([\d.]+)",
        s,
    )
    if m:
        return float(m.group(1)), float(m.group(2)), float(m.group(3)), cancelled
    m2 = re.search(r"([\d.]+)\s*吨?\s*\*\s*([\d.]+)", s)
    if m2:
        qty, price = float(m2.group(1)), float(m2.group(2))
        return qty, price, round(qty * price, 2), cancelled
    if cancelled:
        return None, None, None, True
    return None


def _cell(row, idx):
    if idx < 0 or idx >= len(row):
        return None
    return row[idx]


def _row_has_company(row):
    return any(is_company(v) for v in row)


def _row_has_formula(row):
    for v in row:
        parsed = parse_formula(v)
        if parsed and parsed[0] is not None:
            return True
    return False


def guess_year_month(filename):
    if filename:
        m = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月", filename)
        if m:
            return int(m.group(1)), int(m.group(2))
        m = re.search(r"(20\d{2})[-_/年]?(\d{1,2})", filename)
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12:
                return y, mo
    return None, None


def month_end_iso(year, month):
    last = calendar.monthrange(year, month)[1]
    return f"{year:04d}-{month:02d}-{last:02d}"


def calc_pieces(amount, product, piece_unit_prices):
    if amount in (None, "", 0):
        return ""
    prices = piece_unit_prices or {}
    unit = prices.get(product)
    if unit is None:
        unit = prices.get("纤维复合材料", 300000)
    try:
        unit = float(unit)
    except (TypeError, ValueError):
        return ""
    if unit <= 0:
        return ""
    n = math.ceil(float(amount) / unit)
    return f"{n}件"


def guess_product(text, config=None):
    """从文件名/表格文字猜品类。合同格式不变，品名是变量。"""
    config = config or load_config()
    text = str(text or "")
    presets = config.get("product_presets") or DEFAULT_CONFIG["product_presets"]
    # 先匹配更长的别名，避免「复合材料」抢在「纤维复合材料」前面
    ranked = sorted(
        presets.items(),
        key=lambda kv: -max(len(a) for a in (kv[1].get("aliases") or [kv[0]])),
    )
    for name, spec in ranked:
        for alias in spec.get("aliases") or [name]:
            if alias and alias in text:
                return name
    return ""


def get_product_spec(product, config=None):
    """只有配置里的品类才有合同编号前缀。表上出现别的货物名称时，品名照填，编号留空。"""
    config = config or load_config()
    presets = config.get("product_presets") or {}
    found = presets.get(product)
    if not isinstance(found, dict):
        return {"contract_prefix": "", "notice_prefix": "", "seq_width": 2}
    spec = dict(found)
    spec.setdefault("contract_prefix", "")
    spec.setdefault("notice_prefix", "")
    spec.setdefault("seq_width", int(config.get("seq_width", 2) or 2))
    return spec


def make_doc_no(prefix, year, month, seq, seq_width=2):
    if not prefix or year in (None, "") or month in (None, ""):
        return ""
    width = max(2, int(seq_width or 2))
    return f"{prefix}{year % 100:02d}{month:02d}{int(seq):0{width}d}"


def apply_product_to_records(records, product, year, month, config=None):
    """切换品类时：品名、编号前缀、件数跟着变，条款格式不变。"""
    config = config or load_config()
    spec = get_product_spec(product, config)
    prices = config.get("piece_unit_prices") or {}
    cpre = spec["contract_prefix"]
    npre = spec["notice_prefix"]
    width = spec["seq_width"]
    known = year not in (None, "") and month not in (None, "")
    if known:
        year = int(year)
        month = int(month)
    for rec in records:
        if product:
            rec["product"] = product
        if known and product:
            seq = rec.get("seq") or 1
            rec["contract_no"] = make_doc_no(cpre, year, month, seq, width)
            rec["notice_no"] = make_doc_no(npre, year, month, seq, width)
        if product:
            rec["pieces"] = calc_pieces(rec.get("amount"), product, prices) if rec.get("amount") else rec.get("pieces") or ""
    return records


def _bare_qty(v):
    """格子里只有一个数时，当成数量，不当成吨*单价。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    if re.fullmatch(r"\d+(?:\.\d+)?", s):
        return float(s)
    return None


def _trade_parsed(v):
    """有单价的成交，或明确写了取消。光一个数字不算。"""
    parsed = parse_formula(v)
    if not parsed:
        return None
    qty, price, amount, cancelled = parsed
    if cancelled or (qty is not None and price is not None):
        return parsed
    return None


def _take_seq(preferred, next_seq, used_seqs):
    """公司名上的序号优先。15-1 和 15-2 会撞号，撞了就往后顺延。"""
    seq = None
    if preferred is not None:
        try:
            preferred = int(preferred)
        except (TypeError, ValueError):
            preferred = None
    if preferred is not None and preferred > 0 and preferred not in used_seqs:
        seq = preferred
    else:
        while next_seq in used_seqs:
            next_seq += 1
        seq = next_seq
    used_seqs.add(seq)
    next_seq = max(next_seq, seq + 1)
    return seq, next_seq


def _sibling_qty_match(qty, siblings):
    if qty is None or not siblings:
        return False
    for other in siblings:
        if other and abs(float(qty) - float(other)) / float(other) <= 0.02:
            return True
    return False


def _append_hop(records, seller, buyer, buyer_seq, parsed, source_row, product, unit,
                year, month, contract_prefix, notice_prefix, seq_width, prices,
                next_seq, used_seqs):
    qty = price = amount = None
    cancelled = False
    if parsed:
        qty, price, amount, cancelled = parsed
        if amount is None and qty and price:
            amount = round(float(qty) * float(price), 2)
    seq, next_seq = _take_seq(buyer_seq, next_seq, used_seqs)
    rec = {
        "seller": seller,
        "buyer": buyer,
        "product": product,
        "qty": qty,
        "unit_price": price,
        "amount": amount,
        "unit": unit,
        "contract_no": make_doc_no(contract_prefix, year, month, seq, seq_width),
        "contract_date": "",
        "notice_no": make_doc_no(notice_prefix, year, month, seq, seq_width),
        "notice_date": "",
        "transfer_date": "",
        "pieces": calc_pieces(amount, product, prices) if amount else "",
        "cancelled": bool(cancelled),
        "storage_card": buyer,
        "original_storage_card": seller,
        "seq": seq,
        "source_row": source_row,
    }
    records.append(rec)
    return buyer, next_seq


def _place_chain_hops(header, amount_row, width, prev, row_index, records, product, unit,
                      year, month, contract_prefix, notice_prefix, seq_width, prices,
                      next_seq, used_seqs):
    """公司名在上一行、金额在下一行同列。空列上的公式，只有数量和左右成交一致时才安给右边缺金额的公司。"""
    slots = []
    for col in range(1, width):
        hv = _cell(header, col)
        if not is_company(hv):
            continue
        buyer, buyer_seq = clean_company_name(hv)
        parsed = _trade_parsed(_cell(amount_row, col))
        if parsed is None:
            bare = _bare_qty(_cell(amount_row, col))
            if bare is not None:
                parsed = (bare, None, None, False)
        slots.append({"col": col, "buyer": buyer, "seq": buyer_seq, "parsed": parsed})

    siblings = [
        s["parsed"][0] for s in slots
        if s["parsed"] and s["parsed"][0] is not None and s["parsed"][1] is not None
    ]
    orphans = []
    for col in range(1, width):
        if is_company(_cell(header, col)):
            continue
        parsed = _trade_parsed(_cell(amount_row, col))
        if parsed and parsed[0] is not None and parsed[1] is not None and not parsed[3]:
            orphans.append({"col": col, "parsed": parsed, "used": False})

    for slot in slots:
        has_trade = slot["parsed"] and slot["parsed"][1] is not None
        if has_trade:
            continue
        chosen = None
        for orphan in orphans:
            if orphan["used"] or orphan["col"] >= slot["col"]:
                continue
            if _sibling_qty_match(orphan["parsed"][0], siblings):
                chosen = orphan
        if chosen:
            chosen["used"] = True
            slot["parsed"] = chosen["parsed"]

    for slot in slots:
        prev, next_seq = _append_hop(
            records, prev, slot["buyer"], slot["seq"], slot["parsed"], row_index + 1,
            product, unit, year, month, contract_prefix, notice_prefix, seq_width, prices,
            next_seq, used_seqs,
        )
    return {"prev": prev, "next_seq": next_seq}


def _place_wrapped_hops(header, amount_row, below, width, prev, row_index, records, product, unit,
                        year, month, contract_prefix, notice_prefix, seq_width, prices,
                        next_seq, used_seqs):
    for col in range(1, width):
        if is_company(_cell(header, col)):
            continue
        hv = _cell(amount_row, col)
        if not is_company(hv):
            continue
        parsed = _trade_parsed(_cell(below, col))
        if not parsed:
            continue
        buyer, buyer_seq = clean_company_name(hv)
        prev, next_seq = _append_hop(
            records, prev, buyer, buyer_seq, parsed, row_index + 1,
            product, unit, year, month, contract_prefix, notice_prefix, seq_width, prices,
            next_seq, used_seqs,
        )
    return {"prev": prev, "next_seq": next_seq}


def looks_like_resale_chain(rows):
    """横排转手链：公司名一行，下一行 吨*单价=金额。顶部客户额度表不算。"""
    hits = 0
    for row in rows or []:
        for v in row or []:
            s = str(v) if v is not None else ""
            if "吨*" in s or "元/吨" in s or re.search(r"\d+\s*\*\s*\d+", s):
                hits += 1
                if hits >= 2:
                    return True
    return False


def parse_rows(rows, config=None, filename="", extra_text=""):
    """核心解析：两行一组的转手链。filename/extra_text 用来猜年月和品类。"""
    config = config or load_config()
    filename = filename or ""
    blob = f"{filename} {extra_text or ''}"
    year, month = guess_year_month(blob)
    # 品名只认表格里写明的字。文件名里的材料经常对不上，对不上就空着。
    sheet_bits = [extra_text or ""]
    for row in rows or []:
        for v in row or []:
            if isinstance(v, str) and v.strip():
                sheet_bits.append(v.strip())
    product = guess_product(" ".join(sheet_bits), config)
    if product:
        spec = get_product_spec(product, config)
    else:
        spec = {"contract_prefix": "", "notice_prefix": "", "seq_width": 2}
    unit = config.get("default_unit", "吨")
    contract_prefix = spec["contract_prefix"]
    notice_prefix = spec["notice_prefix"]
    seq_width = spec["seq_width"]
    prices = config.get("piece_unit_prices") or {}
    transfer_date = month_end_iso(year, month) if year and month else ""

    records = []
    last_root = None
    next_seq = 1
    used_seqs = set()
    i = 0
    n = len(rows)
    while i < n - 1:
        header = rows[i]
        amount_row = rows[i + 1]
        if _row_has_company(header) and _row_has_formula(amount_row):
            root = None
            h0 = _cell(header, 0)
            a0 = _cell(amount_row, 0)
            if is_company(h0):
                root, _root_seq = clean_company_name(h0)
            elif is_company(a0):
                root, _root_seq = clean_company_name(a0)
            elif last_root:
                root = last_root
            if not root:
                i += 1
                continue

            prev = root
            width = max(len(header), len(amount_row))
            placed = _place_chain_hops(
                header, amount_row, width, prev, i, records,
                product, unit, year, month, contract_prefix, notice_prefix,
                seq_width, prices, next_seq, used_seqs,
            )
            prev = placed["prev"]
            next_seq = placed["next_seq"]
            # 链条写不下时，公司名会落到金额行，真正的吨*单价在再下一行同列
            if i + 2 < n:
                below = rows[i + 2]
                extra_w = max(len(amount_row), len(below), width)
                more = _place_wrapped_hops(
                    header, amount_row, below, extra_w, prev, i + 1, records,
                    product, unit, year, month, contract_prefix, notice_prefix,
                    seq_width, prices, next_seq, used_seqs,
                )
                next_seq = more["next_seq"]
            last_root = root
            i += 2
            continue
        i += 1

    meta = {
        "year": year,
        "month": month,
        "transfer_date": "",
        "notice_date": "",
        "month_end": transfer_date,
        "product": product,
        "products": list((config.get("product_presets") or DEFAULT_CONFIG["product_presets"]).keys()),
        "piece_unit_prices": prices,
        "contract_prefix": contract_prefix,
        "notice_prefix": notice_prefix,
        "seq_width": seq_width,
        "filename": filename,
        "count": len(records),
        "warehouse": config.get("warehouse") or {},
    }
    return records, meta


def fill_month_end_dates(records, year, month):
    """可选：把空的签发/过户填成当月最后一天。默认不调用。"""
    end = month_end_iso(year, month)
    for rec in records:
        if not rec.get("notice_date"):
            rec["notice_date"] = end
        if not rec.get("transfer_date"):
            rec["transfer_date"] = end
    return end


def parse_excel_chain(path, config=None, filename=None):
    """按两行一组扫描整张 sheet，解析出卖方/买方链条。"""
    config = config or load_config()
    filename = filename or os.path.basename(path)
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = []
    extra = []
    max_col = ws.max_column or 1
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=max_col, values_only=True):
        vals = list(row)
        rows.append(vals)
        for v in vals:
            if isinstance(v, str) and ("纤维" in v or "材料" in v):
                extra.append(v)
    extra_text = " ".join(extra[:20])
    return parse_rows(rows, config=config, filename=filename, extra_text=extra_text)


# ---------------------------------------------------------------------------
# Word 生成
# ---------------------------------------------------------------------------
FONT_NAME = "仿宋"
FONT_TITLE = 18
FONT_BODY = 11
FONT_TABLE = 10.5
FONT_SMALL = 10.5

WAREHOUSE_TEXT = {
    "name": "上海菡曼国际货运代理有限公司",
    "address": "上海市青浦区香花桥街道新丹路389号",
    "contact": "周霞",
    "phone": "18721127846",
    "email": "mingding1900@163.com",
}

CLAUSE_PREAMBLE = (
    "根据《中华人民共和国民法典》，经甲、乙双方友好协商，在相互信任的基础上达成以下由甲方向乙方提供产品的合同"
)
CLAUSE_VAT_NOTE = "1）以上产品增值税税率按13%计，如国家政策有相应变化，税率自动调整"
CLAUSE_DELIVERY = [
    "1）交货时间：        由乙方提前3天通知甲方，具体时间以双方协商为准",
    "2）交货方式：        在甲方指定的仓库进行货权转让",
    "3）提货地址：        在甲方指定的仓库",
]
CLAUSE_PAYMENT = [
    "1）乙方在甲方交货后的60天内支付100%的货款",
    "2）甲方提供收款账号给乙方",
]
CLAUSE_QUALITY = [
    "1）双方约定的质量标准：原厂质量检测标准",
    "2）甲方提供的产品必须是原厂全新产品",
    "3）质量保证期：自交货之日起计算 24个月",
]
CLAUSE_BREACH = [
    "1）除人力不可抗力事故外，甲乙双方一方解除合同，概由违约方承担经济责任，并向另一方赔偿由此造成的经济损失",
    "2）甲乙双方一方发生违约情况，则违约方按照《中华人民共和国民法典》的有关规定承担违约责任",
    "3）甲乙双方均应严格信守本合同，不得随意变更或解除合同（双方协商一致并签署书面文件的除外）。",
    "4）如遇不可抗力因素（自然灾害、如台风、地震、洪水、冰雹；政府行为，如征收、征用；社会异常事件，如疫情、罢工、骚乱、战争等）导致无法履行合同的，本合同自然终止，双方互不承担责任。",
]
CLAUSE_DISPUTE = "本合同执行过程中发生的一切争议，双方应友好协商解决，如协商不能解决，则可向有管辖权的人民法院提出诉讼"
CLAUSE_EFFECT = [
    "1）本合同正本一式二份，甲乙双方各执一份，扫描件、复印件具有同等法律效力，自双方盖章之日起生效",
    "2）本合同执行过程中，所有补充协议经甲乙双方盖章即成为本合同的有效组成部分，同时，凡经甲乙双方盖章认可的与执行本合同有关的一切往来信笺、函电、传真和其他书面文件，均与本合同具有同等的法律效力，其生效日期为双方盖章之日起",
    "3）合同未尽事宜，双方协商解决或按《中华人民共和国民法典》执行",
]
NOTICE_BODY = (
    "卖方将下述货物提货权转移给买方，凭买方指令提货。卖方保证有此货物的完整货权，"
    "并不受第三方追索。自本货物提货权转移通知书签发之日起，卖家放弃对上述货物的提"
    "货权。提货权转让至买方后，如果买方与仓储保管单位没有签订仓储保管合同，则买方"
    "与保管单位之间的法律关系适用卖方与保管单位之间就该批货物签署的仓储保管合同中"
    "的权利义务条款。"
)
NOTICE_SCAN = (
    "扫描件、传真件与正本具有同等法律效力，保管单位可先凭扫描件、传真件放货。"
    "买卖双方保证正本两日内邮寄至保管单位。"
)
TRANSFER_NOTES = [
    "1、  本确认单经仓库盖章后有效。",
    "2、  本确认单需电脑打印，一经手写或涂改无效。",
    "3、  本《过户入库单》作为转入客户的物权凭证。",
    "4、  此报表数据仅提供给存货方作为核对库存用，不得作为任何质押融资权利凭证。",
]


def _set_run_font(run, name=FONT_NAME, size=FONT_BODY, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:cs"), name)


def _add_text(p, text, size=FONT_BODY, bold=False, font=FONT_NAME):
    run = p.add_run(text)
    _set_run_font(run, font, size, bold)
    return run


def _set_paragraph_spacing(p, before=0, after=0, line=16):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line)


def add_para(doc, text, size=FONT_BODY, bold=False, align="left", before=1, after=0, space_title=False):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_paragraph_spacing(p, before=before, after=after)
    if space_title:
        _add_text(p, " ".join(list(text.replace(" ", ""))), size=size, bold=bold)
    else:
        _add_text(p, text, size=size, bold=bold)
    return p


def _set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        if edge in kwargs:
            element = OxmlElement(f"w:{edge}")
            for k, v in kwargs[edge].items():
                element.set(qn(f"w:{k}"), str(v))
            tcBorders.append(element)
    tcPr.append(tcBorders)


def _shade_cell(cell, color="D9E2F3"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def _set_cell_text(cell, text, size=FONT_TABLE, bold=False, align="center"):
    cell.text = ""
    p = cell.paragraphs[0]
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_paragraph_spacing(p, before=1, after=1)
    _add_text(p, "" if text is None else str(text), size=size, bold=bold)


def _set_table_full_width(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    jc = tblPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        tblPr.append(jc)
    jc.set(qn("w:val"), "center")


def fmt_money(n):
    if n in (None, ""):
        return ""
    return f"¥{float(n):,.2f}"


def fmt_price(n):
    if n in (None, ""):
        return ""
    n = float(n)
    if abs(n - round(n)) < 1e-9:
        return f"￥{int(round(n)):,}"
    return f"￥{n:,.2f}"


def fmt_qty(n):
    if n in (None, ""):
        return ""
    n = float(n)
    if abs(n - round(n)) < 1e-9:
        return str(int(round(n)))
    return f"{n:g}"


_AB_CARD = re.compile(r"^[A-Za-zＡ-Ｚａ-ｚ]\d{1,3}[-–—－]?\d{0,3}$")
_AB_IN_TEXT = re.compile(r"[A-Za-zＡ-Ｚａ-ｚ]\d{1,3}[-–—－]\d{1,3}")


def is_ab_code(s):
    """范本里的 A01-27 / B01-07 仓储代号，不能写进正式合同。"""
    text = str(s or "").strip()
    if not text:
        return True
    return bool(_AB_CARD.match(text))


def cargo_owner_fields(rec):
    """现货主用买方全称，原货主用卖方全称；不用 AB 卡号。"""
    seller = str(rec.get("seller") or "").strip()
    buyer = str(rec.get("buyer") or "").strip()
    return buyer, seller


def fmt_cn_date(s):
    if not s:
        return ""
    s = str(s).strip()
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        return f"{m.group(1)}年{int(m.group(2)):02d}月{int(m.group(3)):02d}日"
    m = re.match(r"(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        return f"{m.group(1)}年{int(m.group(2)):02d}月{int(m.group(3)):02d}日"
    return s


def tax_split(amount, vat_rate=0.13):
    amount = float(amount or 0)
    excl = round(amount / (1 + vat_rate), 2)
    tax = round(amount - excl, 2)
    return excl, tax


def _to_float(v, default=0.0):
    if v in (None, ""):
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def _setup_document():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.6)
    style = doc.styles["Normal"]
    style.font.name = FONT_NAME
    style.font.size = Pt(FONT_BODY)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
    return doc


def _add_price_table(doc, rec, vat_rate):
    qty = _to_float(rec.get("qty"))
    price = _to_float(rec.get("unit_price"))
    amount = _to_float(rec.get("amount"))
    if not amount and qty and price:
        amount = round(qty * price, 2)
    excl, tax = tax_split(amount, vat_rate)
    product = rec.get("product") or ""
    unit = rec.get("unit") or "吨"
    qty_s = fmt_qty(qty)
    qty_unit = f"{qty_s}{unit}" if qty_s else ""

    table = doc.add_table(rows=4, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["品名", "数量", "含税单价", "不含税总价", "税额", "含税总价"]
    for i, h in enumerate(headers):
        _set_cell_text(table.rows[0].cells[i], h, bold=True)
        _shade_cell(table.rows[0].cells[i], "F2F2F2")
    row1 = [
        product,
        qty_unit,
        fmt_price(price),
        fmt_money(excl),
        fmt_money(tax),
        fmt_money(amount),
    ]
    for i, v in enumerate(row1):
        _set_cell_text(table.rows[1].cells[i], v)
    _set_cell_text(table.rows[2].cells[0], "小计", bold=True)
    _set_cell_text(table.rows[2].cells[1], qty_unit)
    _set_cell_text(table.rows[2].cells[2], "")
    _set_cell_text(table.rows[2].cells[3], "")
    _set_cell_text(table.rows[2].cells[4], "")
    _set_cell_text(table.rows[2].cells[5], fmt_money(amount))
    cap = num_to_chinese_capital(amount) if amount else ""
    _set_cell_text(table.rows[3].cells[0], "合计人民币金额（含税）", bold=True, align="left")
    table.rows[3].cells[1].merge(table.rows[3].cells[5])
    _set_cell_text(table.rows[3].cells[1], cap, align="left")
    widths = [Cm(3.2), Cm(2.4), Cm(2.6), Cm(3.2), Cm(2.8), Cm(3.2)]
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = widths[i]
    _set_table_full_width(table)
    return table


def _add_party_table(doc, seller, buyer):
    table = doc.add_table(rows=2, cols=2)
    table.style = "Table Grid"
    _set_cell_text(table.rows[0].cells[0], "卖方", bold=True)
    _set_cell_text(
        table.rows[0].cells[1],
        f"{seller}\n联系人：                                     电话：",
        align="left",
        size=FONT_BODY,
    )
    _set_cell_text(table.rows[1].cells[0], "买方", bold=True)
    _set_cell_text(
        table.rows[1].cells[1],
        f"{buyer}\n联系人：                                     电话：",
        align="left",
        size=FONT_BODY,
    )
    table.columns[0].width = Cm(2.4)
    table.columns[1].width = Cm(14.4)
    return table


def _add_goods_table(doc, rec):
    product = rec.get("product") or ""
    qty_s = fmt_qty(rec.get("qty"))
    unit = rec.get("unit") or "吨"
    spec = rec.get("spec") or ""
    remark = rec.get("goods_remark") or ""
    table = doc.add_table(rows=4, cols=5)
    table.style = "Table Grid"
    table.rows[0].cells[0].merge(table.rows[0].cells[4])
    _set_cell_text(table.rows[0].cells[0], "货物描述", bold=True)
    headers = ["品名【货物】", "品牌、型号、规格", "数量", "单位", "备注"]
    for i, h in enumerate(headers):
        _set_cell_text(table.rows[1].cells[i], h, bold=True)
        _shade_cell(table.rows[1].cells[i], "F2F2F2")
    vals = [product, spec, qty_s, unit, remark]
    for i, v in enumerate(vals):
        _set_cell_text(table.rows[2].cells[i], v)
    table.rows[3].cells[0].merge(table.rows[3].cells[1])
    _set_cell_text(table.rows[3].cells[0], "合计", bold=True)
    _set_cell_text(table.rows[3].cells[2], qty_s)
    _set_cell_text(table.rows[3].cells[3], unit)
    _set_cell_text(table.rows[3].cells[4], "")
    return table


def _add_transfer_table(doc, rec):
    product = rec.get("product") or ""
    qty_s = fmt_qty(rec.get("qty"))
    unit = rec.get("unit") or "吨"
    remark = rec.get("pieces") or ""
    card, _orig = cargo_owner_fields(rec)
    table = doc.add_table(rows=3, cols=6)
    table.style = "Table Grid"
    headers = ["序号", "现储存卡号【货主】", "品名", "数量", "单位", "备注"]
    for i, h in enumerate(headers):
        _set_cell_text(table.rows[0].cells[i], h, bold=True)
        _shade_cell(table.rows[0].cells[i], "F2F2F2")
    vals = ["1", card, product, qty_s, unit, remark]
    for i, v in enumerate(vals):
        _set_cell_text(table.rows[1].cells[i], v)
    table.rows[2].cells[0].merge(table.rows[2].cells[2])
    _set_cell_text(table.rows[2].cells[0], "合计", bold=True)
    _set_cell_text(table.rows[2].cells[3], qty_s)
    _set_cell_text(table.rows[2].cells[4], unit)
    _set_cell_text(table.rows[2].cells[5], "")
    return table


def _add_sign_block(doc, seller, buyer, contract_date):
    table = doc.add_table(rows=5, cols=2)
    table.autofit = True
    left = [table.cell(r, 0) for r in range(5)]
    right = [table.cell(r, 1) for r in range(5)]
    pairs = [
        ("甲方：", "乙方："),
        ("盖章：", "盖章："),
        ("日期：", "日期："),
        (seller, buyer),
        (fmt_cn_date(contract_date), fmt_cn_date(contract_date)),
    ]
    for i, (a, b) in enumerate(pairs):
        size = FONT_BODY
        bold = i == 3
        _set_cell_text(left[i], a, size=size, bold=bold, align="left")
        _set_cell_text(right[i], b, size=size, bold=bold, align="left")
        for cell in (left[i], right[i]):
            _set_cell_border(
                cell,
                top={"val": "nil"},
                left={"val": "nil"},
                bottom={"val": "nil"},
                right={"val": "nil"},
            )
    return table


def write_contract_section(doc, rec, config):
    vat_rate = float(config.get("vat_rate", 0.13))
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
    add_para(doc, "购销合同", size=FONT_TITLE, bold=True, align="center", before=0, after=6, space_title=True)
    add_para(doc, f"卖方（甲方）：  {seller}", before=2, after=1)
    add_para(doc, f"买方（乙方）：  {buyer}", before=1, after=1)
    add_para(doc, f"合同编号：  {rec.get('contract_no') or ''}", before=1, after=4)
    add_para(doc, CLAUSE_PREAMBLE, before=2, after=4)
    add_para(doc, "一、  名称、数量及价格：", bold=False, before=3, after=2)
    _add_price_table(doc, rec, vat_rate)
    add_para(doc, "备注：", before=4, after=1)
    add_para(doc, CLAUSE_VAT_NOTE, before=0, after=3)
    add_para(doc, "二、交货时间及地点：", before=4, after=1)
    for line in CLAUSE_DELIVERY:
        add_para(doc, line, before=0, after=0)
    add_para(doc, "三、  付款方式：", before=4, after=1)
    for line in CLAUSE_PAYMENT:
        add_para(doc, line, before=0, after=0)
    add_para(doc, "四、质量保证：", before=4, after=1)
    for line in CLAUSE_QUALITY:
        add_para(doc, line, before=0, after=0)
    add_para(doc, "五、违约责任：", before=4, after=1)
    for line in CLAUSE_BREACH:
        add_para(doc, line, before=0, after=0)
    add_para(doc, "六、  解决合同争议的方式：", before=4, after=1)
    add_para(doc, CLAUSE_DISPUTE, before=0, after=2)
    add_para(doc, "七、合同生效：", before=4, after=1)
    for line in CLAUSE_EFFECT:
        add_para(doc, line, before=0, after=0)
    add_para(doc, "", before=6, after=0)
    _add_sign_block(doc, seller, buyer, rec.get("contract_date"))


def write_notice_section(doc, rec, config):
    wh = config.get("warehouse") or WAREHOUSE_TEXT
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
    add_para(doc, "货物提货权转移通知书", size=FONT_TITLE, bold=True, align="center", before=4, after=10, space_title=True)
    add_para(doc, f"编号：  {rec.get('notice_no') or ''}", before=2, after=2)
    add_para(doc, f"保管单位：{wh.get('name', WAREHOUSE_TEXT['name'])}", before=2, after=1)
    add_para(doc, f"地址：    {wh.get('address', WAREHOUSE_TEXT['address'])}", before=1, after=1)
    add_para(
        doc,
        f"联系人：   {wh.get('contact', WAREHOUSE_TEXT['contact'])}                          "
        f"电话： {wh.get('phone', WAREHOUSE_TEXT['phone'])}",
        before=1,
        after=1,
    )
    add_para(
        doc,
        f"邮箱：   {wh.get('email', WAREHOUSE_TEXT['email'])}          传真：",
        before=1,
        after=6,
    )
    _add_party_table(doc, seller, buyer)
    add_para(doc, NOTICE_BODY, before=8, after=6)
    _add_goods_table(doc, rec)
    fee_date = fmt_cn_date(rec.get("transfer_date"))
    add_para(doc, f"卖方负责支付的仓储费截止日,    {fee_date}   以后的费用由买方负担。", before=8, after=4)
    add_para(doc, "其他需要说明的事宜：", before=4, after=1)
    add_para(doc, "货转费用由卖方承担。", before=1, after=4)
    add_para(doc, NOTICE_SCAN, before=2, after=10)
    add_para(doc, "卖方盖章：", before=10, after=2)
    add_para(doc, f"签发日期：  {fmt_cn_date(rec.get('notice_date'))}", before=2, after=2)


def write_transfer_section(doc, rec, config):
    wh = config.get("warehouse") or WAREHOUSE_TEXT
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
    add_para(doc, wh.get("name", WAREHOUSE_TEXT["name"]), size=16, bold=True, align="center", before=4, after=2)
    add_para(doc, "过户入库单", size=FONT_TITLE, bold=True, align="center", before=2, after=10)
    add_para(doc, f"转入方：{buyer}", before=4, after=0)
    add_para(doc, "（现货权人）", before=0, after=4)
    add_para(doc, f"转出方 ：{seller}", before=2, after=0)
    add_para(doc, "（原货权人）", before=0, after=6)
    add_para(doc, f"过户凭证：  {rec.get('notice_no') or ''}", before=2, after=2)
    _card, orig = cargo_owner_fields(rec)
    add_para(doc, f"原存储卡号：  {orig}", before=2, after=2)
    add_para(doc, f"过户日期：  {fmt_cn_date(rec.get('transfer_date'))}", before=2, after=8)
    _add_transfer_table(doc, rec)
    add_para(doc, f"仓库盖章：{wh.get('name', WAREHOUSE_TEXT['name'])}", bold=True, before=10, after=6)
    add_para(doc, "注意事项：", before=4, after=2)
    for line in TRANSFER_NOTES:
        add_para(doc, line, size=FONT_SMALL, before=1, after=1)


def write_record_document(doc, rec, config, add_trailing_break=False):
    write_contract_section(doc, rec, config)
    doc.add_page_break()
    write_notice_section(doc, rec, config)
    doc.add_page_break()
    write_transfer_section(doc, rec, config)
    if add_trailing_break:
        doc.add_page_break()


def active_records(records):
    out = []
    for rec in records:
        if rec.get("cancelled") in (True, "true", "True", 1, "1", "on"):
            continue
        out.append(rec)
    return out


def safe_filename(s, maxlen=40):
    s = re.sub(r'[\\/:*?"<>|]', "_", str(s or ""))
    s = s.strip() or "未命名"
    return s[:maxlen]


# 1 月范本里的样本数据：复制模板后只替换这些，条款不动
_TPL_SELLER = "上海安围建筑科技有限公司"
_TPL_BUYER = "青岛万盛嘉合再生资源科技有限公司"
_TPL_CONTRACT_NO = "QWFH260101"
_TPL_NOTICE_NO = "HM260101"
_TPL_PRODUCT = "纤维复合材料"
_TPL_PRICE = "￥2,950"
_TPL_EXCL = "¥1,775,221.24"
_TPL_TAX = "¥230,778.76"
_TPL_AMT = "¥2,006,000.00"
_TPL_CN = "贰佰万陆仟元整"
_TPL_D_CONTRACT = "2026年01月05日"
_TPL_D_NOTICE = "2026年01月9日"
_TPL_D_TRANSFER = "2026年01月31日"
_TPL_PIECES = "7件"
_TPL_CARD = "B01-07"
_TPL_ORIG = "A01-27"
_TPL_QTY = "680"


def contract_template_path():
    p = templates_dir() / "contract_template.docx"
    return p if p.exists() else None


def _paragraph_text_nodes(p):
    """段落里的 w:t。不碰换行、字体、段落和表格属性。"""
    nodes = []
    for run in p.runs:
        for child in run._r:
            if child.tag == qn("w:t"):
                nodes.append(child)
    return nodes


def _set_node_text(node, text):
    node.text = text or ""
    space = "{http://www.w3.org/XML/1998/namespace}space"
    if text[:1] == " " or text[-1:] == " ":
        node.set(space, "preserve")
    elif space in node.attrib and text == (text or "").strip():
        node.attrib.pop(space, None)


def _splice(chars, start, length, replacement, locked):
    """替换一段原文。locked 的新字不再参与后面的样本匹配。"""
    if length <= 0:
        return
    owner = chars[start][1]
    chars[start:start + length] = [[ch, owner, locked] for ch in replacement]


def _replace_span(chars, old, new, lock_new):
    if not old:
        return
    scan = 0
    while True:
        text = "".join(c[0] for c in chars)
        at = text.find(old, scan)
        if at < 0:
            return
        if any(chars[i][2] for i in range(at, at + len(old))):
            scan = at + 1
            continue
        _splice(chars, at, len(old), new, lock_new)
        scan = at + len(new)


def _replace_in_paragraph(p, mapping, ab_names=None):
    nodes = _paragraph_text_nodes(p)
    if not nodes:
        return
    chars = []
    for i, node in enumerate(nodes):
        for ch in node.text or "":
            chars.append([ch, i, False])
    if not chars:
        return
    original = "".join(c[0] for c in chars)
    # 先换成占位符再写入新值。新金额里的 680 不会再被数量替换；
    # 只改命中的那几个字，前后的字体和换行留在原来的 run 上。
    for i, (old, _val) in enumerate(mapping):
        if not old or old not in original:
            continue
        _replace_span(chars, old, "\ufdd0%03d\ufdd1" % i, False)
    if ab_names:
        guard = 0
        while guard < 30:
            guard += 1
            text = "".join(c[0] for c in chars)
            matched = None
            for m in _AB_IN_TEXT.finditer(text):
                if any(chars[i][2] for i in range(m.start(), m.end())):
                    continue
                matched = m
                break
            if matched is None:
                break
            letter = matched.group(0)[0].upper()
            token = "\ufdd0A\ufdd1" if letter in ("A", "Ａ") else "\ufdd0B\ufdd1"
            _splice(chars, matched.start(), matched.end() - matched.start(), token, False)
    slots = []
    for i, (_old, val) in enumerate(mapping):
        slots.append(("\ufdd0%03d\ufdd1" % i, "" if val is None else str(val)))
    if ab_names:
        card, orig = ab_names
        if orig:
            slots.append(("\ufdd0A\ufdd1", orig))
        if card:
            slots.append(("\ufdd0B\ufdd1", card))
    for token, val in slots:
        _replace_span(chars, token, val, True)
    buckets = {i: [] for i in range(len(nodes))}
    for ch, owner, _locked in chars:
        buckets[owner].append(ch)
    for i, node in enumerate(nodes):
        new = "".join(buckets[i])
        if new != (node.text or ""):
            _set_node_text(node, new)


def _replace_in_document(doc, mapping, ab_names=None):
    mapping = [(old, "" if val is None else str(val)) for old, val in mapping if old]
    mapping.sort(key=lambda kv: -len(kv[0]))

    def walk_tables(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _replace_in_paragraph(p, mapping, ab_names)
                    walk_tables(cell.tables)

    for p in doc.paragraphs:
        _replace_in_paragraph(p, mapping, ab_names)
    walk_tables(doc.tables)
    # 不要读 section.header / footer。范本没有页眉页脚，一读 python-docx 就会造出来，栏宽和页边距会变。


def _template_mapping(rec, config):
    vat = float(config.get("vat_rate", 0.13))
    qty = rec.get("qty")
    price = rec.get("unit_price")
    amount = rec.get("amount")
    if not amount and qty not in (None, "") and price not in (None, ""):
        amount = round(float(qty) * float(price), 2)
    excl = tax = None
    if amount not in (None, ""):
        excl, tax = tax_split(amount, vat)
    product = rec.get("product") or ""
    card, orig = cargo_owner_fields(rec)
    return [
        (_TPL_BUYER, rec.get("buyer") or ""),
        (_TPL_SELLER, rec.get("seller") or ""),
        (_TPL_CONTRACT_NO, rec.get("contract_no") or ""),
        (_TPL_NOTICE_NO, rec.get("notice_no") or ""),
        (_TPL_PRODUCT, product),
        (_TPL_PRICE, fmt_price(price) if price not in (None, "") else ""),
        (_TPL_EXCL, fmt_money(excl) if excl is not None else ""),
        (_TPL_TAX, fmt_money(tax) if tax is not None else ""),
        (_TPL_AMT, fmt_money(amount) if amount not in (None, "") else ""),
        (_TPL_CN, num_to_chinese_capital(amount) if amount not in (None, "") else ""),
        (_TPL_D_CONTRACT, fmt_cn_date(rec.get("contract_date"))),
        (_TPL_D_NOTICE, fmt_cn_date(rec.get("notice_date"))),
        (_TPL_D_TRANSFER, fmt_cn_date(rec.get("transfer_date"))),
        (_TPL_PIECES, rec.get("pieces") or ""),
        (_TPL_CARD, card),
        ("B01—07", card),
        ("B01－07", card),
        (_TPL_ORIG, orig),
        ("A01—27", orig),
        ("A01－27", orig),
        (_TPL_QTY, fmt_qty(qty) if qty not in (None, "") else ""),
    ]


def _plain_el(el):
    return "".join((t.text or "") for t in el.iter(qn("w:t")))


def _has_col_break(el):
    return any(br.get(qn("w:type")) == "column" for br in el.iter(qn("w:br")))


def _sect_col_widths(el):
    cols = el.find(".//" + qn("w:cols"))
    if cols is None:
        return []
    return [c.get(qn("w:w")) for c in cols.findall(qn("w:col"))]


def _section_content_width(el):
    cols = el.find(".//" + qn("w:cols"))
    if cols is None:
        return 0
    col_els = list(cols.findall(qn("w:col")))
    total = 0
    for i, col in enumerate(col_els):
        total += int(col.get(qn("w:w")) or 0)
        if i < len(col_els) - 1:
            total += int(col.get(qn("w:space")) or cols.get(qn("w:space")) or 0)
    return total


def _flatten_section_cols(el):
    """分栏改成单栏，表格才能按整行排，而不是各栏各自往下走。"""
    cols = el.find(".//" + qn("w:cols"))
    if cols is None:
        return
    for child in list(cols):
        cols.remove(child)
    for attr in (qn("w:num"), qn("w:equalWidth")):
        if attr in cols.attrib:
            del cols.attrib[attr]
    cols.set(qn("w:space"), "720")


def _rpr(font, size):
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attr), font)
    rpr.append(fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(size))
    rpr.append(sz)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), str(size))
    rpr.append(szcs)
    return rpr


def _para(pieces, before="40", after="20", line="240", ind=None):
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:after"), str(after))
    spacing.set(qn("w:line"), str(line))
    spacing.set(qn("w:lineRule"), "auto")
    ppr.append(spacing)
    if ind:
        ind_el = OxmlElement("w:ind")
        ind_el.set(qn("w:left"), str(ind))
        ppr.append(ind_el)
    p.append(ppr)
    for text, rpr in pieces:
        if not text:
            continue
        run = OxmlElement("w:r")
        if rpr is not None:
            run.append(copy.deepcopy(rpr))
        node = OxmlElement("w:t")
        if text[:1].isspace() or text[-1:].isspace():
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        node.text = text
        run.append(node)
        p.append(run)
    return p


def _nil_border(edge):
    el = OxmlElement("w:" + edge)
    el.set(qn("w:val"), "nil")
    el.set(qn("w:sz"), "0")
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "auto")
    return el


def _tc_el(paragraph, width):
    tc = OxmlElement("w:tc")
    tcpr = OxmlElement("w:tcPr")
    tcw = OxmlElement("w:tcW")
    tcw.set(qn("w:w"), str(width))
    tcw.set(qn("w:type"), "dxa")
    tcpr.append(tcw)
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), "top")
    tcpr.append(valign)
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        borders.append(_nil_border(edge))
    tcpr.append(borders)
    tc.append(tcpr)
    tc.append(paragraph)
    return tc


def _row(cells, height=None):
    tr = OxmlElement("w:tr")
    if height:
        trpr = OxmlElement("w:trPr")
        h = OxmlElement("w:trHeight")
        h.set(qn("w:val"), str(height))
        h.set(qn("w:hRule"), "atLeast")
        trpr.append(h)
        tr.append(trpr)
    for cell in cells:
        tr.append(cell)
    return tr


def _borderless_table(rows, widths):
    tbl = OxmlElement("w:tbl")
    tblpr = OxmlElement("w:tblPr")
    tblw = OxmlElement("w:tblW")
    tblw.set(qn("w:w"), str(sum(widths)))
    tblw.set(qn("w:type"), "dxa")
    tblpr.append(tblw)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "left")
    tblpr.append(jc)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_nil_border(edge))
    tblpr.append(borders)
    mar = OxmlElement("w:tblCellMar")
    for edge, val in (("top", "20"), ("left", "60"), ("bottom", "20"), ("right", "60")):
        node = OxmlElement("w:" + edge)
        node.set(qn("w:w"), val)
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tblpr.append(mar)
    tbl.append(tblpr)
    grid = OxmlElement("w:tblGrid")
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    tbl.append(grid)
    for row in rows:
        tbl.append(row)
    return tbl


def _find_region(body, start_fn, end_fn):
    kids = list(body)
    start = None
    for i, el in enumerate(kids):
        if el.tag == qn("w:p") and start_fn(el):
            start = i
            break
    if start is None:
        return None
    for j in range(start + 1, len(kids)):
        el = kids[j]
        if el.tag == qn("w:p") and end_fn(el):
            return kids[start], el
    return None


def _swap_region(body, start_el, end_el, table):
    node = start_el
    while node is not None and node is not end_el:
        nxt = node.getnext()
        body.remove(node)
        node = nxt
    end_el.addprevious(table)
    _flatten_section_cols(end_el)


def _set_spacing(p, before=None, line="240"):
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p.insert(0, ppr)
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    if before is None:
        if qn("w:before") in spacing.attrib:
            del spacing.attrib[qn("w:before")]
    else:
        spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:line"), str(line))
    spacing.set(qn("w:lineRule"), "auto")


def _align_contract_number(doc):
    """合同编号和编号本身各占一栏，空行行距不一致时会错半行。两边改成一样。"""
    body = doc.element.body
    kids = list(body)
    end = None
    for i, el in enumerate(kids):
        if el.tag == qn("w:p") and "2038" in _sect_col_widths(el):
            end = i
            break
    if end is None:
        return
    breaks = [
        i for i, el in enumerate(kids[:end])
        if el.tag == qn("w:p") and _has_col_break(el)
    ]
    if len(breaks) < 2:
        return
    for el in kids[breaks[0] + 1:breaks[1]]:
        if el.tag == qn("w:p") and not _plain_el(el).strip():
            _set_spacing(el, line="240")
        elif el.tag == qn("w:p") and _plain_el(el).strip().startswith("合同编号"):
            _set_spacing(el, before="72", line="220")
    for el in kids[breaks[1] + 1:end]:
        if el.tag == qn("w:p") and not _plain_el(el).strip():
            _set_spacing(el, line="240")
    _set_spacing(kids[end], before="72", line="220")


def _widen_owner_column(doc):
    """现储存卡号列原来只够 B01-07。公司全称放进去会折成三行，和品名、数量对不齐。"""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        if "现储存卡号" not in _plain_el(tbl):
            continue
        grid = tbl.find(qn("w:tblGrid"))
        if grid is None:
            return
        cols = list(grid.findall(qn("w:gridCol")))
        if len(cols) < 3:
            return
        old_card = int(cols[1].get(qn("w:w")) or 0)
        old_name = int(cols[2].get(qn("w:w")) or 0)
        new_card = 4000
        new_name = old_card + old_name - new_card
        if new_name < 1400:
            return
        cols[1].set(qn("w:w"), str(new_card))
        cols[2].set(qn("w:w"), str(new_name))
        widths = [int(c.get(qn("w:w")) or 0) for c in cols]
        for ri, tr in enumerate(tbl.findall(qn("w:tr"))):
            ci = 0
            for tc in tr.findall(qn("w:tc")):
                tcpr = tc.find(qn("w:tcPr"))
                span = 1
                if tcpr is not None:
                    gs = tcpr.find(qn("w:gridSpan"))
                    if gs is not None:
                        span = int(gs.get(qn("w:val")) or "1")
                if tcpr is not None and span == 1 and ci in (1, 2):
                    tcw = tcpr.find(qn("w:tcW"))
                    if tcw is not None:
                        tcw.set(qn("w:w"), str(widths[ci]))
                if ri > 0 and tcpr is not None:
                    valign = tcpr.find(qn("w:vAlign"))
                    if valign is None:
                        valign = OxmlElement("w:vAlign")
                        tcpr.append(valign)
                    valign.set(qn("w:val"), "center")
                ci += span
        return


def _lock_aligned_blocks(doc, rec):
    """分栏左右各走各的，名字一换行，日期和卡号就错位。这三处改成无边框表格，一行对一行。"""
    body = doc.element.body
    buyer = str(rec.get("buyer") or "")
    seller = str(rec.get("seller") or "")
    notice = str(rec.get("notice_no") or "")
    cdate = fmt_cn_date(rec.get("contract_date"))
    ndate = fmt_cn_date(rec.get("notice_date"))
    tdate = fmt_cn_date(rec.get("transfer_date"))
    song = _rpr("宋体", "24")
    deng24 = _rpr("等线", "24")
    deng22 = _rpr("等线", "22")
    nsim = _rpr("新宋体", "24")

    sign = _find_region(
        body,
        lambda el: _plain_el(el).strip() == "甲方：",
        lambda el: "1625" in _sect_col_widths(el),
    )
    if sign:
        start, end = sign
        total = _section_content_width(end) or 12042
        label = 1680
        name = (total - label * 2) // 2
        widths = [label, name, label, total - label * 2 - name]
        rows = [
            _row([
                _tc_el(_para([("甲方：", song)]), widths[0]),
                _tc_el(_para([(seller, song)]), widths[1]),
                _tc_el(_para([("乙方：", song)]), widths[2]),
                _tc_el(_para([(buyer, song)]), widths[3]),
            ]),
            _row([
                _tc_el(_para([("盖章：", song)]), widths[0]),
                _tc_el(_para([]), widths[1]),
                _tc_el(_para([("盖章：", song)]), widths[2]),
                _tc_el(_para([]), widths[3]),
            ], height="1100"),
            _row([
                _tc_el(_para([("日期：", song)]), widths[0]),
                _tc_el(_para([(cdate, song)]), widths[1]),
                _tc_el(_para([("日期：", song)]), widths[2]),
                _tc_el(_para([(cdate, song)]), widths[3]),
            ]),
        ]
        _swap_region(body, start, end, _borderless_table(rows, widths))

    stamp = _find_region(
        body,
        lambda el: _plain_el(el).strip() == "卖方盖章：",
        lambda el: "2396" in _sect_col_widths(el),
    )
    if stamp:
        start, end = stamp
        total = _section_content_width(end) or 9370
        widths = [2400, total - 2400]
        rows = [
            _row([
                _tc_el(_para([("卖方盖章：", nsim)], ind="400"), widths[0]),
                _tc_el(_para([]), widths[1]),
            ], height="700"),
            _row([
                _tc_el(_para([("签发日期：", nsim)], ind="400"), widths[0]),
                _tc_el(_para([(ndate, deng24)]), widths[1]),
            ]),
        ]
        _swap_region(body, start, end, _borderless_table(rows, widths))

    transfer = _find_region(
        body,
        lambda el: _plain_el(el).strip().startswith("转入方"),
        lambda el: "5190" in _sect_col_widths(el),
    )
    if transfer:
        start, end = transfer
        total = _section_content_width(end) or 9325
        left = 5200 if total > 5200 else total // 2
        widths = [left, total - left]
        rows = [
            _row([
                _tc_el(_para([("转入方：", deng24), (buyer, deng24)]), widths[0]),
                _tc_el(_para([("过户凭证：", deng22), (notice, deng22)]), widths[1]),
            ]),
            _row([
                _tc_el(_para([("（现货权人）", deng24)], ind="80"), widths[0]),
                _tc_el(_para([("原存储卡号：", deng22), (seller, deng22)]), widths[1]),
            ]),
            _row([
                _tc_el(_para([("转出方：", deng24), (seller, deng24)]), widths[0]),
                _tc_el(_para([("过户日期：", deng22), (tdate, deng22)]), widths[1]),
            ]),
            _row([
                _tc_el(_para([("（原货权人）", deng24)], ind="80"), widths[0]),
                _tc_el(_para([]), widths[1]),
            ]),
        ]
        _swap_region(body, start, end, _borderless_table(rows, widths))

    _align_contract_number(doc)
    _widen_owner_column(doc)


def fill_template_docx(rec, config, out_path):
    """复制 1 月范本，只改名称/数量/编号/日期。签章和过户抬头锁成同一行。"""
    src = contract_template_path()
    if not src:
        raise FileNotFoundError("缺少 templates/contract_template.docx")
    shutil.copy2(src, out_path)
    doc = Document(out_path)
    mapping = _template_mapping(rec, config)
    ab_names = cargo_owner_fields(rec)
    _replace_in_document(doc, mapping, ab_names)
    _lock_aligned_blocks(doc, rec)
    doc.save(out_path)
    return out_path


def build_docx_for_record(rec, config, out_path):
    tpl = contract_template_path()
    if tpl:
        return fill_template_docx(rec, config, out_path)
    doc = _setup_document()
    write_record_document(doc, rec, config, add_trailing_break=False)
    doc.save(out_path)
    return out_path


def build_docx_merged(records, config, out_path):
    recs = active_records(records)
    doc = _setup_document()
    for i, rec in enumerate(recs):
        write_record_document(doc, rec, config, add_trailing_break=(i < len(recs) - 1))
    doc.save(out_path)
    return out_path


def _convert_one_soffice(docx_path, pdf_path):
    docx_path = os.path.abspath(docx_path)
    pdf_path = os.path.abspath(pdf_path)
    out_dir = os.path.dirname(pdf_path)
    soffice = shutil.which("soffice") or shutil.which("soffice.exe")
    candidates = [
        soffice,
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for exe in candidates:
        if not exe or not os.path.exists(exe):
            continue
        subprocess.run(
            [exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
            check=True,
            timeout=120,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        produced = os.path.join(out_dir, Path(docx_path).stem + ".pdf")
        if produced != pdf_path and os.path.exists(produced):
            shutil.move(produced, pdf_path)
        if os.path.exists(pdf_path):
            return True
    return False


def convert_docx_to_pdf(docx_path, pdf_path):
    """优先 Word COM，其次 LibreOffice。失败则抛异常，由调用方降级到 reportlab。"""
    pairs = [(docx_path, pdf_path)]
    engine = _convert_pairs_word(pairs)
    if engine:
        return engine
    if _convert_one_soffice(docx_path, pdf_path):
        return "soffice"
    raise RuntimeError("docx->pdf conversion failed")


def _convert_pairs_word(pairs):
    try:
        import pythoncom
        import win32com.client
    except Exception:
        return None
    pythoncom.CoInitialize()
    word = None
    ok = 0
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        for docx_path, pdf_path in pairs:
            docx_path = os.path.abspath(docx_path)
            pdf_path = os.path.abspath(pdf_path)
            doc = word.Documents.Open(docx_path, ReadOnly=True)
            try:
                try:
                    doc.SaveAs(pdf_path, FileFormat=17)
                except Exception:
                    doc.ExportAsFixedFormat(pdf_path, 17)
            finally:
                doc.Close(False)
            if os.path.exists(pdf_path):
                ok += 1
        return "word" if ok == len(pairs) else None
    except Exception:
        return None
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def generate_files(records, out_dir, config=None):
    """按范本生成 Word + PDF。返回 [(docx, pdf, stem), ...] 以及实际使用的 pdf 引擎。"""
    config = config or load_config()
    recs = active_records(records)
    os.makedirs(out_dir, exist_ok=True)
    produced = []

    from pdf_generator import build_pdf_for_record

    for i, rec in enumerate(recs, 1):
        rec["storage_card"], rec["original_storage_card"] = cargo_owner_fields(rec)
        seller = safe_filename(rec.get("seller"), 20)
        buyer = safe_filename(rec.get("buyer"), 20)
        stem = f"{i:02d}_{seller}_{buyer}"
        docx_path = os.path.join(out_dir, stem + ".docx")
        pdf_path = os.path.join(out_dir, stem + ".pdf")
        build_docx_for_record(rec, config, docx_path)
        produced.append((docx_path, pdf_path, stem, rec))

    pairs = [(d, p) for d, p, _, _ in produced]
    pdf_engine = _convert_pairs_word(pairs)
    if not pdf_engine:
        all_soffice = True
        for docx_path, pdf_path in pairs:
            try:
                if not _convert_one_soffice(docx_path, pdf_path):
                    all_soffice = False
                    break
            except Exception:
                all_soffice = False
                break
        pdf_engine = "soffice" if all_soffice else None

    if not pdf_engine:
        for docx_path, pdf_path, stem, rec in produced:
            if os.path.exists(pdf_path):
                continue
            build_pdf_for_record(rec, config, pdf_path)
        pdf_engine = "reportlab"

    return [(d, p, s) for d, p, s, _ in produced], pdf_engine


if __name__ == "__main__":
    import sys

    sys.stdout.reconfigure(encoding="utf-8")
    xlsx = None
    for p in ROOT.iterdir():
        if p.suffix.lower() == ".xlsx" and "1月" in p.name and "链条" in p.name:
            xlsx = p
            break
    if not xlsx:
        print("未找到 1 月链条 Excel")
        sys.exit(1)
    recs, meta = parse_excel_chain(str(xlsx), filename=xlsx.name)
    print("file", xlsx.name, "meta", meta)
    print("total", len(recs))
    for r in recs:
        print(
            f"#{r['seq']} {r['seller']} -> {r['buyer']} "
            f"qty={r['qty']} price={r['unit_price']} amount={r['amount']} "
            f"no={r['contract_no']} cancelled={r['cancelled']} row={r['source_row']}"
        )
    expected = [
        ("上海安围建筑科技有限公司", "青岛万盛嘉合再生资源科技有限公司", 680.0, 2950.0, 2006000.0, "QWFH260101"),
        ("青岛万盛嘉合再生资源科技有限公司", "上海伸吉科技发展有限公司", 680.0, 2965.0, 2016200.0, "QWFH260102"),
        ("上海伸吉科技发展有限公司", "上海绿潭贸易有限公司", 680.0, 2980.0, 2026400.0, "QWFH260103"),
        ("上海绿潭贸易有限公司", "上海宝狮节能科技有限公司", 680.0, 2995.0, 2036600.0, "QWFH260104"),
    ]
    ok = True
    for exp in expected:
        found = False
        for r in recs:
            if (
                r["seller"] == exp[0]
                and r["buyer"] == exp[1]
                and r["qty"] == exp[2]
                and r["unit_price"] == exp[3]
                and r["amount"] == exp[4]
                and r["contract_no"] == exp[5]
            ):
                found = True
                break
        print("CHECK", exp[5], "OK" if found else "MISSING", exp)
        ok = ok and found
    print("num_to_chinese_capital(2006000) =", num_to_chinese_capital(2006000))
    print("PARSER", "PASS" if ok else "FAIL")
    sys.exit(0 if ok else 2)
