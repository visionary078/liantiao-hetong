# -*- coding: utf-8 -*-
"""reportlab 降级 PDF：内容结构与 Word 版一一对应。"""
from __future__ import annotations

import os

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm, mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from generator import (
    CLAUSE_BREACH,
    CLAUSE_DELIVERY,
    CLAUSE_DISPUTE,
    CLAUSE_EFFECT,
    CLAUSE_PAYMENT,
    CLAUSE_PREAMBLE,
    CLAUSE_QUALITY,
    CLAUSE_VAT_NOTE,
    NOTICE_BODY,
    NOTICE_SCAN,
    TRANSFER_NOTES,
    WAREHOUSE_TEXT,
    active_records,
    cargo_owner_fields,
    fmt_cn_date,
    fmt_money,
    fmt_price,
    fmt_qty,
    num_to_chinese_capital,
    tax_split,
    _to_float,
)

CID_FONT = "STSong-Light"
_FONT_REGISTERED = False


def _register_font():
    global _FONT_REGISTERED, CID_FONT
    if _FONT_REGISTERED:
        return CID_FONT
    try:
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
        CID_FONT = "STSong-Light"
        _FONT_REGISTERED = True
        return CID_FONT
    except Exception:
        pass
    # 后备：系统 TrueType（仅 TrueType 轮廓，不用 CFF 的 Noto ttc）
    candidates = [
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\simfang.ttf",
        r"C:\Windows\Fonts\simkai.ttf",
        r"C:\Windows\Fonts\simhei.ttf",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/usr/share/fonts/truetype/arphic/uming.ttc",
    ]
    from reportlab.pdfbase.ttfonts import TTFont

    for path in candidates:
        if not os.path.exists(path):
            continue
        try:
            pdfmetrics.registerFont(TTFont("CN-Fallback", path, subfontIndex=0))
            CID_FONT = "CN-Fallback"
            _FONT_REGISTERED = True
            return CID_FONT
        except Exception:
            continue
    CID_FONT = "Helvetica"
    _FONT_REGISTERED = True
    return CID_FONT


def _styles():
    font = _register_font()
    ss = getSampleStyleSheet()
    styles = {
        "title": ParagraphStyle(
            "cn_title",
            parent=ss["Normal"],
            fontName=font,
            fontSize=18,
            leading=26,
            alignment=TA_CENTER,
            spaceAfter=12,
            spaceBefore=4,
        ),
        "h2": ParagraphStyle(
            "cn_h2",
            parent=ss["Normal"],
            fontName=font,
            fontSize=16,
            leading=22,
            alignment=TA_CENTER,
            spaceAfter=8,
            spaceBefore=4,
        ),
        "body": ParagraphStyle(
            "cn_body",
            parent=ss["Normal"],
            fontName=font,
            fontSize=11,
            leading=18,
            alignment=TA_LEFT,
            spaceAfter=1,
            spaceBefore=1,
        ),
        "center": ParagraphStyle(
            "cn_center",
            parent=ss["Normal"],
            fontName=font,
            fontSize=11,
            leading=16,
            alignment=TA_CENTER,
        ),
        "table": ParagraphStyle(
            "cn_table",
            parent=ss["Normal"],
            fontName=font,
            fontSize=10.5,
            leading=14,
            alignment=TA_CENTER,
        ),
        "table_left": ParagraphStyle(
            "cn_table_left",
            parent=ss["Normal"],
            fontName=font,
            fontSize=10.5,
            leading=14,
            alignment=TA_LEFT,
        ),
        "small": ParagraphStyle(
            "cn_small",
            parent=ss["Normal"],
            fontName=font,
            fontSize=10.5,
            leading=16,
            alignment=TA_LEFT,
        ),
    }
    return styles, font


def _p(text, style):
    return Paragraph(str(text or "").replace("\n", "<br/>"), style)


def _spaced_title(text):
    return " ".join(list(text.replace(" ", "")))


def _grid_style(font, header_rows=1):
    cmds = [
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 10.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    if header_rows:
        cmds.append(("BACKGROUND", (0, 0), (-1, header_rows - 1), colors.Color(0.95, 0.95, 0.95)))
        cmds.append(("FONTNAME", (0, 0), (-1, header_rows - 1), font))
    return TableStyle(cmds)


def _story_contract(rec, config, styles, font):
    vat_rate = float(config.get("vat_rate", 0.13))
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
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
    cap = num_to_chinese_capital(amount) if amount else ""

    story = [
        _p(_spaced_title("购销合同"), styles["title"]),
        _p(f"卖方（甲方）：  {seller}", styles["body"]),
        _p(f"买方（乙方）：  {buyer}", styles["body"]),
        _p(f"合同编号：  {rec.get('contract_no') or ''}", styles["body"]),
        Spacer(1, 6),
        _p(CLAUSE_PREAMBLE, styles["body"]),
        _p("一、  名称、数量及价格：", styles["body"]),
    ]
    data = [
        ["品名", "数量", "含税单价", "不含税总价", "税额", "含税总价"],
        [product, qty_unit, fmt_price(price), fmt_money(excl), fmt_money(tax), fmt_money(amount)],
        ["小计", qty_unit, "", "", "", fmt_money(amount)],
        ["合计人民币金额（含税）", cap, "", "", "", ""],
    ]
    t = Table(data, colWidths=[3.2 * cm, 2.4 * cm, 2.6 * cm, 3.2 * cm, 2.8 * cm, 3.2 * cm])
    t.setStyle(_grid_style(font))
    t.setStyle(TableStyle([
        ("SPAN", (1, 3), (-1, 3)),
        ("ALIGN", (0, 3), (0, 3), "LEFT"),
        ("ALIGN", (1, 3), (1, 3), "LEFT"),
    ]))
    story += [
        t,
        Spacer(1, 6),
        _p("备注：", styles["body"]),
        _p(CLAUSE_VAT_NOTE, styles["body"]),
        _p("二、交货时间及地点：", styles["body"]),
    ]
    for line in CLAUSE_DELIVERY:
        story.append(_p(line, styles["body"]))
    story.append(_p("三、  付款方式：", styles["body"]))
    for line in CLAUSE_PAYMENT:
        story.append(_p(line, styles["body"]))
    story.append(_p("四、质量保证：", styles["body"]))
    for line in CLAUSE_QUALITY:
        story.append(_p(line, styles["body"]))
    story.append(_p("五、违约责任：", styles["body"]))
    for line in CLAUSE_BREACH:
        story.append(_p(line, styles["body"]))
    story.append(_p("六、  解决合同争议的方式：", styles["body"]))
    story.append(_p(CLAUSE_DISPUTE, styles["body"]))
    story.append(_p("七、合同生效：", styles["body"]))
    for line in CLAUSE_EFFECT:
        story.append(_p(line, styles["body"]))
    story.append(Spacer(1, 16))
    sign = Table(
        [
            ["甲方：", "乙方："],
            ["盖章：", "盖章："],
            ["日期：", "日期："],
            [seller, buyer],
            [fmt_cn_date(rec.get("contract_date")), fmt_cn_date(rec.get("contract_date"))],
        ],
        colWidths=[8.5 * cm, 8.5 * cm],
    )
    sign.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(sign)
    return story


def _story_notice(rec, config, styles, font):
    wh = config.get("warehouse") or WAREHOUSE_TEXT
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
    product = rec.get("product") or ""
    qty_s = fmt_qty(rec.get("qty"))
    unit = rec.get("unit") or "吨"
    spec = rec.get("spec") or ""
    remark = rec.get("goods_remark") or ""
    story = [
        _p(_spaced_title("货物提货权转移通知书"), styles["title"]),
        _p(f"编号：  {rec.get('notice_no') or ''}", styles["body"]),
        _p(f"保管单位：{wh.get('name', WAREHOUSE_TEXT['name'])}", styles["body"]),
        _p(f"地址：    {wh.get('address', WAREHOUSE_TEXT['address'])}", styles["body"]),
        _p(
            f"联系人：   {wh.get('contact', WAREHOUSE_TEXT['contact'])}                          "
            f"电话： {wh.get('phone', WAREHOUSE_TEXT['phone'])}",
            styles["body"],
        ),
        _p(f"邮箱：   {wh.get('email', WAREHOUSE_TEXT['email'])}          传真：", styles["body"]),
        Spacer(1, 6),
    ]
    party = Table(
        [
            [_p("卖方", styles["table"]), _p(f"{seller}<br/>联系人：                                     电话：", styles["table_left"])],
            [_p("买方", styles["table"]), _p(f"{buyer}<br/>联系人：                                     电话：", styles["table_left"])],
        ],
        colWidths=[2.4 * cm, 14.4 * cm],
    )
    party.setStyle(_grid_style(font, header_rows=0))
    story += [party, Spacer(1, 8), _p(NOTICE_BODY, styles["body"]), Spacer(1, 6)]
    goods = Table(
        [
            [_p("货物描述", styles["table"]), "", "", "", ""],
            ["品名【货物】", "品牌、型号、规格", "数量", "单位", "备注"],
            [product, spec, qty_s, unit, remark],
            ["合计", "", qty_s, unit, ""],
        ],
        colWidths=[4.2 * cm, 4.2 * cm, 2.6 * cm, 2.4 * cm, 3.4 * cm],
    )
    goods.setStyle(_grid_style(font, header_rows=0))
    goods.setStyle(TableStyle([
        ("SPAN", (0, 0), (-1, 0)),
        ("SPAN", (0, 3), (1, 3)),
        ("BACKGROUND", (0, 1), (-1, 1), colors.Color(0.95, 0.95, 0.95)),
    ]))
    fee_date = fmt_cn_date(rec.get("transfer_date"))
    story += [
        goods,
        Spacer(1, 10),
        _p(f"卖方负责支付的仓储费截止日,    {fee_date}   以后的费用由买方负担。", styles["body"]),
        _p("其他需要说明的事宜：", styles["body"]),
        _p("货转费用由卖方承担。", styles["body"]),
        _p(NOTICE_SCAN, styles["body"]),
        Spacer(1, 16),
        _p("卖方盖章：", styles["body"]),
        _p(f"签发日期：  {fmt_cn_date(rec.get('notice_date'))}", styles["body"]),
    ]
    return story


def _story_transfer(rec, config, styles, font):
    wh = config.get("warehouse") or WAREHOUSE_TEXT
    seller = rec.get("seller") or ""
    buyer = rec.get("buyer") or ""
    product = rec.get("product") or ""
    qty_s = fmt_qty(rec.get("qty"))
    unit = rec.get("unit") or "吨"
    remark = rec.get("pieces") or ""
    card, orig = cargo_owner_fields(rec)
    story = [
        _p(wh.get("name", WAREHOUSE_TEXT["name"]), styles["h2"]),
        _p(_spaced_title("过户入库单"), styles["title"]),
        _p(f"转入方：{buyer}", styles["body"]),
        _p("（现货权人）", styles["body"]),
        _p(f"转出方 ：{seller}", styles["body"]),
        _p("（原货权人）", styles["body"]),
        _p(f"过户凭证：  {rec.get('notice_no') or ''}", styles["body"]),
        _p(f"原存储卡号：  {orig}", styles["body"]),
        _p(f"过户日期：  {fmt_cn_date(rec.get('transfer_date'))}", styles["body"]),
        Spacer(1, 6),
    ]
    tbl = Table(
        [
            ["序号", "现储存卡号【货主】", "品名", "数量", "单位", "备注"],
            ["1", card, product, qty_s, unit, remark],
            ["合计", "", "", qty_s, unit, ""],
        ],
        colWidths=[1.6 * cm, 4.2 * cm, 3.6 * cm, 2.4 * cm, 2.0 * cm, 2.8 * cm],
    )
    tbl.setStyle(_grid_style(font))
    tbl.setStyle(TableStyle([("SPAN", (0, 2), (2, 2))]))
    story += [
        tbl,
        Spacer(1, 12),
        _p(f"仓库盖章：{wh.get('name', WAREHOUSE_TEXT['name'])}", styles["body"]),
        _p("注意事项：", styles["body"]),
    ]
    for line in TRANSFER_NOTES:
        story.append(_p(line, styles["small"]))
    return story


def _record_flowables(rec, config, styles, font):
    flow = []
    flow += _story_contract(rec, config, styles, font)
    flow.append(PageBreak())
    flow += _story_notice(rec, config, styles, font)
    flow.append(PageBreak())
    flow += _story_transfer(rec, config, styles, font)
    return flow


def _build_doc(path, flowables):
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    doc = SimpleDocTemplate(
        path,
        pagesize=A4,
        leftMargin=2.2 * cm,
        rightMargin=2.2 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.6 * cm,
        title="购销合同",
    )
    doc.build(flowables)


def build_pdf_for_record(rec, config, out_path):
    styles, font = _styles()
    _build_doc(out_path, _record_flowables(rec, config, styles, font))
    return out_path


def build_pdf_merged(records, config, out_path):
    styles, font = _styles()
    recs = active_records(records)
    flow = []
    for i, rec in enumerate(recs):
        flow += _record_flowables(rec, config, styles, font)
        if i < len(recs) - 1:
            flow.append(PageBreak())
    _build_doc(out_path, flow)
    return out_path
