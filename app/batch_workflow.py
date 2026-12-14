"""批次状态与文件生命周期；界面和验收测试共用。"""
from __future__ import annotations
import hashlib
import json
import os
import tempfile
import uuid
from datetime import datetime
from pathlib import Path
from app_paths import user_data_dir
from excel_contract import DATE_FIELDS, FIELDS, fill_contract_xlsx, read_contract_inputs, record_issues, parse_date, _safe_name
from transfer_sheet import PDF_LAYOUT_VERSION


def file_hash(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def atomic_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, suffix=".tmp", delete=False) as stream:
        temporary = Path(stream.name)
        json.dump(value, stream, ensure_ascii=False, indent=2, default=str)
    try:
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def new_record(deal, index):
    from product_templates import profile
    deal = dict(deal)
    deal.setdefault('product', '增强纤维条板')
    deal.setdefault('unit', profile(deal['product'])['unit'])
    return {**deal, "id": uuid.uuid4().hex, "index": index, "selected": not deal.get("cancelled", False),
            "confirmed_blank": [], "reviewed": False, "dirty": True, "xlsx": "", "pdf": "",
            "xlsx_hash": "", "pdf_hash": "", "error": "", "layout_version": PDF_LAYOUT_VERSION, "pdf_layout_version": ""}


class Batch:
    def __init__(self, records=None, info=None, state_path=None):
        self.records = records or []
        self.info = info or {}
        self.state_path = Path(state_path) if state_path else user_data_dir() / "contract_draft.json"

    def persist(self):
        atomic_json(self.state_path, {"version": 1, "info": self.info, "records": self.records})

    @classmethod
    def restore(cls, state_path=None):
        batch = cls(state_path=state_path)
        if batch.state_path.exists():
            data = json.loads(batch.state_path.read_text(encoding="utf-8"))
            if data.get("version") != 1 or not isinstance(data.get("records"), list):
                raise ValueError("上次的合同草稿格式不正确，请重新选择链条文件。原 Excel 不受影响。")
            batch.records, batch.info = data["records"], data.get("info", {})
            for record in batch.records:
                if record.get("layout_version") != PDF_LAYOUT_VERSION:
                    record.update(layout_version=PDF_LAYOUT_VERSION, dirty=True, reviewed=False, pdf="", pdf_layout_version="")
        return batch

    def selected(self):
        return [r for r in self.records if r.get("selected")]

    def sequence_preview(self, start_number, start_date, skip_weekends=True, serial_width=None):
        from contract_sequence import sequence_plan
        plan = sequence_plan(self.selected(), start_number, start_date, skip_weekends, serial_width)
        chosen_ids = {item['id'] for item in plan}
        used = {str(r.get('contract_no') or '').strip() for r in self.records if r['id'] not in chosen_ids}
        duplicate = next((item['contract_no'] for item in plan if item['contract_no'] in used), None)
        if duplicate:
            raise ValueError(f'合同号 {duplicate} 与未勾选合同重复，请调整起始合同号。')
        return plan

    def apply_sequence(self, start_number, start_date, skip_weekends=True, serial_width=None):
        import copy
        plan = self.sequence_preview(start_number, start_date, skip_weekends, serial_width)
        lookup = {r['id']: r for r in self.records}
        before = [(lookup[item['id']], copy.deepcopy(lookup[item['id']])) for item in plan]
        try:
            for item in plan:
                self.edit(lookup[item['id']], {key:item[key] for key in ('contract_no','contract_date')})
            self.persist()
        except Exception:
            for record, original in before:
                record.clear()
                record.update(original)
            raise
        return plan

    def edit(self, record, values):
        values = dict(values)
        for field in DATE_FIELDS:
            if values.get(field):
                try:
                    parsed = parse_date(values[field])
                    values[field] = parsed.isoformat() if parsed else ""
                except ValueError:
                    pass  # Keep the user's input so the UI can explain what needs correction.
        changed = any(str(record.get(k) if record.get(k) is not None else "").strip() != str(v).strip() for k, v in values.items())
        if changed:
            record.update(values)
            record.update(reviewed=False, dirty=True, confirmed_blank=[], pdf="", error="")
        return changed

    def confirm(self, record):
        blanks = [k for k in FIELDS if record.get(k) is None or str(record[k]).strip() == ""]
        candidate = {**record, "confirmed_blank": blanks}
        issues = record_issues(candidate)
        if issues:
            raise ValueError(issues[0][1])
        for field in DATE_FIELDS:
            if record.get(field):
                parsed = parse_date(record[field])
                record[field] = parsed.isoformat() if parsed else ""
        record.update(confirmed_blank=blanks, reviewed=True, error="")

    def save_selected(self, root, on_result=None):
        records = self.selected()
        if not records:
            raise ValueError("请先勾选需要生成的合同。")
        if any(not r.get("reviewed") or record_issues(r) for r in records):
            raise ValueError("还有合同未确认，请先处理待确认信息。")
        folder = Path(root) / (datetime.now().strftime("合同_%Y%m%d_%H%M%S_") + uuid.uuid4().hex[:6])
        folder.mkdir(parents=True)
        for r in records:
            path = folder / f"{r['index']:02d}_{_safe_name(r.get('seller'))}_{_safe_name(r.get('buyer'))}.xlsx"
            try:
                fill_contract_xlsx(r, path)
                r.update(xlsx=str(path), xlsx_hash=file_hash(path), dirty=False, pdf="", pdf_hash="", error="", pdf_layout_version="")
            except Exception as error:
                r["error"] = str(error)
            self.persist()
            if on_result:
                on_result(r)
        return str(folder)

    def prepare_export(self):
        """外部修改须重新确认；始终保留人工已修改的 Excel，不重写。"""
        ready, changed = [], []
        for r in self.selected():
            if r.get("dirty") or not r.get("xlsx"):
                raise ValueError(f"第 {r['index']} 份合同尚未保存为三页版 Excel，请先点击保存合同 Excel。旧版文件会保留。")
            path = r["xlsx"]
            digest = file_hash(path)
            if digest != r.get("xlsx_hash"):
                values = read_contract_inputs(path)
                values = {k: (v.isoformat()[:10] if hasattr(v, "isoformat") else v) for k, v in values.items()}
                r.update(values)
                r.update(xlsx_hash=digest, reviewed=False, confirmed_blank=[], pdf="", pdf_hash="", error="")
                changed.append(r)
            elif r.get("reviewed") and not record_issues(r):
                if not (r.get("pdf") and Path(r["pdf"]).exists() and r.get("pdf_hash") == digest and r.get("pdf_layout_version") == PDF_LAYOUT_VERSION):
                    ready.append(r)
            else:
                changed.append(r)
        self.persist()
        return ready, changed


def row_status(record):
    if record.get("error"):
        return "未完成：查看提示"
    issues = record_issues(record)
    if issues:
        labels = "、".join(FIELDS[field] for field, _message in issues)
        return "待处理：" + labels
    if not record.get("reviewed"):
        return "信息齐全，可保存 Excel"
    if record.get("dirty") or not record.get("xlsx"):
        return "已确认，待保存 Excel"
    if record.get("pdf"):
        return "PDF 已生成"
    return "Excel 已保存，待导出"
