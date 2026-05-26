from __future__ import annotations

import argparse
import hashlib
import json
import re
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


TODAY = date.today()


@dataclass
class ExtractedRecord:
    source_file: str
    sheet: str
    row: int
    source_text: str
    values: dict[str, Any]
    confidence: dict[str, float]
    issues: list[str]


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def save_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def normalize_header(value: Any) -> str:
    return normalize_text(value).lower().replace(" ", "")


def parse_number(value: str) -> float | int | None:
    cleaned = value.replace(",", "").replace("，", "")
    match = re.search(r"-?\d+(?:\.\d+)?", cleaned)
    if not match:
        return None
    number = float(match.group(0))
    return int(number) if number.is_integer() else number


def parse_date(value: str) -> str | None:
    value = normalize_text(value)
    patterns = [
        (r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", True),
        (r"(\d{1,2})月(\d{1,2})日", False),
        (r"(\d{1,2})[-/.](\d{1,2})", False),
    ]
    for pattern, has_year in patterns:
        match = re.search(pattern, value)
        if not match:
            continue
        if has_year:
            year, month, day = [int(part) for part in match.groups()]
        else:
            year = TODAY.year
            month, day = [int(part) for part in match.groups()]
        try:
            return date(year, month, day).isoformat()
        except ValueError:
            return None
    return None


def split_source_text(text: str) -> list[str]:
    parts = re.split(r"[;；,，\n\r]+", text)
    return [part.strip() for part in parts if part.strip()]


def extract_key_value(text: str, aliases: list[str]) -> tuple[str | None, float]:
    for alias in sorted(aliases, key=len, reverse=True):
        escaped = re.escape(alias)
        pattern = rf"(?:^|[;；,，\s]){escaped}\s*[:：=]\s*([^;；,，\n\r]+)"
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip(), 0.92
    return None, 0.0


def guess_material_name(text: str) -> tuple[str | None, float]:
    value, score = extract_key_value(text, ["物料名称", "商品名称", "品名", "产品", "商品", "名称", "物料", "补货"])
    if value:
        return value, score
    chunks = split_source_text(text)
    for chunk in chunks:
        if re.search(r"(数量|日期|仓|规格|型号|单位|供应商|编码|sku)", chunk, re.IGNORECASE):
            continue
        cleaned = re.sub(r"^(采购|订购|请购|需要|补货)[:：]?", "", chunk).strip()
        if 1 <= len(cleaned) <= 30:
            return cleaned, 0.52
    return None, 0.0


def guess_quantity_unit(text: str) -> tuple[Any, str | None, float]:
    value, score = extract_key_value(text, ["数量", "采购数量", "订购数量", "qty", "Qty"])
    if value:
        number = parse_number(value)
        unit_match = re.search(r"\d+(?:\.\d+)?\s*([A-Za-z\u4e00-\u9fff]+)", value)
        unit = unit_match.group(1) if unit_match else None
        return number, unit, score if number is not None else 0.2
    match = re.search(r"(\d+(?:\.\d+)?)\s*(箱|件|个|包|袋|台|套|kg|KG|吨|米|瓶|支)", text)
    if match:
        number = parse_number(match.group(1))
        return number, match.group(2), 0.74
    return None, None, 0.0


def split_embedded_spec(values: dict[str, Any], confidence: dict[str, float]) -> None:
    name = normalize_text(values.get("物料名称"))
    if not name or values.get("规格型号"):
        return
    match = re.search(r"^(.+?)\s+((?:\d+(?:\.\d+)?\s*)?(?:ml|ML|l|L|g|G|kg|KG|克|千克|公斤|斤|升).*)$", name)
    if not match:
        return
    values["物料名称"] = match.group(1).strip()
    values["规格型号"] = match.group(2).strip()
    confidence["规格型号"] = min(max(confidence.get("物料名称", 0.7) - 0.08, 0.72), 0.86)


def coerce_value(field_name: str, raw: Any, field_cfg: dict[str, Any]) -> Any:
    if raw is None:
        return None
    field_type = field_cfg.get("type", "text")
    text = normalize_text(raw)
    if field_type == "number":
        return parse_number(text)
    if field_type == "date":
        return parse_date(text) or text
    return text


def headers_from_row(ws, header_row: int) -> dict[str, int]:
    result: dict[str, int] = {}
    for cell in ws[header_row]:
        text = normalize_text(cell.value)
        if text:
            result[text] = cell.column
    return result


def find_clean_table_records(source_path: Path, schema: dict[str, Any]) -> list[ExtractedRecord]:
    wb = load_workbook(source_path, data_only=True)
    fields = schema["fields"]
    alias_to_field: dict[str, str] = {}
    for field_name, cfg in fields.items():
        for alias in cfg.get("aliases", []):
            alias_to_field[normalize_header(alias)] = field_name

    records: list[ExtractedRecord] = []
    for ws in wb.worksheets:
        for header_row in range(1, min(ws.max_row, 8) + 1):
            column_to_field: dict[int, str] = {}
            for cell in ws[header_row]:
                normalized = normalize_header(cell.value)
                if normalized in alias_to_field:
                    column_to_field[cell.column] = alias_to_field[normalized]
            if len(column_to_field) < 3:
                continue
            for row_index in range(header_row + 1, ws.max_row + 1):
                values: dict[str, Any] = {}
                confidence: dict[str, float] = {}
                row_cells = [ws.cell(row_index, col).value for col in range(1, ws.max_column + 1)]
                if not any(normalize_text(cell) for cell in row_cells):
                    continue
                for column, field_name in column_to_field.items():
                    raw = ws.cell(row_index, column).value
                    if normalize_text(raw):
                        values[field_name] = coerce_value(field_name, raw, fields[field_name])
                        confidence[field_name] = 0.96
                source_text = " | ".join(normalize_text(cell) for cell in row_cells if normalize_text(cell))
                records.append(
                    ExtractedRecord(
                        source_file=source_path.name,
                        sheet=ws.title,
                        row=row_index,
                        source_text=source_text,
                        values=values,
                        confidence=confidence,
                        issues=[],
                    )
                )
            if records:
                return records
    return records


def extract_messy_records(source_path: Path, schema: dict[str, Any]) -> list[ExtractedRecord]:
    wb = load_workbook(source_path, data_only=True)
    fields = schema["fields"]
    records: list[ExtractedRecord] = []
    for ws in wb.worksheets:
        for row_index in range(1, ws.max_row + 1):
            cells = [normalize_text(ws.cell(row_index, col).value) for col in range(1, ws.max_column + 1)]
            text = "；".join(cell for cell in cells if cell)
            if not text:
                continue
            signal_count = len(re.findall(r"(物料|商品|品名|规格|数量|仓|日期|交期|供应商|sku|编码)", text, re.IGNORECASE))
            if signal_count < 2:
                continue
            values: dict[str, Any] = {}
            confidence: dict[str, float] = {}

            for field_name, cfg in fields.items():
                raw, score = extract_key_value(text, cfg.get("aliases", []))
                if raw:
                    values[field_name] = coerce_value(field_name, raw, cfg)
                    confidence[field_name] = score

            if "物料名称" not in values:
                material, score = guess_material_name(text)
                if material:
                    values["物料名称"] = material
                    confidence["物料名称"] = score

            quantity, unit, score = guess_quantity_unit(text)
            if quantity is not None and "数量" not in values:
                values["数量"] = quantity
                confidence["数量"] = score
            if unit and "单位" not in values:
                values["单位"] = unit
                confidence["单位"] = min(score, 0.78)

            if "到货日期" not in values:
                parsed = parse_date(text)
                if parsed:
                    values["到货日期"] = parsed
                    confidence["到货日期"] = 0.68

            split_embedded_spec(values, confidence)

            if values:
                records.append(
                    ExtractedRecord(
                        source_file=source_path.name,
                        sheet=ws.title,
                        row=row_index,
                        source_text=text,
                        values=values,
                        confidence=confidence,
                        issues=[],
                    )
                )
    return records


def validate_record(record: ExtractedRecord, schema: dict[str, Any]) -> ExtractedRecord:
    required = schema.get("required_fields", [])
    min_conf = schema.get("validation", {}).get("min_confidence_for_auto_pass", 0.72)
    issues = []
    for field_name in required:
        value = record.values.get(field_name)
        if value in (None, ""):
            issues.append(f"缺少必填字段: {field_name}")
        elif record.confidence.get(field_name, 0) < min_conf:
            issues.append(f"低置信度字段: {field_name}")
    if record.values.get("数量") is not None and parse_number(str(record.values["数量"])) is None:
        issues.append("数量不是有效数字")
    record.issues = issues
    return record


def extract_records(source_paths: list[Path], schema: dict[str, Any]) -> list[ExtractedRecord]:
    all_records: list[ExtractedRecord] = []
    for source_path in source_paths:
        clean_records = find_clean_table_records(source_path, schema)
        records = clean_records or extract_messy_records(source_path, schema)
        for record in records:
            all_records.append(validate_record(record, schema))
    return all_records


def copy_row_style(ws, from_row: int, to_row: int, max_column: int) -> None:
    for column in range(1, max_column + 1):
        src = ws.cell(from_row, column)
        dst = ws.cell(to_row, column)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.fill:
            dst.fill = copy(src.fill)


def write_upload(template_path: Path, output_path: Path, records: list[ExtractedRecord], schema: dict[str, Any]) -> None:
    wb = load_workbook(template_path)
    sheet_name = schema.get("target_sheet") or wb.sheetnames[0]
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    header_row = int(schema.get("header_row", 1))
    data_start_row = int(schema.get("data_start_row", header_row + 1))
    style_row = int(schema.get("copy_style_from_row", data_start_row))
    headers = headers_from_row(ws, header_row)
    defaults = schema.get("defaults", {})

    for index, record in enumerate(records):
        row = data_start_row + index
        copy_row_style(ws, style_row, row, ws.max_column)
        for header, column in headers.items():
            value = record.values.get(header, defaults.get(header))
            if value is not None:
                ws.cell(row, column).value = value

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def write_review(review_path: Path, records: list[ExtractedRecord], schema: dict[str, Any]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "二次核验"
    fields = list(schema["fields"].keys())
    headers = ["状态", "问题", "来源文件", "Sheet", "行号", "原始内容"] + fields
    ws.append(headers)

    ok_fill = PatternFill("solid", fgColor="D9EAD3")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    bad_fill = PatternFill("solid", fgColor="F4CCCC")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for record in records:
        status = "待确认" if record.issues else "自动通过"
        row = [
            status,
            "；".join(record.issues),
            record.source_file,
            record.sheet,
            record.row,
            record.source_text,
        ]
        row.extend(record.values.get(field, "") for field in fields)
        ws.append(row)
        fill = ok_fill if status == "自动通过" else warn_fill
        for cell in ws[ws.max_row]:
            cell.fill = fill
        if status == "待确认":
            ws.cell(ws.max_row, 2).fill = bad_fill

    legend = wb.create_sheet("说明")
    legend.append(["用途", "说明"])
    legend.append(["二次核验", "先看状态和问题列，人工修正低置信度或缺失字段后再上传 ERP。"])
    legend.append(["自我升级", "程序会记住模板指纹、表头和字段别名建议，但不会无审核覆盖关键规则。"])
    legend.append(["AI 接口", "当前原型用规则抽取模拟 AI 结构化输出；后续可替换 extract_records 阶段。"])
    for sheet in wb.worksheets:
        for column_cells in sheet.columns:
            width = max(len(normalize_text(cell.value)) for cell in column_cells)
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(width + 2, 10), 45)
        sheet.freeze_panes = "A2"

    review_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(review_path)


def workbook_fingerprint(path: Path, header_row: int = 1) -> dict[str, Any]:
    wb = load_workbook(path, data_only=True)
    pieces = []
    sheets = []
    for ws in wb.worksheets:
        headers = [normalize_text(cell.value) for cell in ws[header_row] if normalize_text(cell.value)]
        sheets.append({"name": ws.title, "headers": headers})
        pieces.append(ws.title + "|" + "|".join(headers))
    digest = hashlib.sha256("\n".join(pieces).encode("utf-8")).hexdigest()[:16]
    return {"fingerprint": digest, "sheets": sheets}


def update_memory(memory_path: Path, template_path: Path, schema: dict[str, Any], records: list[ExtractedRecord]) -> None:
    memory = load_json(memory_path) if memory_path.exists() else {"version": 1, "templates": {}, "field_alias_suggestions": {}}
    fp = workbook_fingerprint(template_path, int(schema.get("header_row", 1)))
    template_key = fp["fingerprint"]
    memory["templates"][template_key] = {
        "template_file": template_path.name,
        "last_seen": datetime.now().isoformat(timespec="seconds"),
        "schema_name": schema.get("schema_name"),
        "sheets": fp["sheets"],
    }

    suggestions = memory.setdefault("field_alias_suggestions", {})
    for field_name, cfg in schema.get("fields", {}).items():
        bucket = suggestions.setdefault(field_name, {})
        for alias in cfg.get("aliases", []):
            item = bucket.setdefault(alias, {"seen": 0, "trusted": False})
            item["seen"] += 1

    memory.setdefault("runs", []).append(
        {
            "time": datetime.now().isoformat(timespec="seconds"),
            "template_fingerprint": template_key,
            "records": len(records),
            "records_need_review": sum(1 for record in records if record.issues),
        }
    )
    memory["runs"] = memory["runs"][-20:]
    save_json(memory_path, memory)


def create_demo_files(source_path: Path, template_path: Path) -> None:
    source_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "混乱采购记录"
    ws["A1"] = "业务员随手记录"
    ws["A2"] = "商品: 苹果; 规格: 5kg/箱; 数量: 20箱; 仓库: 上海一仓; 到货日期: 2026-05-30; 供应商: 绿源"
    ws["A3"] = "品名：香蕉，包装：10kg/箱，订购数量：12箱，收货仓：广州仓，交期：5月31日，厂家：南方果品"
    ws["A4"] = "SKU=MAT-003; 物料=打印纸; 型号=A4 80g; qty=50包; 仓=北京仓; 日期=2026/06/02"
    ws["A5"] = "需要补货：洗手液 500ml，30瓶，库房：成都仓，预计6月5日到"
    ws["B5"] = "备注：缺供应商"
    ws["A6"] = "普通说明：这一行不应该被当成上传记录"
    ws.column_dimensions["A"].width = 90
    ws.column_dimensions["B"].width = 24
    wb.save(source_path)

    wb = Workbook()
    ws = wb.active
    ws.title = "ERP Upload"
    headers = ["物料编码", "物料名称", "规格型号", "数量", "单位", "仓库", "到货日期", "供应商", "备注"]
    ws.append(headers)
    ws.append(["", "", "", "", "", "", "", "", ""])
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="1F1F1F")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    for column in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(column)].width = 16
    ws.freeze_panes = "A2"
    template_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(template_path)


def process(args: argparse.Namespace) -> None:
    schema = load_json(Path(args.config))
    source_paths = [Path(path) for path in args.sources]
    records = extract_records(source_paths, schema)
    write_upload(Path(args.template), Path(args.output), records, schema)
    write_review(Path(args.review), records, schema)
    update_memory(Path(args.memory), Path(args.template), schema, records)
    print(json.dumps({
        "records": len(records),
        "needs_review": sum(1 for record in records if record.issues),
        "output": args.output,
        "review": args.review,
        "memory": args.memory,
    }, ensure_ascii=False, indent=2))


def demo(args: argparse.Namespace) -> None:
    base = Path(args.base)
    source_path = base / "examples" / "messy_source.xlsx"
    template_path = base / "examples" / "erp_upload_template.xlsx"
    output_path = base / "outputs" / "erp_upload_generated.xlsx"
    review_path = base / "outputs" / "review_checklist.xlsx"
    memory_path = base / "memory" / "template_memory.json"
    create_demo_files(source_path, template_path)
    process(
        argparse.Namespace(
            config=str(base / "config" / "generic_erp_schema.json"),
            sources=[str(source_path)],
            template=str(template_path),
            output=str(output_path),
            review=str(review_path),
            memory=str(memory_path),
        )
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="AI-ready Excel to ERP upload pipeline.")
    subparsers = parser.add_subparsers(dest="command", required=True)
    demo_parser = subparsers.add_parser("demo", help="Create demo files and run the pipeline.")
    demo_parser.add_argument("--base", default=".", help="Project base directory.")
    demo_parser.set_defaults(func=demo)

    process_parser = subparsers.add_parser("process", help="Process source Excel files into an ERP template.")
    process_parser.add_argument("--config", required=True)
    process_parser.add_argument("--template", required=True)
    process_parser.add_argument("--sources", nargs="+", required=True)
    process_parser.add_argument("--output", required=True)
    process_parser.add_argument("--review", required=True)
    process_parser.add_argument("--memory", required=True)
    process_parser.set_defaults(func=process)
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
