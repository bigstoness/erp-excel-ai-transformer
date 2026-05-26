from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook


def test_demo_pipeline() -> None:
    base = Path(__file__).resolve().parents[1]
    script = base / "scripts" / "erp_excel_pipeline.py"
    subprocess.run([sys.executable, str(script), "demo", "--base", str(base)], check=True)

    upload = base / "outputs" / "erp_upload_generated.xlsx"
    review = base / "outputs" / "review_checklist.xlsx"
    memory = base / "memory" / "template_memory.json"
    assert upload.exists()
    assert review.exists()
    assert memory.exists()

    wb = load_workbook(upload, data_only=True)
    ws = wb["ERP Upload"]
    assert ws["B2"].value == "苹果"
    assert ws["D2"].value == 20
    assert ws["F2"].value == "上海一仓"

    payload = json.loads(memory.read_text(encoding="utf-8"))
    assert payload["templates"]
