#!/usr/bin/env python3
"""
Extract equipment summary from KTP (карта технологического процесса) documents.

One KTP file -> one row in the output table:
  № КТП | Оборудование... | Вид выполняемых работ | Назначение оборудования
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Iterable

from docx import Document
import pandas as pd

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def clean(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def convert_doc_to_docx(src: Path, dest_dir: Path) -> Path:
    """Convert .doc to .docx using LibreOffice. Returns path to new file."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        "soffice",
        "--headless",
        "--convert-to", "docx",
        "--outdir", str(dest_dir),
        str(src),
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")
    # Find the produced file
    candidates = list(dest_dir.glob(src.stem + "*.docx"))
    if not candidates:
        # fallback: any new docx
        candidates = list(dest_dir.glob("*.docx"))
    if not candidates:
        raise RuntimeError(f"No .docx produced from {src}")
    return candidates[0]


# ---------------------------------------------------------------------------
# Extraction
# ---------------------------------------------------------------------------

KTP_NUM_RE = re.compile(
    r"КТП[.\s]*[ВB]?[.\s\-]*СИБ[.\s]*(?:ТРПУ[.\s\-]*\d+[.\s\-]*)?[\d.]+",
    re.IGNORECASE,
)

WORK_TYPE_MARKERS = (
    "вид технического обслуживания",
    "вид технического обслуживания, ремонта",
    "(вид технического обслуживания, ремонта)",
)


def extract_ktp_number(doc: Document, filename: str) -> str:
    # 1. paragraphs
    for p in doc.paragraphs:
        m = KTP_NUM_RE.search(p.text)
        if m:
            return clean(m.group(0)).replace(" ", "")
    # 2. all table cells
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                m = KTP_NUM_RE.search(cell.text)
                if m:
                    return clean(m.group(0)).replace(" ", "")
    # 3. filename
    m = KTP_NUM_RE.search(filename)
    if m:
        return clean(m.group(0)).replace(" ", "")
    return "НЕИЗВЕСТНО"


def extract_work_type(doc: Document) -> str:
    """Take the middle cell of the header table that mentions вид работ."""
    if not doc.tables:
        return "НЕИЗВЕСТНО"
    header = doc.tables[0]
    for row in header.rows:
        if len(row.cells) < 2:
            continue
        mid = clean(row.cells[1].text)
        low = mid.lower()
        if "вид технического" in low or low in ("ремонт", "поверка", "то", "тр"):
            # strip the parenthetical label
            mid = re.sub(r"\s*\(вид технического.*$", "", mid, flags=re.I).strip()
            return mid or "НЕИЗВЕСТНО"
        # also catch pure "Поверка", "Ремонт"
        if mid in ("Поверка", "Ремонт", "ТО", "ТР-1", "ТР-2", "ТО-3"):
            return mid
    # fallback: look for common keywords in first table middle column
    for row in header.rows:
        if len(row.cells) < 2:
            continue
        mid = clean(row.cells[1].text)
        if any(k in mid.lower() for k in ("то-", "тр-", "поверка", "ремонт", "обслуживание")):
            mid = re.sub(r"\s*\(вид технического.*$", "", mid, flags=re.I).strip()
            return mid
    return "НЕИЗВЕСТНО"


def find_equipment_column_index(table) -> int | None:
    """Return the column index that contains the equipment header."""
    for row in table.rows[:4]:
        seen = {}
        for idx, cell in enumerate(row.cells):
            txt = clean(cell.text)
            if "Оборудование" in txt or "инструмент, запасные" in txt.lower():
                # because of merged cells the same text may repeat;
                # take the first occurrence of this unique text
                if txt not in seen:
                    seen[txt] = idx
        if seen:
            # pick the one that starts with Оборудование
            for k, v in seen.items():
                if k.startswith("Оборудование") or "Оборудование" in k:
                    return v
            return next(iter(seen.values()))
    return None


def find_operation_name_column(table) -> int | None:
    for row in table.rows[:4]:
        for idx, cell in enumerate(row.cells):
            txt = clean(cell.text)
            if "Наименование технологической операции" in txt:
                return idx
    return None


def collect_equipment(doc: Document) -> tuple[list[str], list[str]]:
    """
    Returns (unique_equipment_items, operation_names_for_context).
    """
    equipment: list[str] = []
    ops: list[str] = []
    seen_eq: set[str] = set()

    for table in doc.tables:
        if len(table.rows) < 3:
            continue
        eq_col = find_equipment_column_index(table)
        if eq_col is None:
            continue
        op_col = find_operation_name_column(table)

        for row in table.rows:
            cells = row.cells
            if eq_col >= len(cells):
                continue
            eq_text = clean(cells[eq_col].text)
            if not eq_text or eq_text.startswith("Оборудование") or eq_text == "5":
                continue
            # skip section headers that fill the whole row
            if all(clean(c.text) == eq_text for c in cells[: min(4, len(cells))]):
                continue
            if eq_text not in seen_eq and len(eq_text) > 2:
                seen_eq.add(eq_text)
                equipment.append(eq_text)
            if op_col is not None and op_col < len(cells):
                op = clean(cells[op_col].text)
                if op and op not in ("2", "Наименование технологической операции") and len(op) > 3:
                    ops.append(op)
        # we found the main table – usually enough
        if equipment:
            break
    return equipment, ops


def guess_purpose(equipment: list[str], ops: list[str], work_type: str) -> str:
    """Very short purpose summary based on work type and typical items."""
    wt = work_type.lower()
    eq_joined = " ".join(equipment).lower()
    if "поверка" in wt or "метрологич" in wt:
        return "Средства измерений и эталоны для метрологического контроля (поверки)"
    if any(k in wt for k in ("то-", "то ", "обслуживание", "тр-1", "тр-2", "тр-3")):
        return "Инструмент, СИ, материалы и защитные средства для ТО/ТР"
    if "ремонт" in wt:
        return "Инструмент, паяльное оборудование, материалы и ЗИП для ремонта"
    # fallback from content
    if "калибратор" in eq_joined or "метран" in eq_joined:
        return "Эталонное оборудование для поверки давления / электрических величин"
    if "паяльн" in eq_joined or "припой" in eq_joined:
        return "Паяльное и слесарное оборудование для ремонта электронных узлов"
    return "Оборудование и материалы согласно технологическим операциям КТП"


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def process_file(path: Path, tmp_dir: Path | None = None) -> dict:
    path = Path(path)
    work_path = path

    if path.suffix.lower() == ".doc":
        tmp = tmp_dir or Path(tempfile.mkdtemp(prefix="ktp_"))
        work_path = convert_doc_to_docx(path, tmp)

    doc = Document(str(work_path))
    ktp_num = extract_ktp_number(doc, path.name)
    work_type = extract_work_type(doc)
    equipment, ops = collect_equipment(doc)
    purpose = guess_purpose(equipment, ops, work_type)

    eq_str = "; ".join(equipment) if equipment else "—"

    return {
        "№ КТП": ktp_num,
        "Оборудование, инструмент, запасные части, материалы": eq_str,
        "Вид выполняемых работ": work_type,
        "Назначение оборудования": purpose,
        "_source": path.name,
        "_eq_count": len(equipment),
    }


def process_paths(paths: Iterable[Path], out: Path) -> pd.DataFrame:
    rows = []
    with tempfile.TemporaryDirectory(prefix="ktp_") as tmp:
        tmp_path = Path(tmp)
        for p in paths:
            try:
                row = process_file(p, tmp_path)
                rows.append(row)
                print(f"OK  {p.name}  ->  {row['№ КТП']}  ({row['_eq_count']} items)")
            except Exception as e:
                print(f"ERR {p.name}: {e}", file=sys.stderr)
                rows.append({
                    "№ КТП": "ОШИБКА",
                    "Оборудование, инструмент, запасные части, материалы": str(e),
                    "Вид выполняемых работ": "",
                    "Назначение оборудования": "",
                    "_source": p.name,
                    "_eq_count": 0,
                })

    df = pd.DataFrame(rows)
    # drop internal cols for output
    out_cols = [
        "№ КТП",
        "Оборудование, инструмент, запасные части, материалы",
        "Вид выполняемых работ",
        "Назначение оборудования",
    ]
    df_out = df[out_cols]
    if out.suffix.lower() in (".xlsx", ".xls"):
        df_out.to_excel(out, index=False)
    else:
        df_out.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"\nSaved: {out}  ({len(df_out)} rows)")
    return df


def main():
    parser = argparse.ArgumentParser(
        description="Extract equipment summary from KTP documents (one row per file)."
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        type=Path,
        help="KTP files (.doc / .docx) or directories",
    )
    parser.add_argument(
        "-o", "--output",
        type=Path,
        default=Path("ktp_summary.xlsx"),
        help="Output Excel/CSV file (default: ktp_summary.xlsx)",
    )
    args = parser.parse_args()

    files: list[Path] = []
    for p in args.inputs:
        if p.is_dir():
            files.extend(sorted(p.glob("*.doc*")))
        elif p.is_file():
            files.append(p)
        else:
            print(f"Skip (not found): {p}", file=sys.stderr)

    if not files:
        print("No input files.", file=sys.stderr)
        sys.exit(1)

    process_paths(files, args.output)


if __name__ == "__main__":
    main()
