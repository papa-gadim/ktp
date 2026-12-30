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


def split_equipment_items(raw: str) -> list[str]:
    """Split a cell that lists several items into separate items."""
    parts = re.split(r"[;]", raw)
    items: list[str] = []
    # words that usually start a new tool after a comma
    start_words = (
        r"набор|отвертка|мультиметр|секундомер|паяльн|припой|канифоль|лак|"
        r"кусачки|смазка|лента|ветошь|пломб|проволока|шлифовальн|спирт|бензин|"
        r"линейка|груз|журнал|страховочн|техническ|устройств|калибратор|"
        r"модуль|источник|генератор|бинокулярн|метчик|термоусад|изоляцион|"
        r"эмаль|мыльн|кисточка|шариков|клей|пэвм|вольтметр|барометр|гигрометр|"
        r"обтирочн"
    )
    split_re = re.compile(
        rf",\s*(?=([А-ЯA-Z*«]|({start_words})\b))",
        re.IGNORECASE,
    )
    for part in parts:
        part = clean(part)
        if not part:
            continue
        sub = split_re.split(part)
        # split() with capturing groups inserts the groups; filter empties
        for s in sub:
            if s is None:
                continue
            s = clean(s)
            if s and not re.fullmatch(start_words, s, re.I):
                items.append(s)
    return items


def normalize_item(item: str) -> str:
    """Normalize a single equipment/tool name for deduplication."""
    s = clean(item)
    # drop leading markers
    s = re.sub(r"^\*+\s*", "", s)
    # remove "или аналогичный/ая/ое/ые ..." and similar
    s = re.sub(
        r"\s*или\s+аналогичн\w*(\s+[\w./\-]+)*",
        "",
        s,
        flags=re.IGNORECASE,
    )
    s = re.sub(r"\s*или\s+аналог\w*", "", s, flags=re.IGNORECASE)
    # collapse spaces around hyphens/GOST
    s = re.sub(r"\s*([-/])\s*", r"\1", s)
    s = re.sub(r"\s+", " ", s).strip(" ,;.-")
    # remove leftover "или салфетка / спиртосодержащий аналог"
    s = re.sub(r"\s*или\s+салфетка.*$", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*или\s+спиртосодерж.*$", "", s, flags=re.IGNORECASE)
    # fix broken hyphenation from source docs (ректификован-ный -> ректификованный)
    # only letter-hyphen-letter, keep digits and model numbers intact
    s = re.sub(r"(?<=[А-Яа-яA-Za-z])-(?=[А-Яа-яA-Za-z])", "", s)
    # unify GOST spacing
    s = re.sub(r"ГОСТ\s*", "ГОСТ ", s)
    s = re.sub(r"ТУ\s*", "ТУ ", s)
    s = re.sub(r"\s+", " ", s).strip(" ,;.-")
    # unify common abbreviations case
    replacements = [
        (r"^отвертка\b", "Отвертка"),
        (r"^набор\b", "Набор"),
        (r"^мультиметр\b", "Мультиметр"),
        (r"^секундомер\b", "Секундомер"),
        (r"^паяльная\b", "Паяльная"),
        (r"^припой\b", "Припой"),
        (r"^канифоль\b", "Канифоль"),
        (r"^лак\b", "Лак"),
        (r"^кусачки\b", "Кусачки"),
        (r"^источник\b", "Источник"),
        (r"^генератор\b", "Генератор"),
    ]
    for pat, rep in replacements:
        s = re.sub(pat, rep, s, flags=re.IGNORECASE)
    # capitalize first letter
    if s and s[0].islower():
        s = s[0].upper() + s[1:]
    # restore common model hyphens that letter-letter rule removed
    s = s.replace("ПККЛУБУ", "ПК-КЛУБ-У")
    s = s.replace("СТОР1М", "СТОР-1М")
    s = s.replace("СТОР1МК", "СТОР-1МК")
    s = re.sub(r"ТУ\s*-\s*", "ТУ ", s)
    s = re.sub(r"ГОСТ\s*-\s*", "ГОСТ ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _find_soffice() -> str | None:
    """Locate LibreOffice/soffice binary if present."""
    import shutil
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(candidate).is_file():
            return candidate
    return None


def _convert_doc_via_word(src: Path, dest: Path) -> None:
    """Convert .doc -> .docx using installed Microsoft Word (Windows COM)."""
    try:
        import win32com.client  # type: ignore
        import pythoncom  # type: ignore
    except ImportError as e:
        raise RuntimeError("pywin32 not available") from e

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        # 16 = wdFormatXMLDocument (.docx)
        doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
        try:
            dest.parent.mkdir(parents=True, exist_ok=True)
            if dest.exists():
                dest.unlink()
            doc.SaveAs2(str(dest.resolve()), FileFormat=16)
        finally:
            doc.Close(False)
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


def _convert_doc_via_soffice(src: Path, dest_dir: Path) -> Path:
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice not found")
    dest_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice,
        "--headless",
        "--convert-to", "docx",
        "--outdir", str(dest_dir),
        str(src),
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")
    candidates = list(dest_dir.glob(src.stem + "*.docx"))
    if not candidates:
        candidates = list(dest_dir.glob("*.docx"))
    if not candidates:
        raise RuntimeError(f"No .docx produced from {src}")
    return candidates[0]


def convert_doc_to_docx(src: Path, dest_dir: Path) -> Path:
    """
    Convert legacy .doc to .docx.
    Prefer Microsoft Word on Windows (already installed for most users),
    fall back to LibreOffice if available.
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / (src.stem + ".docx")

    errors: list[str] = []

    # 1) Microsoft Word COM (Windows)
    if sys.platform == "win32":
        try:
            _convert_doc_via_word(src, dest)
            if dest.is_file():
                return dest
            errors.append("Word COM: file not created")
        except Exception as e:
            errors.append(f"Word: {e}")

    # 2) LibreOffice
    try:
        return _convert_doc_via_soffice(src, dest_dir)
    except Exception as e:
        errors.append(f"LibreOffice: {e}")

    raise RuntimeError(
        "Не удалось открыть .doc. "
        "Нужен Microsoft Word или LibreOffice, либо сохраните КТП как .docx. "
        f"Детали: {'; '.join(errors)}"
    )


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
    Returns (unique normalized equipment items, operation names for context).
    """
    equipment: list[str] = []
    ops: list[str] = []
    seen_eq: set[str] = set()
    seen_key: set[str] = set()  # lowercased key for fuzzy dedupe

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

            for raw_item in split_equipment_items(eq_text):
                item = normalize_item(raw_item)
                if len(item) < 3:
                    continue
                key = item.lower()
                # core key: strip ГОСТ/ТУ codes for fuzzy match
                core = re.sub(r"(гост|ту)\s*[\w.\-/]+", "", key)
                core = re.sub(r"\s+", " ", core).strip()
                if key in seen_key or (core and core in {re.sub(r"(гост|ту)\s*[\w.\-/]+", "", sk).strip() for sk in seen_key}):
                    # prefer longer / more complete form
                    replaced = False
                    for existing in list(equipment):
                        ek = existing.lower()
                        ec = re.sub(r"(гост|ту)\s*[\w.\-/]+", "", ek)
                        ec = re.sub(r"\s+", " ", ec).strip()
                        if key == ek or (core and core == ec) or key in ek or ek in key:
                            if len(item) > len(existing):
                                equipment.remove(existing)
                                seen_key.discard(ek)
                                replaced = True
                                break
                            else:
                                item = None
                                break
                    if item is None:
                        continue
                    if not replaced and key in seen_key:
                        continue
                seen_key.add(key)
                seen_eq.add(item)
                equipment.append(item)

            if op_col is not None and op_col < len(cells):
                op = clean(cells[op_col].text)
                if op and op not in ("2", "Наименование технологической операции") and len(op) > 3:
                    ops.append(op)
        if equipment:
            break

    # stable sort by name
    equipment.sort(key=lambda x: x.lower())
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


def collect_ktp_files(paths, recursive=True):
    """Find all .doc / .docx KTP files. Directories are scanned (optionally recursive)."""
    files = []
    seen = set()
    for p in paths:
        p = Path(p).resolve()
        if not p.exists():
            print(f"Skip (not found): {p}", file=sys.stderr)
            continue
        if p.is_file():
            if p.suffix.lower() in (".doc", ".docx") and p not in seen:
                files.append(p)
                seen.add(p)
            continue
        pattern = "**/*" if recursive else "*"
        for f in sorted(p.glob(pattern)):
            if not f.is_file():
                continue
            if f.suffix.lower() not in (".doc", ".docx"):
                continue
            name = f.name
            if name.startswith("~$") or name.startswith(".~"):
                continue
            rp = f.resolve()
            if rp not in seen:
                files.append(rp)
                seen.add(rp)
    return files


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Extract equipment summary from KTP documents (one row per file). "
            "Without arguments processes the current folder recursively."
        )
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        type=Path,
        default=None,
        help="KTP files (.doc / .docx) or directories (default: current directory)",
    )
    parser.add_argument(
        "-o", "--output",
        type=Path,
        default=Path("ktp_summary.xlsx"),
        help="Output Excel/CSV file (default: ktp_summary.xlsx)",
    )
    parser.add_argument(
        "--no-recursive",
        action="store_true",
        help="Do not scan subfolders (only top-level of given directories)",
    )
    args = parser.parse_args()

    inputs = args.inputs if args.inputs else [Path(".")]
    files = collect_ktp_files(inputs, recursive=not args.no_recursive)

    if not files:
        print("No KTP files (.doc / .docx) found.", file=sys.stderr)
        sys.exit(1)

    print(f"Found {len(files)} file(s). Processing...")
    process_paths(files, args.output)


if __name__ == "__main__":
    main()
