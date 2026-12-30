#!/usr/bin/env python3
"""
Extract data from KTP (карта технологического процесса) documents.

One KTP file -> one row:
  цех | наименование работы | объект | вид ТО/ремонта | ед.изм. | оборудование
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

# Labels in parentheses under header values (RZD KTP form)
HEADER_LABEL_MAP = [
    # field_key, list of substrings that identify the footnote label
    (
        "workshop",
        (
            "наименование цеха",
            "отделения, участка",
            "наименование цеха, отделения",
        ),
    ),
    (
        "work_name",
        (
            "наименование работы",
            "производственного процесса",
            "наименование работы, производственного",
        ),
    ),
    (
        "object",
        (
            "серия подвижного состава",
            "обслуживаемый объект",
            "серия подвижного состава, обслуживаемый",
        ),
    ),
    (
        "work_type",
        (
            "вид технического обслуживания, ремонта",
            "вид технического обслуживания",
            "(вид технического",
        ),
    ),
    (
        "unit",
        (
            "единица измерения",
        ),
    ),
]

# Text that must never appear as an equipment item
EQUIPMENT_NOISE = (
    "оборудование, инструмент, запасные части, материалы",
    "оборудование, инструмент",
    "запасные части, материалы",
    "наименование технологической операции",
    "содержание операции",
    "технические требования",
    "код",
    "норма времени",
    "разряд",
)


def extract_ktp_number(doc: Document, filename: str) -> str:
    for p in doc.paragraphs:
        m = KTP_NUM_RE.search(p.text)
        if m:
            return clean(m.group(0)).replace(" ", "")
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                m = KTP_NUM_RE.search(cell.text)
                if m:
                    return clean(m.group(0)).replace(" ", "")
    m = KTP_NUM_RE.search(filename)
    if m:
        return clean(m.group(0)).replace(" ", "")
    return "НЕИЗВЕСТНО"


def _strip_header_label(text: str) -> str:
    """Remove trailing parenthetical footnote label from a header cell."""
    # cut at first "(" that looks like a form footnote
    s = clean(text)
    # multi-line: value on first lines, (label) on last
    # drop any parenthetical block that contains known label words
    s = re.sub(
        r"\s*\([^)]*(?:наименование|серия|вид технического|единица измерения|"
        r"производственного|обслуживаемый|отделения|участка)[^)]*\)\s*",
        " ",
        s,
        flags=re.IGNORECASE,
    )
    s = re.sub(r"\s+", " ", s).strip(" \t\n\r,;.")
    return s


def _match_header_field(text: str) -> str | None:
    """Return field key if cell text contains a known header footnote label."""
    low = text.lower()
    for key, markers in HEADER_LABEL_MAP:
        if any(m in low for m in markers):
            return key
    return None


def extract_header_fields(doc: Document) -> dict[str, str]:
    """
    Extract the five header values from the KTP title block.
    Value = text above the parenthetical label (or same cell without the label).
    """
    result = {
        "workshop": "",
        "work_name": "",
        "object": "",
        "work_type": "",
        "unit": "",
    }

    def consider(raw: str) -> None:
        key = _match_header_field(raw)
        if not key:
            return
        if result[key]:
            return  # keep first match
        value = _strip_header_label(raw)
        if value:
            result[key] = value

    # 1) paragraphs (sometimes header is outside tables)
    for p in doc.paragraphs[:40]:
        consider(p.text)

    # 2) tables — walk all cells of the first few tables
    for table in doc.tables[:5]:
        for row in table.rows:
            for cell in row.cells:
                consider(cell.text)

    for k, v in result.items():
        if not v:
            result[k] = "НЕИЗВЕСТНО"
    return result


def find_equipment_column_index(table) -> int | None:
    """Return the column index that contains the equipment header."""
    for row in table.rows[:6]:
        seen: dict[str, int] = {}
        for idx, cell in enumerate(row.cells):
            txt = clean(cell.text)
            low = txt.lower()
            if "оборудование" in low or "инструмент, запасные" in low:
                if txt not in seen:
                    seen[txt] = idx
        if seen:
            for k, v in seen.items():
                if "оборудование" in k.lower():
                    return v
            return next(iter(seen.values()))
    return None


def find_operation_name_column(table) -> int | None:
    for row in table.rows[:6]:
        for idx, cell in enumerate(row.cells):
            txt = clean(cell.text)
            if "Наименование технологической операции" in txt:
                return idx
    return None


def _is_equipment_noise(text: str) -> bool:
    t = clean(text).lower()
    if not t or len(t) < 3:
        return True
    if t.isdigit():
        return True
    if t in ("—", "-", "–"):
        return True
    for noise in EQUIPMENT_NOISE:
        if t == noise or t.startswith(noise):
            return True
    # pure header remnants
    if "оборудование" in t and "инструмент" in t:
        return True
    if t.startswith("оборудование"):
        return True
    return False


def collect_equipment(doc: Document) -> tuple[list[str], list[str]]:
    """
    Returns (unique normalized equipment items, operation names for context).
    """
    equipment: list[str] = []
    ops: list[str] = []
    seen_key: set[str] = set()

    def core_key(s: str) -> str:
        k = s.lower()
        k = re.sub(r"(гост|ту)\s*[\w.\-/]+", "", k)
        return re.sub(r"\s+", " ", k).strip()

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
            if _is_equipment_noise(eq_text):
                continue
            # skip section headers that fill the whole row
            if all(clean(c.text) == eq_text for c in cells[: min(4, len(cells))]):
                continue

            for raw_item in split_equipment_items(eq_text):
                item = normalize_item(raw_item)
                if _is_equipment_noise(item) or len(item) < 3:
                    continue
                key = item.lower()
                core = core_key(item)

                # fuzzy dedupe against already collected
                duplicate = False
                for existing in list(equipment):
                    ek = existing.lower()
                    ec = core_key(existing)
                    same = (
                        key == ek
                        or (core and core == ec)
                        or (len(key) > 8 and key in ek)
                        or (len(ek) > 8 and ek in key)
                    )
                    if not same:
                        continue
                    if len(item) > len(existing):
                        equipment.remove(existing)
                        seen_key.discard(ek)
                        break
                    else:
                        duplicate = True
                        break
                if duplicate or key in seen_key:
                    continue
                seen_key.add(key)
                equipment.append(item)

            if op_col is not None and op_col < len(cells):
                op = clean(cells[op_col].text)
                if (
                    op
                    and op not in ("2", "Наименование технологической операции")
                    and len(op) > 3
                ):
                    ops.append(op)
        if equipment:
            break

    equipment.sort(key=lambda x: x.lower())
    return equipment, ops


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

OUT_COLS = [
    "Наименование цеха, отделения, участка",
    "Наименование работы, производственного процесса",
    "Серия подвижного состава, обслуживаемый объект",
    "Вид технического обслуживания, ремонта",
    "Единица измерения",
    "Оборудование, инструмент, запасные части, материалы",
]


def process_file(path: Path, tmp_dir: Path | None = None) -> dict:
    path = Path(path)
    work_path = path

    if path.suffix.lower() == ".doc":
        tmp = tmp_dir or Path(tempfile.mkdtemp(prefix="ktp_"))
        work_path = convert_doc_to_docx(path, tmp)

    doc = Document(str(work_path))
    ktp_num = extract_ktp_number(doc, path.name)
    header = extract_header_fields(doc)
    equipment, _ops = collect_equipment(doc)
    eq_str = "; ".join(equipment) if equipment else "—"

    return {
        "Наименование цеха, отделения, участка": header["workshop"],
        "Наименование работы, производственного процесса": header["work_name"],
        "Серия подвижного состава, обслуживаемый объект": header["object"],
        "Вид технического обслуживания, ремонта": header["work_type"],
        "Единица измерения": header["unit"],
        "Оборудование, инструмент, запасные части, материалы": eq_str,
        "_source": path.name,
        "_ktp_num": ktp_num,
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
                label = row.get("_ktp_num") or row.get(
                    "Наименование работы, производственного процесса", "?"
                )
                print(f"OK  {p.name}  ->  {label}  ({row['_eq_count']} items)")
            except Exception as e:
                print(f"ERR {p.name}: {e}", file=sys.stderr)
                err = {c: "" for c in OUT_COLS}
                err["Наименование цеха, отделения, участка"] = "ОШИБКА"
                err["Оборудование, инструмент, запасные части, материалы"] = str(e)
                err["_source"] = p.name
                err["_ktp_num"] = ""
                err["_eq_count"] = 0
                rows.append(err)

    df = pd.DataFrame(rows)
    df_out = df[OUT_COLS]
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
