#!/usr/bin/env python3
"""Turn a folder of messy CSV, Excel and text-PDF files into one clean CSV.

    python3 clean.py samples --rules rules.json --out out

Writes to --out:
    clean.csv     rows that passed every rule, in one schema
    rejects.csv   every other row: source file, row number, reason, original values
    report.json   counts per file and per reason

No row is dropped silently: if rows read != rows clean + rows rejected, the run
fails with exit code 1 and writes no files.
"""
import argparse
import csv
import io
import json
import re
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path


class Bad(ValueError):
    """A value that cannot be converted without guessing."""


# ---------------------------------------------------------------- reading
def read_csv(path):
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252")
    head = text.splitlines()[0] if text.strip() else ""
    sep = max(";,\t|", key=head.count)
    yield from enumerate(csv.reader(io.StringIO(text), delimiter=sep), 1)


def read_xlsx(path):
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        yield from enumerate(book.worksheets[0].iter_rows(values_only=True), 1)
    finally:
        book.close()


def read_pdf(path):
    import pdfplumber
    n = 0
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                for row in table:
                    n += 1
                    yield n, row
    if n == 0:
        raise Bad("no table found (a scanned PDF needs OCR, which this tool does not do)")


READERS = {".csv": read_csv, ".xlsx": read_xlsx, ".pdf": read_pdf}


# ------------------------------------------------------------- converting
def to_text(value):
    return re.sub(r"\s+", " ", str(value)).strip()


def to_number(value):
    """Accepts 1234.5, 1,234.50, 1.234,50 and 12,5. Refuses '1,234': it is ambiguous."""
    if isinstance(value, bool):
        raise Bad("not a number")
    if isinstance(value, (int, float)):
        return format(Decimal(str(value)), "f")
    s = re.sub(r"[\s\u00a0€$£]", "", str(value))
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+\.\d+|-?\d{1,3}(,\d{3}){2,}", s):
        s = s.replace(",", "")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+,\d+|-?\d{1,3}(\.\d{3}){2,}", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}[.,]\d{3}", s) and not re.match(r"-?0[.,]", s):
        raise Bad("ambiguous number (thousands or decimals?)")
    elif re.fullmatch(r"-?\d+,\d+", s):
        s = s.replace(",", ".")
    try:
        number = Decimal(s)
    except InvalidOperation:
        raise Bad("not a number")
    if not number.is_finite():
        raise Bad("not a number")
    return format(number, "f")


def to_date(value, formats):
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    for f in formats:
        try:
            return datetime.strptime(to_text(value), f).date().isoformat()
        except ValueError:
            pass
    raise Bad("not a date in the agreed formats")


def convert(value, spec):
    kind = spec.get("type", "text")
    if kind == "number":
        out = to_number(value)
        if "min" in spec and Decimal(out) < Decimal(str(spec["min"])):
            raise Bad(f"below minimum {spec['min']}")
        return out
    if kind == "date":
        return to_date(value, spec["formats"])
    out = to_text(value)
    if spec.get("case") == "lower":
        out = out.lower()
    if "pattern" in spec and not re.fullmatch(spec["pattern"], out):
        raise Bad("does not match the expected pattern")
    return out


# --------------------------------------------------------------- pipeline
def norm(header):
    return to_text("" if header is None else header).lower()


def is_blank(value):
    return value is None or to_text(value) == ""


def clean_row(raw, columns):
    record, problems = {}, []
    for name, spec in columns.items():
        value = raw.get(name)
        if is_blank(value):
            record[name] = ""
            if spec.get("required"):
                problems.append(f"{name}: missing")
            continue
        try:
            record[name] = convert(value, spec)
        except Bad as e:
            problems.append(f"{name}: {e}")
    return record, problems


def process(folder, rules):
    columns, key = rules["columns"], rules["dedupe_on"]
    lookup = {norm(a): name for name, spec in columns.items()
              for a in [name, *spec.get("aliases", [])]}
    clean, rejects, files, seen = [], [], {}, {}

    for path in sorted(p for p in Path(folder).iterdir() if p.is_file()):
        reader = READERS.get(path.suffix.lower())
        if path.name.startswith((".", "~$")):
            continue
        if reader is None:
            files[path.name] = {"skipped": f"unsupported type {path.suffix or '(none)'}"}
            continue
        stats = files[path.name] = {"read": 0, "clean": 0, "rejected": 0, "blank_lines": 0}
        header = None
        try:
            for n, row in reader(path):
                if all(is_blank(c) for c in row):
                    stats["blank_lines"] += 1
                    continue
                labels = [lookup.get(norm(c)) for c in row]
                if header is None:
                    header = labels
                    found = [h for h in header if h]
                    missing = [c for c, s in columns.items() if s.get("required") and c not in found]
                    if missing or len(found) != len(set(found)):
                        raise Bad(f"header not understood; missing {missing}, found {found}")
                    stats["ignored_columns"] = [to_text(c) for c, h in zip(row, header)
                                                if h is None and not is_blank(c)]
                    continue
                if labels == header:      # header repeated on a new PDF page
                    stats["repeated_headers"] = stats.get("repeated_headers", 0) + 1
                    continue
                stats["read"] += 1
                raw = {h: v for h, v in zip(header, row) if h}
                record, problems = clean_row(raw, columns)
                if len(row) > len(header) and any(not is_blank(c) for c in row[len(header):]):
                    problems.append("more cells than the header")
                where = f"{path.name}:{n}"
                if not problems:
                    k = tuple(record[c].casefold() for c in key)
                    if k in seen:
                        problems.append(f"duplicate of {seen[k]}")
                    else:
                        seen[k] = where
                if problems:
                    stats["rejected"] += 1
                    rejects.append({"source": path.name, "row": n, "reason": "; ".join(problems),
                                    "original": json.dumps(["" if c is None else str(c) for c in row],
                                                           ensure_ascii=False)})
                else:
                    stats["clean"] += 1
                    clean.append({**record, "source": where})
        except Bad as e:
            raise SystemExit(f"{path.name}: {e}")

    reasons = {}
    for r in rejects:
        for part in r["reason"].split("; "):
            part = re.sub(r"^duplicate of .*", "duplicate", part)
            reasons[part] = reasons.get(part, 0) + 1
    report = {"rows_read": sum(f.get("read", 0) for f in files.values()),
              "rows_clean": len(clean), "rows_rejected": len(rejects),
              "reasons": reasons, "files": files}
    if report["rows_read"] != report["rows_clean"] + report["rows_rejected"]:
        raise SystemExit("counts do not add up; nothing was written")
    return clean, rejects, report


def write_csv(path, fields, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fields)
        w.writeheader()
        w.writerows(rows)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder")
    ap.add_argument("--rules", default="rules.json")
    ap.add_argument("--out", default="out")
    a = ap.parse_args(argv)
    rules = json.loads(Path(a.rules).read_text(encoding="utf-8"))
    clean, rejects, report = process(a.folder, rules)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    write_csv(out / "clean.csv", [*rules["columns"], "source"], clean)
    write_csv(out / "rejects.csv", ["source", "row", "reason", "original"], rejects)
    (out / "report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"{report['rows_read']} rows read = {report['rows_clean']} clean + {report['rows_rejected']} rejected")
    for reason, n in sorted(report["reasons"].items(), key=lambda x: -x[1]):
        print(f"  {n:>3}  {reason}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
