"""Read the existing PO tracker workbook into clean dicts. No Django."""
import re
import openpyxl


def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[\s\xa0,]", "", str(v))
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return None  # malformed, caller flags it


def parse_date(v):
    """Only day/month/year text is trusted. Real Excel dates are ambiguous in this file -> None."""
    if isinstance(v, str):
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", v.strip())
        if m:
            return f"{m[3]}-{int(m[2]):02d}-{int(m[1]):02d}"
    return None


def parse_workbook(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    items, seen, problems = [], {}, []

    def add(d):
        seen[d["number"]] = seen.get(d["number"], 0) + 1
        if seen[d["number"]] > 1:
            d["number"] = f"{d['number']}-DUP{seen[d['number']]}"
            d["note"] = "Duplicate PO number in source sheet"
        items.append(d)

    for r in wb.worksheets[0].iter_rows(min_row=2, values_only=True):
        if not r[2]:
            continue
        cancelled = str(r[5]).strip().lower() == "cancelled"
        used = 0.0 if cancelled else num(r[5])
        if used is None:
            problems.append(f"{r[2]}: unreadable amount used {r[5]!r}")
            used = 0.0
        add(dict(number=str(r[2]).strip(), project=r[1] or "", entity=r[4] or "", vendor="", spend_class="",
                 value=num(r[3]), opening_used=used, status="cancelled" if cancelled else "pending",
                 date=parse_date(r[7]), note="", kaid_figure=None))
    if len(wb.worksheets) > 1:
        for r in wb.worksheets[1].iter_rows(min_row=2, values_only=True):
            if not r[0]:
                continue
            kaid = num(r[8]) if r[8] not in (None, "") else None
            add(dict(number=str(r[0]).strip(), project="Operations PHC-Enugu", entity=r[2] or "",
                     vendor=r[1] or "", spend_class=r[4] or "", value=num(r[5]) or 0.0,
                     opening_used=num(r[6]) or 0.0, status="pending", date=parse_date(r[11]),
                     note=str(r[10]) if r[10] else "", kaid_figure=kaid))
    return items, problems
