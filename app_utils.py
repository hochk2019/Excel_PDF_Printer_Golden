import os
import fnmatch
import datetime as dt

EXCEL_EXTS = ('.xlsx', '.xls', '.xlsm')
WORD_EXTS = ('.doc', '.docx')
PDF_EXTS = ('.pdf',)


def parse_date(value: str):
    value = (value or "").strip()
    if not value:
        return None
    try:
        return dt.datetime.strptime(value, "%Y-%m-%d").date()
    except Exception:
        return None


def pages_to_ranges(pages):
    """Convert positive page numbers into sorted contiguous (start, end) ranges."""
    ordered = sorted({int(p) for p in pages if int(p) > 0})
    if not ordered:
        return []
    ranges = []
    start = prev = ordered[0]
    for x in ordered[1:]:
        if x == prev + 1:
            prev = x
        else:
            ranges.append((start, prev))
            start = prev = x
    ranges.append((start, prev))
    return ranges


def parse_pagespec(spec: str):
    pages = set()
    spec = (spec or "1").replace(" ", "")
    if not spec:
        return [1], [(1, 1)]
    for part in spec.split(","):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            if a.isdigit() and b.isdigit():
                a = int(a)
                b = int(b)
                if 1 <= a <= b:
                    for x in range(a, b + 1):
                        pages.add(x)
        else:
            if part.isdigit() and int(part) >= 1:
                pages.add(int(part))
    if not pages:
        pages = {1}
    sorted_pages = sorted(pages)
    return sorted_pages, pages_to_ranges(sorted_pages)


def resolve_pagespec(spec: str, total_pages=None):
    """Resolve explicit page specs or keywords (all, odd, even) against total_pages."""
    raw = (spec or "1").strip().lower()
    if raw in ("all", "*", "tat ca", "tất cả"):
        if total_pages is not None and total_pages > 0:
            pages = list(range(1, total_pages + 1))
            return pages, [(1, total_pages)], "all"
        return None, None, "all"
    if raw in ("odd", "le", "lẻ"):
        if total_pages is not None and total_pages > 0:
            pages = [p for p in range(1, total_pages + 1) if p % 2 == 1]
            return pages, pages_to_ranges(pages), "odd"
        return None, None, "odd"
    if raw in ("even", "chan", "chẵn"):
        if total_pages is not None and total_pages > 0:
            pages = [p for p in range(1, total_pages + 1) if p % 2 == 0]
            return pages, pages_to_ranges(pages), "even"
        return None, None, "even"
    pages, ranges = parse_pagespec(spec)
    return pages, ranges, "explicit"


def within_date(path, date_from, date_to):
    if not (date_from or date_to):
        return True
    try:
        m = dt.date.fromtimestamp(os.path.getmtime(path))
    except Exception:
        return False
    if date_from and m < date_from:
        return False
    if date_to and m > date_to:
        return False
    return True


def matches_pattern(name: str, patterns: str) -> bool:
    """Match filename against semicolon-separated keywords or wildcards (case-insensitive)."""
    if not patterns or not patterns.strip():
        return True
    pats = [p.strip() for p in patterns.split(";") if p.strip()]
    if not pats:
        return True
    low_name = name.lower()
    for pat in pats:
        low_pat = pat.lower()
        if any(ch in low_pat for ch in ("*", "?", "[")):
            if fnmatch.fnmatchcase(low_name, low_pat):
                return True
        elif low_pat in low_name:
            return True
    return False


def gather_files(folders, recursive, patterns, use_excel, use_word, use_pdf, dfrom, dto, extra_files=None):
    exts = []
    if use_excel:
        exts += list(EXCEL_EXTS)
    if use_word:
        exts += list(WORD_EXTS)
    if use_pdf:
        exts += list(PDF_EXTS)
    if not exts:
        return []

    def match(name):
        low = name.lower()
        if low.startswith("~$") or low.endswith(".tmp"):
            return False
        if not any(low.endswith(e) for e in exts):
            return False
        return matches_pattern(name, patterns)

    files = []
    seen = set()

    def try_add(path):
        norm = os.path.normcase(os.path.abspath(path))
        if norm in seen:
            return
        if within_date(path, dfrom, dto):
            seen.add(norm)
            files.append(path)

    for base in folders or []:
        if not os.path.isdir(base):
            continue
        it = os.walk(base) if recursive else [(base, [], os.listdir(base))]
        for root, _, names in it:
            for name in names:
                if match(name):
                    try_add(os.path.join(root, name))

    for path in extra_files or []:
        if os.path.isfile(path) and match(os.path.basename(path)):
            try_add(path)

    return files


def get_file_type_label(path: str) -> str:
    """Return human-friendly file category label for display."""
    ext = os.path.splitext(path)[1].lower()
    if ext in EXCEL_EXTS:
        return "Excel"
    if ext in WORD_EXTS:
        return "Word"
    if ext in PDF_EXTS:
        return "PDF"
    return "Other"


def format_mtime(path: str) -> str:
    """Safely format file modification timestamp as YYYY-MM-DD HH:MM."""
    try:
        ts = os.path.getmtime(path)
        return dt.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M")
    except Exception:
        return ""


def make_pdf_name(out_dir, in_path, suffix):
    base = os.path.splitext(os.path.basename(in_path))[0]
    safe = "".join(ch for ch in base if ch not in '\\/:*?"<>|')
    return os.path.join(out_dir, f"{safe}_{suffix}.pdf")
