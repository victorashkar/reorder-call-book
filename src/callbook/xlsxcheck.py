"""Check the XML inside an .xlsx against rules desktop Excel enforces and LibreOffice does not.

An .xlsx file is a zip of XML parts tied together by relationship files. LibreOffice
opens a package with a missing content type, a dangling relationship or an
unprefixed newer function without complaint; desktop Excel either shows the
"We found a problem with some content" repair prompt or shows #NAME? in the cell.
`package_problems` reads the zip with the standard library only and returns one
plain-English line per problem, grouped as:

- content types: every part has one, every override names a real part, and the
  content type matches the relationship that points at the part;
- relationships: unique ids, every target exists, every r:id used inside a part
  is declared in that part's .rels, every part is reachable from the package root;
- sheets and defined names: Excel's naming rules, scopes, quoting and grid limits;
- data validation: titles and messages within the lengths Excel's dialog accepts;
- formulas: newer functions carry the _xlfn. prefix (and FILTER/SORT also _xlws.),
  older ones do not, every name a formula uses is defined, Excel's length limits;
- pivot caches: the workbook, the pivot table and the cache definition agree on the
  cache id and part, counts match, record indexes point at shared items, and the
  cache source matches the sheet it reads.

It cannot replace opening the file in Excel; docs/EXCEL_CHECKLIST.md lists what
still has to be done by hand.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REL = R_NS + "/"

SML = "application/vnd.openxmlformats-officedocument.spreadsheetml."
# The content type Excel expects for the part at the end of each relationship type.
EXPECTED_CONTENT_TYPE = {
    REL + "officeDocument": SML + "sheet.main+xml",
    REL + "worksheet": SML + "worksheet+xml",
    REL + "styles": SML + "styles+xml",
    REL + "sharedStrings": SML + "sharedStrings+xml",
    REL + "theme": "application/vnd.openxmlformats-officedocument.theme+xml",
    REL + "pivotCacheDefinition": SML + "pivotCacheDefinition+xml",
    REL + "pivotCacheRecords": SML + "pivotCacheRecords+xml",
    REL + "pivotTable": SML + "pivotTable+xml",
    REL + "drawing": "application/vnd.openxmlformats-officedocument.drawing+xml",
    REL + "chart": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    REL + "extended-properties": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties":
        "application/vnd.openxmlformats-package.core-properties+xml",
}

MAX_ROWS = 1_048_576
MAX_COLS = 16_384  # column XFD
MAX_FORMULA_CHARS = 8_192
MAX_LIST_VALIDATION_CHARS = 255
MAX_SHEET_NAME_CHARS = 31
# Data validation message limits in Excel's dialog; longer text makes Excel repair the file.
MAX_VALIDATION_TEXT = {"promptTitle": 32, "errorTitle": 32, "prompt": 255, "error": 225}
MAX_NAME_CHARS = 255

# Functions added to Excel after the 2007 file format. Excel stores them with the
# _xlfn. prefix; written without it, desktop Excel shows #NAME? in the cell.
# FILTER and SORT also carry _xlws. (stored as _xlfn._xlws.FILTER).
NEEDS_XLFN = frozenset("""
AGGREGATE ARABIC ARRAYTOTEXT BASE BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.INV CHISQ.TEST CHOOSECOLS CHOOSEROWS CONCAT
CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S DAYS DECIMAL DROP ENCODEURL EXPAND
EXPON.DIST F.DIST F.INV F.TEST FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS
FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV HSTACK IFNA IFS IMAGE ISFORMULA
ISOMITTED ISOWEEKNUM LAMBDA LET MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL NETWORKDAYS.INTL
NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
PERCENTRANK.EXC PERCENTRANK.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG
RANK.EQ REDUCE RRI SCAN SEQUENCE SHEET SHEETS SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.INV
T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE
VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR
""".split())
NEEDS_XLWS = frozenset({"FILTER", "SORT"})

# Functions that are in the Excel 2007 file format and must NOT carry a prefix.
# A function in neither list fails the check until someone looks it up and adds it.
NO_PREFIX = frozenset("""
ABS AND AVERAGE AVERAGEIF AVERAGEIFS CHOOSE COLUMN COLUMNS CONCATENATE COUNT COUNTA
COUNTBLANK COUNTIF COUNTIFS DATE DATEDIF DAY EDATE EOMONTH GETPIVOTDATA HLOOKUP IF IFERROR
INDEX INDIRECT INT ISBLANK ISERROR ISNA ISNUMBER ISTEXT LARGE LEFT LEN LOWER MATCH MAX MEDIAN
MID MIN MONTH NETWORKDAYS NOT NOW OFFSET OR RANK RIGHT ROUND ROUNDDOWN ROUNDUP ROW ROWS SMALL
SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT TEXT TODAY TRIM UPPER VALUE VLOOKUP WEEKDAY YEAR
""".split())

# Built-in names Excel reserves under the _xlnm. prefix.
BUILTIN_NAMES = frozenset({"_FilterDatabase", "Print_Area", "Print_Titles", "Criteria",
                           "Extract", "Consolidate_Area", "Sheet_Title", "Database"})
BUILTIN_SHEET_SCOPED = frozenset({"_FilterDatabase", "Print_Area", "Print_Titles"})

NAME_RE = re.compile(r"[^\W\d][\w.]*|\\[\w.]*")
A1_LIKE_RE = re.compile(r"([A-Za-z]{1,3})(\d+)")
R1C1_LIKE_RE = re.compile(r"[Rr]\d*[Cc]?\d*|[Cc]\d*")
CELL = r"\$?([A-Z]{1,3})\$?(\d+)"
SHEET_REF_RE = re.compile(
    r"(?:'((?:[^']|'')+)'|([^\s'!:,()=+\-*/&^<>\"{}]+))!(" + CELL + r"(?::" + CELL + r")?)")
STRING_RE = re.compile(r'"(?:[^"]|"")*"')
QUOTED_SHEET_RE = re.compile(r"'(?:[^']|'')+'!")
FUNC_RE = re.compile(r"(?<![\w.])([A-Za-z_][\w.]*)\s*\(")
# Cell, column and row references, with or without $, optionally sheet-qualified.
REF_TOKEN_RE = re.compile(
    r"(?<![\w.])(?:(?:[\w.]+!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
    r"|(?:[\w.]+!)?\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|(?:[\w.]+!)?\$?\d+:\$?\d+)(?![\w.(])")
IDENT_RE = re.compile(r"(?<![\w.$\\])([^\W\d][\w.]*|\\[\w.]*)(?![\w.(!])")
SHEET_NAME_FORBIDDEN = set("[]:*?/\\")


def col_number(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


class Package:
    """The parts of an .xlsx zip, with relationships resolved to part names."""

    def __init__(self, path: Path):
        self.zip = zipfile.ZipFile(path)
        self.entries = [i.filename for i in self.zip.infolist()]
        self.names = set(self.entries)

    def xml(self, part: str) -> ET.Element:
        return ET.fromstring(self.zip.read(part))

    @staticmethod
    def rels_part(part: str) -> str:
        folder, name = posixpath.split(part)
        return posixpath.join(folder, "_rels", name + ".rels")

    @staticmethod
    def source_of(rels_part: str) -> str:
        folder, name = posixpath.split(rels_part)
        return posixpath.join(posixpath.dirname(folder), name[: -len(".rels")])

    @staticmethod
    def resolve(source: str, target: str) -> str:
        if target.startswith("/"):
            return target[1:]
        return posixpath.normpath(posixpath.join(posixpath.dirname(source), target))

    def rels(self, part: str) -> list[tuple[str, str, str, bool]]:
        """[(rId, type, target part, external)] declared for a part ('' is the package root)."""
        rp = "_rels/.rels" if part == "" else self.rels_part(part)
        if rp not in self.names:
            return []
        out = []
        for rel in self.xml(rp):
            external = rel.get("TargetMode") == "External"
            target = rel.get("Target", "")
            out.append((rel.get("Id"), rel.get("Type"),
                        target if external else self.resolve(part, target), external))
        return out

    def rel_map(self, part: str) -> dict[str, tuple[str, str]]:
        return {rid: (typ, target) for rid, typ, target, _ in self.rels(part)}


# ---------------------------------------------------------------- content types

def check_content_types(pkg: Package) -> list[str]:
    problems = []
    if "[Content_Types].xml" not in pkg.names:
        return ["[Content_Types].xml is missing"]
    dupes = {n for n in pkg.entries if pkg.entries.count(n) > 1}
    for n in sorted(dupes):
        problems.append(f"zip holds {n} more than once")
    for n in pkg.entries:
        if "\\" in n or n.startswith("/"):
            problems.append(f"zip entry name {n!r} must use forward slashes and no leading slash")

    defaults, overrides = {}, {}
    for el in pkg.xml("[Content_Types].xml"):
        kind = _local(el.tag)
        if kind == "Default":
            ext = el.get("Extension", "").lower()
            if ext in defaults:
                problems.append(f"content types: Default for .{ext} listed twice")
            defaults[ext] = el.get("ContentType")
        elif kind == "Override":
            name = el.get("PartName", "")
            key = name.lower()
            if key in overrides:
                problems.append(f"content types: Override for {name} listed twice")
            overrides[key] = el.get("ContentType")
            if not name.startswith("/") or name[1:] not in pkg.names:
                problems.append(f"content types: Override names {name}, which is not in the zip")

    def content_type(part: str):
        if "/" + part.lower() in overrides:
            return overrides["/" + part.lower()]
        base = posixpath.basename(part)
        return defaults.get(base.rsplit(".", 1)[-1].lower()) if "." in base else None

    for part in pkg.entries:
        if part == "[Content_Types].xml" or part.endswith("/"):
            continue
        if content_type(part) is None:
            problems.append(f"content types: {part} has no content type")

    for source in [""] + sorted(pkg.names):
        for rid, typ, target, external in pkg.rels(source):
            want = EXPECTED_CONTENT_TYPE.get(typ)
            if external or want is None or target not in pkg.names:
                continue
            got = content_type(target)
            if got != want:
                problems.append(f"content types: {target} is {got}, but a "
                                f"{typ.rsplit('/', 1)[-1]} relationship needs {want}")
    return problems


# ---------------------------------------------------------------- relationships

def check_relationships(pkg: Package) -> list[str]:
    problems = []
    for rp in sorted(n for n in pkg.names if n.endswith(".rels")):
        source = "" if rp == "_rels/.rels" else pkg.source_of(rp)
        if source and source not in pkg.names:
            problems.append(f"{rp} belongs to {source}, which is not in the zip")
        ids = [rid for rid, *_ in pkg.rels(source)]
        for rid in sorted({i for i in ids if ids.count(i) > 1}):
            problems.append(f"{rp}: relationship id {rid} used twice")
        for rid, typ, target, external in pkg.rels(source):
            if not external and target not in pkg.names:
                problems.append(f"{rp}: {rid} points at {target}, which is not in the zip")

    roots = [t for _, typ, t, _ in pkg.rels("") if typ == REL + "officeDocument"]
    if len(roots) != 1:
        problems.append(f"_rels/.rels must name exactly one officeDocument, found {roots}")

    # Every r:id (or r:embed, r:pict ...) used inside an XML part must be declared.
    for part in sorted(pkg.names):
        if not part.endswith(".xml") or part == "[Content_Types].xml":
            continue
        declared = pkg.rel_map(part)
        used = set()
        with pkg.zip.open(part) as fh:
            for _, el in ET.iterparse(fh):
                for attr, value in el.attrib.items():
                    if attr.startswith("{" + R_NS + "}"):
                        used.add(value)
                el.clear()
        for rid in sorted(used - set(declared)):
            problems.append(f"{part} uses r:id {rid}, which its .rels file does not declare")

    # Every part should be reachable from the package root.
    seen, todo = set(), [""]
    while todo:
        part = todo.pop()
        for _, _, target, external in pkg.rels(part):
            if not external and target in pkg.names and target not in seen:
                seen.add(target)
                todo.append(target)
    for part in sorted(pkg.names):
        if part == "[Content_Types].xml" or part.endswith(".rels") or part.endswith("/"):
            continue
        if part not in seen:
            problems.append(f"{part} is not reachable through any relationship")
    return problems


# ---------------------------------------------------------------- workbook, sheets, names

def sheets(pkg: Package) -> list[tuple[str, str]]:
    """[(sheet name, worksheet part)] in workbook order."""
    wb = pkg.xml("xl/workbook.xml")
    rels = pkg.rel_map("xl/workbook.xml")
    out = []
    for s in wb.find(f"{{{MAIN}}}sheets"):
        typ, target = rels.get(s.get(f"{{{R_NS}}}id"), (None, None))
        ok = typ == REL + "worksheet" and target in pkg.names
        out.append((s.get("name"), target if ok else None))
    return out


def check_sheets(pkg: Package) -> list[str]:
    problems = []
    wb = pkg.xml("xl/workbook.xml")
    rels = pkg.rel_map("xl/workbook.xml")
    names, ids = [], []
    for s in wb.find(f"{{{MAIN}}}sheets"):
        name = s.get("name", "")
        rid = s.get(f"{{{R_NS}}}id")
        names.append(name.lower())
        ids.append(s.get("sheetId"))
        if rid not in rels or rels[rid][0] != REL + "worksheet":
            problems.append(f"sheet {name!r}: r:id {rid} is not a worksheet relationship")
        if not 1 <= len(name) <= MAX_SHEET_NAME_CHARS:
            problems.append(f"sheet {name!r}: names must be 1 to 31 characters")
        if SHEET_NAME_FORBIDDEN & set(name) or name.startswith("'") or name.endswith("'"):
            problems.append(f"sheet {name!r}: Excel forbids [ ] : * ? / \\ and a leading or trailing '")
        if name.lower() == "history":
            problems.append("sheet name 'History' is reserved by Excel")
    for n in sorted({n for n in names if names.count(n) > 1}):
        problems.append(f"sheet name {n!r} used twice (Excel ignores case)")
    for i in sorted({i for i in ids if ids.count(i) > 1}):
        problems.append(f"sheetId {i} used twice")
    for typ in ("styles", "theme"):
        found = [t for t, _ in rels.values() if t == REL + typ]
        if len(found) != 1:
            problems.append(f"workbook must have one {typ} relationship, has {len(found)}")
    return problems


def _needs_quotes(sheet: str) -> bool:
    return not re.fullmatch(r"[^\W\d][\w.]*", sheet) or bool(A1_LIKE_RE.fullmatch(sheet))


def check_references(text: str, where: str, sheet_names: set[str]) -> list[str]:
    """Sheet-qualified references in a formula or name: sheet exists, quoting, grid limits."""
    problems = []
    if "#REF!" in text:
        problems.append(f"{where}: contains #REF!")
    for m in SHEET_REF_RE.finditer(STRING_RE.sub('""', text)):
        quoted, bare, _, c1, r1, c2, r2 = m.groups()
        sheet = quoted.replace("''", "'") if quoted is not None else bare
        if sheet not in sheet_names:
            problems.append(f"{where}: refers to sheet {sheet!r}, which does not exist")
        elif quoted is None and _needs_quotes(sheet):
            problems.append(f"{where}: sheet name {sheet!r} must be in single quotes")
        cols = [col_number(c) for c in (c1, c2) if c]
        rows = [int(r) for r in (r1, r2) if r]
        if any(not 1 <= c <= MAX_COLS for c in cols) or any(not 1 <= r <= MAX_ROWS for r in rows):
            problems.append(f"{where}: {m.group(3)} is outside Excel's grid")
        if len(cols) == 2 and (cols[0] > cols[1] or rows[0] > rows[1]):
            problems.append(f"{where}: range {m.group(3)} runs backwards")
    return problems


def _name_rule_problems(name: str) -> list[str]:
    if name.startswith("_xlnm."):
        return [] if name[6:] in BUILTIN_NAMES else [f"_xlnm.{name[6:]} is not a built-in name"]
    out = []
    if not NAME_RE.fullmatch(name):
        out.append("must start with a letter, _ or \\ and hold only letters, digits, _ and .")
    if len(name) > MAX_NAME_CHARS:
        out.append("is longer than 255 characters")
    m = A1_LIKE_RE.fullmatch(name)
    if (m and col_number(m.group(1)) <= MAX_COLS and int(m.group(2)) <= MAX_ROWS) \
            or R1C1_LIKE_RE.fullmatch(name):
        out.append("looks like a cell reference")
    if name.upper() in ("TRUE", "FALSE"):
        out.append("is a logical value")
    return out


def defined_names(pkg: Package) -> list[ET.Element]:
    dn = pkg.xml("xl/workbook.xml").find(f"{{{MAIN}}}definedNames")
    return [] if dn is None else list(dn)


def check_defined_names(pkg: Package) -> list[str]:
    problems = []
    sheet_list = sheets(pkg)
    sheet_names = {s for s, _ in sheet_list}
    seen = set()
    for d in defined_names(pkg):
        name, text = d.get("name", ""), d.text or ""
        local = d.get("localSheetId")
        where = f"defined name {name}"
        for p in _name_rule_problems(name):
            problems.append(f"{where}: {p}")
        key = (name.lower(), local)
        if key in seen:
            problems.append(f"{where}: defined twice in the same scope (Excel ignores case)")
        seen.add(key)
        if local is not None and not (local.isdigit() and int(local) < len(sheet_list)):
            problems.append(f"{where}: localSheetId {local} is not a sheet")
        if name.startswith("_xlnm.") and name[6:] in BUILTIN_SHEET_SCOPED and local is None:
            problems.append(f"{where}: must be scoped to a sheet with localSheetId")
        problems += check_references(text, where, sheet_names)
        if name == "_xlnm._FilterDatabase" and local is not None and local.isdigit() \
                and int(local) < len(sheet_list):
            problems += _filter_database_matches(pkg, sheet_list[int(local)], text, where)
    return problems


def _filter_database_matches(pkg, sheet, text, where):
    """Excel keeps the hidden _FilterDatabase name equal to the sheet's autoFilter range."""
    name, part = sheet
    if part is None:
        return []
    auto = None
    with pkg.zip.open(part) as fh:
        for _, el in ET.iterparse(fh):
            if _local(el.tag) == "autoFilter":
                auto = el.get("ref")
                break
    if auto is None:
        return [f"{where}: sheet {name!r} has no autoFilter"]
    m = SHEET_REF_RE.fullmatch(text)
    ref = m.group(3).replace("$", "") if m else None
    return [] if ref == auto else [f"{where}: {text} differs from the autoFilter {auto}"]


# ---------------------------------------------------------------- formulas

def formulas(pkg: Package) -> list[tuple[str, str, str]]:
    """[(where, kind, formula text)] for cells, validations, conditional formats, names, charts."""
    out = []
    for sheet, part in sheets(pkg):
        if part is None:
            continue
        with pkg.zip.open(part) as fh:
            cell = None
            for event, el in ET.iterparse(fh, events=("start", "end")):
                tag = _local(el.tag)
                if event == "start":
                    if tag == "c":
                        cell = el.get("r")
                    continue
                if tag == "f" and el.text:
                    out.append((f"{sheet}!{cell}", "cell", el.text))
                elif tag == "dataValidation":
                    for i, f in enumerate(el):
                        if f.text:
                            out.append((f"{sheet} validation {el.get('sqref')} {_local(f.tag)}",
                                        f"validation-{el.get('type')}-{i}", f.text))
                    el.clear()
                elif tag == "cfRule":
                    for f in el:
                        if _local(f.tag) == "formula" and f.text:
                            out.append((f"{sheet} conditional format", "cf", f.text))
                    el.clear()
                elif tag == "row":
                    el.clear()
    for d in defined_names(pkg):
        out.append((f"defined name {d.get('name')}", "name", d.text or ""))
    for part in sorted(n for n in pkg.names if n.startswith("xl/charts/") and n.endswith(".xml")):
        for f in pkg.xml(part).iter(f"{{{CHART_NS}}}f"):
            out.append((part, "chart", f.text or ""))
    return out


def check_function_prefixes(text: str, where: str) -> list[str]:
    problems = []
    clean = QUOTED_SHEET_RE.sub("S!", STRING_RE.sub('""', text))
    for m in FUNC_RE.finditer(clean):
        token = m.group(1)
        parts = token.split(".")
        prefixes = []
        while parts and parts[0] in ("_xlfn", "_xlws"):
            prefixes.append(parts.pop(0))
        fn = ".".join(parts).upper()
        if fn in NEEDS_XLFN:
            want = ["_xlfn", "_xlws"] if fn in NEEDS_XLWS else ["_xlfn"]
            if prefixes != want:
                problems.append(f"{where}: {fn} must be written {'.'.join(want + [fn])} "
                                "or desktop Excel shows #NAME?")
        elif fn in NO_PREFIX:
            if prefixes:
                problems.append(f"{where}: {token} has a prefix, but {fn} is an Excel 2007 function")
        else:
            problems.append(f"{where}: function {token} is not classified; check whether it "
                            "needs _xlfn. and add it to xlsxcheck")
    return problems


def names_used(text: str) -> set[str]:
    """Names (not functions, cell references or logical values) a formula refers to."""
    clean = QUOTED_SHEET_RE.sub("S!", STRING_RE.sub('""', text))
    clean = REF_TOKEN_RE.sub("0", clean)
    found = set()
    for m in IDENT_RE.finditer(clean):
        word = m.group(1)
        if word.upper() in ("TRUE", "FALSE") or word.startswith("_xlfn"):
            continue
        found.add(word)
    return found


def check_formulas(pkg: Package) -> list[str]:
    problems = []
    sheet_names = {s for s, _ in sheets(pkg)}
    defined = {d.get("name", "").lower() for d in defined_names(pkg)}
    for where, kind, text in formulas(pkg):
        if len(text) > MAX_FORMULA_CHARS:
            problems.append(f"{where}: formula is {len(text)} characters, Excel allows {MAX_FORMULA_CHARS}")
        if kind.startswith("validation-list") and text.startswith('"') \
                and len(text) - 2 > MAX_LIST_VALIDATION_CHARS:
            problems.append(f"{where}: typed-in list is {len(text) - 2} characters, "
                            f"Excel allows {MAX_LIST_VALIDATION_CHARS}")
        problems += check_function_prefixes(text, where)
        if kind != "name":
            problems += check_references(text, where, sheet_names)
        for name in sorted(names_used(text)):
            if name.lower() not in defined:
                problems.append(f"{where}: uses the name {name}, which is not defined")
    return problems


def check_validation_messages(pkg: Package) -> list[str]:
    problems = []
    for sheet, part in sheets(pkg):
        if part is None:
            continue
        with pkg.zip.open(part) as fh:
            for _, el in ET.iterparse(fh):
                tag = _local(el.tag)
                if tag == "dataValidation":
                    for attr, limit in MAX_VALIDATION_TEXT.items():
                        text = el.get(attr) or ""
                        if len(text) > limit:
                            problems.append(f"{sheet} validation {el.get('sqref')}: {attr} is "
                                            f"{len(text)} characters, Excel allows {limit}")
                if tag in ("row", "dataValidation"):
                    el.clear()
    return problems


# ---------------------------------------------------------------- pivot caches

def _count_mismatches(root: ET.Element, part: str) -> list[str]:
    out = []
    for el in root.iter():
        if "count" in el.attrib and len(el) != int(el.get("count")):
            out.append(f"{part}: <{_local(el.tag)}> says count={el.get('count')} but has {len(el)} children")
    return out


def _shared_count(field: ET.Element) -> int:
    items = field.find(f"{{{MAIN}}}sharedItems")
    return 0 if items is None else len(items)


def _first_row_values(pkg: Package, part: str) -> list:
    """Values of row 1 of a worksheet, reading shared and inline strings."""
    shared = []
    if "xl/sharedStrings.xml" in pkg.names:
        shared = ["".join(t.text or "" for t in si.iter(f"{{{MAIN}}}t"))
                  for si in pkg.xml("xl/sharedStrings.xml")]
    values = []
    with pkg.zip.open(part) as fh:
        for _, el in ET.iterparse(fh):
            if _local(el.tag) != "row":
                continue
            for c in el.findall(f"{{{MAIN}}}c"):
                kind, v = c.get("t"), c.find(f"{{{MAIN}}}v")
                if kind == "inlineStr":
                    values.append("".join(t.text or "" for t in c.iter(f"{{{MAIN}}}t")))
                elif kind == "s":
                    values.append(shared[int(v.text)])
                else:
                    values.append(None if v is None else v.text)
            break
    return values


def check_pivots(pkg: Package) -> list[str]:
    problems = []
    wb = pkg.xml("xl/workbook.xml")
    wb_rels = pkg.rel_map("xl/workbook.xml")
    caches = {}
    pc = wb.find(f"{{{MAIN}}}pivotCaches")
    for c in ([] if pc is None else list(pc)):
        cid, rid = c.get("cacheId"), c.get(f"{{{R_NS}}}id")
        typ, target = wb_rels.get(rid, (None, None))
        if cid in caches:
            problems.append(f"workbook: pivot cacheId {cid} listed twice")
        if typ != REL + "pivotCacheDefinition":
            problems.append(f"workbook: pivot cache {cid} r:id {rid} is not a pivotCacheDefinition relationship")
        caches[cid] = target
    listed = [t for t, _ in wb_rels.values() if t == REL + "pivotCacheDefinition"]
    if len(listed) != len(caches):
        problems.append(f"workbook: {len(listed)} pivotCacheDefinition relationships but "
                        f"{len(caches)} <pivotCache> entries")

    sheet_parts = {part: name for name, part in sheets(pkg) if part is not None}
    used_caches = set()
    for part in sorted(sheet_parts):
        for _, typ, table, _ in pkg.rels(part):
            if typ != REL + "pivotTable" or table not in pkg.names:
                continue
            t = pkg.xml(table)
            cid = t.get("cacheId")
            defs = [x for _, ty, x, _ in pkg.rels(table) if ty == REL + "pivotCacheDefinition"]
            if cid not in caches:
                problems.append(f"{table}: cacheId {cid} is not in the workbook's <pivotCaches>")
            elif defs != [caches[cid]]:
                problems.append(f"{table}: links to {defs}, but the workbook's cache {cid} is {caches[cid]}")
            used_caches.add(caches.get(cid))
            problems += _count_mismatches(t, table)
            if caches.get(cid) in pkg.names:
                problems += _check_table_against_cache(pkg, table, t, caches[cid])
    for cid, cache in caches.items():
        if cache in pkg.names:
            problems += _check_cache(pkg, cache, sheet_parts)
        if cache not in used_caches:
            problems.append(f"workbook: pivot cache {cid} is not used by any pivot table")
    return problems


def _check_cache(pkg, cache, sheet_parts):
    problems = []
    root = pkg.xml(cache)
    problems += _count_mismatches(root, cache)
    fields = root.find(f"{{{MAIN}}}cacheFields")
    shared = [_shared_count(f) for f in fields]

    rid = root.get(f"{{{R_NS}}}id")
    rels = pkg.rel_map(cache)
    if rid is not None:
        typ, records = rels.get(rid, (None, None))
        if typ != REL + "pivotCacheRecords":
            problems.append(f"{cache}: r:id {rid} is not a pivotCacheRecords relationship")
        elif records in pkg.names:
            n = 0
            with pkg.zip.open(records) as fh:
                for _, el in ET.iterparse(fh):
                    if _local(el.tag) == "r":
                        n += 1
                        if len(el) != len(fields):
                            problems.append(f"{records}: record {n} has {len(el)} values for {len(fields)} fields")
                        for i, v in enumerate(el):
                            if _local(v.tag) == "x" and i < len(shared) and not int(v.get("v")) < shared[i]:
                                problems.append(f"{records}: record {n} field {i} points at shared item "
                                                f"{v.get('v')} of {shared[i]}")
                        el.clear()
                    elif _local(el.tag) == "pivotCacheRecords" and el.get("count") is not None \
                            and int(el.get("count")) != n:
                        problems.append(f"{records}: count={el.get('count')} but holds {n} records")
            if root.get("recordCount") is not None and int(root.get("recordCount")) != n:
                problems.append(f"{cache}: recordCount={root.get('recordCount')} but the records hold {n}")

    src = root.find(f"{{{MAIN}}}cacheSource/{{{MAIN}}}worksheetSource")
    if src is not None and src.get("ref") and src.get("sheet"):
        name = src.get("sheet")
        part = next((p for p, s in sheet_parts.items() if s == name), None)
        m = re.fullmatch(CELL + ":" + CELL, src.get("ref").replace("$", ""))
        if part is None:
            problems.append(f"{cache}: source sheet {name!r} does not exist")
        elif m is None:
            problems.append(f"{cache}: source ref {src.get('ref')} is not a range")
        else:
            c1, r1, c2, r2 = m.groups()
            width = col_number(c2) - col_number(c1) + 1
            if width != len(fields):
                problems.append(f"{cache}: source {src.get('ref')} is {width} columns, cache has {len(fields)} fields")
            if r1 == "1":
                header = _first_row_values(pkg, part)[col_number(c1) - 1: col_number(c2)]
                names = [f.get("name") for f in fields]
                if header != names:
                    problems.append(f"{cache}: field names {names} differ from the source header {header}")
            if root.get("recordCount") is not None and int(root.get("recordCount")) != int(r2) - int(r1):
                problems.append(f"{cache}: recordCount={root.get('recordCount')} but the source holds "
                                f"{int(r2) - int(r1)} data rows")
    return problems


def _check_table_against_cache(pkg, table, t, cache):
    problems = []
    fields = pkg.xml(cache).find(f"{{{MAIN}}}cacheFields")
    shared = [_shared_count(f) for f in fields]
    pfields = list(t.find(f"{{{MAIN}}}pivotFields"))
    if len(pfields) != len(fields):
        problems.append(f"{table}: {len(pfields)} pivotFields but the cache has {len(fields)} fields")
        return problems
    for i, pf in enumerate(pfields):
        items = pf.find(f"{{{MAIN}}}items")
        if pf.get("axis") and items is not None:
            # t="data" is the schema default (openpyxl writes it out); "default" is the subtotal.
            plain = [it for it in items if it.get("t", "data") == "data"]
            xs = sorted(int(it.get("x")) for it in plain)
            if xs != list(range(shared[i])):
                problems.append(f"{table}: field {i} items do not list each of its {shared[i]} shared items once")
    for tag, axis in (("rowFields", "axisRow"), ("colFields", "axisCol"), ("pageFields", "axisPage")):
        el = t.find(f"{{{MAIN}}}{tag}")
        for f in ([] if el is None else el):
            x = int(f.get("x", f.get("fld", -1)))
            if x == -2:  # the Values pseudo-field
                continue
            if not 0 <= x < len(pfields) or pfields[x].get("axis") != axis:
                problems.append(f"{table}: {tag} names field {x}, which is not on {axis}")
    dfs = t.find(f"{{{MAIN}}}dataFields")
    for df in ([] if dfs is None else dfs):
        fld = int(df.get("fld"))
        if not 0 <= fld < len(pfields) or pfields[fld].get("dataField") != "1":
            problems.append(f"{table}: data field {fld} is not marked dataField=\"1\"")
    loc = t.find(f"{{{MAIN}}}location")
    if loc is None or not re.fullmatch(CELL + ":" + CELL, loc.get("ref", "")):
        problems.append(f"{table}: location is missing or not a range")
    return problems


# ---------------------------------------------------------------- entry point

CHECKS = (
    ("content types", check_content_types),
    ("relationships", check_relationships),
    ("sheets", check_sheets),
    ("defined names", check_defined_names),
    ("formulas", check_formulas),
    ("validation messages", check_validation_messages),
    ("pivot caches", check_pivots),
)


def package_report(path: Path) -> dict[str, list[str]]:
    """{group: [problem, ...]} for each group of checks; empty lists mean it passed."""
    pkg = Package(Path(path))
    return {label: fn(pkg) for label, fn in CHECKS}


def package_problems(path: Path) -> list[str]:
    return [p for probs in package_report(path).values() for p in probs]


def package_summary(path: Path) -> dict[str, int]:
    """Counts of what was checked, for the command line and the docs."""
    pkg = Package(Path(path))
    fs = formulas(pkg)
    return {
        "parts": len([n for n in pkg.names if n != "[Content_Types].xml"]),
        "relationships": sum(len(pkg.rels(s)) for s in [""] + sorted(pkg.names)),
        "defined names": len(defined_names(pkg)),
        "formulas": len(fs),
        "xlfn functions": sum(len(re.findall(r"_xlfn\.", t)) for _, _, t in fs),
        "pivot caches": sum(1 for t, _ in pkg.rel_map("xl/workbook.xml").values()
                            if t == REL + "pivotCacheDefinition"),
    }
