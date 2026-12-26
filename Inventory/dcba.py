# -*- coding: utf-8 -*-
"""DCB# -*- coding: utf-8 -*-
"""DCBA (Daily Cost Benefit Analysis) ኤክሴል ማዘጋጃ። ይህ ፋይል ከ bot.py ጎን ይቀመጣል።"""
import io
import logging
import re
import zipfile
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

CATS = ["ሌበር","ማቴሪያል","ማሽነሪ","Pipe & Fitting","ሠራተኛ","ስቴሽነሪ","ነዳጅ","አስተዳደራዊ","ልዩ ልዩ"]
INDIRECT_MONEY = ("አስተዳደራዊ", "ልዩ ልዩ")
LAB = [("Carpenter",1200),("Mason",1200),("Barbender",1200),("Daily Labour",400),("Guard",1200),("Gang Leader",1200),("Water Curing",125),("Mincibet",550),("Fuel Boy",100)]
MAT = [("Cement (qtl)",1460),("Sand (m3)",600),("Gravel (m3)",1610),("Stone (m3)",0),("Water Stopper (m)",3413.4),("Selected Material (m3)",70),("Timber (pcs)",478),("ሌላ 1",None),("ሌላ 2",None)]
MAC = [("Dozer",12800),("Crane Truck",18566.98),("Loader",4148.88),("Compressor Pump",2500),("Dump Truck",8960.01),("Mosa Welding Machine",337),("AC Welding Machine",111),("HDPE Welding Machine",600),("Welding Generator",152),("Light Vehicle",4148.88)]
PIPE = [("Fuel Filter","pcs",3913),("Inner Tube 7.5*16","pcs",3000),("Boots","pcs",4000),("Bushing","pcs",4000),("Benzin","Liter",300)]
STAFF = [("Project Manager",714),("Site Engineer",0),("Office Engineer",714),("Construction Foreman",714),("Store Person",533),("Mobile Cashier",533),("Plumber 1",613),("Driver/Operator",533)]
STAT = [("Note Book","No",65),("Paper","desta",869),("Bic Pen","pen",1086),("Kaki Envelope","Pcs",13),("Printer Toner 59A","No",4173),("Ring","No",286),("Stamp Ink","No",38),("ካርቦን","ቁጥር",690)]
FUEL = [("Fuel","lt",177),("Benzil 1","lt",250),("Benzil 2","lt",150),("Grease","kg",800)]

DEFAULTS = {
    "ሌበር": [(a, "ሰው-ቀን", b) for a, b in LAB], "ማቴሪያል": [(a, "", b) for a, b in MAT if b is not None],
    "ማሽነሪ": [(a, "", b) for a, b in MAC], "Pipe & Fitting": PIPE, "ሠራተኛ": [(a, "No", b) for a, b in STAFF],
    "ስቴሽነሪ": STAT, "ነዳጅ": FUEL, "አስተዳደራዊ": [], "ልዩ ልዩ": [],
}

# ከ Project Staff ፔርዲየም የተወሰዱ ግምቶች (ዋጋዎች ሺት ወይም ሚኒ አፑ ላይ ይቀይሩ)
DEFAULTS["ሌበር"] += [("Plumber", "ሰው-ቀን", 613)]

# የስታንዳርድ ግብአት ስም → DCBA ዓምድ
LABOR_KEYS = (("carpent|አናጢ", "Carpenter"), ("mason|ግንበኛ", "Mason"), ("bar ?bend", "Barbender"),
              (r"^d\.? ?labou?r|daily|የቀን", "Daily Labour"), ("guard|ጥበቃ", "Guard"), ("gang", "Gang Leader"),
              ("curing", "Water Curing"), ("fu[el]{2} ?boy", "Fuel Boy"))
MATERIAL_KEYS = (("cement|ሲሚንቶ", "Cement (qtl)"), ("^sand|river sand|አሸዋ", "Sand (m3)"),
                 ("^(coarse )?gravel|aggregate|ጠጠር", "Gravel (m3)"), ("^stone|ድንጋይ", "Stone (m3)"))
MACHINE_KEYS = {"dozer": "Dozer", "crane": "Crane Truck", "loader": "Loader", "dump truck": "Dump Truck",
                "hdpe welding machine": "HDPE Welding Machine", "light vehicle": "Light Vehicle"}


# ከሌበር (DL) ሙሉ በሙሉ የተወገዱ፤ አጻጻፍ ቢለያይም (ነጥብ፣ ክፍተት) ይያዛሉ
REMOVED_LABOR = re.compile(r"sto?re?keeper|timekeeper|fore?man|mixeroper|mechanic|machineoper|truckmix|"
                           r"batch(ing)?plant|surveyor|lightvd|lightvehicledriver|sh[aoe]+w[aoe]*r?truck|vibratoroper")


def removed_labor(name):
    return bool(REMOVED_LABOR.match(re.sub(r"[^a-z]", "", str(name or "").lower())))


# ከስታንዳርድ ኖርም የማይወሰዱ፦ ነዳጅ፣ ቀላል ተሽከርካሪና ሃንድ ቱል፤ ወጪያቸው በመዝገብ ከውጪ ይገባል።
# ሌሎች ማሽኖች (ኤክስካቫተር፣ ዶዘር፣ ሎደር፣ ሚክሰር...) እንዳሉ ናቸው
OUTSIDE = ("Light Vehicle", "Hand Tools")


def no_norm(cat, name):
    return cat in ("ነዳጅ", "Fuel") or (cat in ("ማሽነሪ", "Machinery")
                                      and bool(re.match(r"(light ?vehicle|hand ?tools)", name.lower())))


def thickness_m(text):
    """ውፍረት በሜትር፤ ካልተጻፈ ወይም ክልል (10-15ሳ.ሜ) ከሆነ None"""
    t = " ".join(str(text or "").lower().split())
    num, unit = r"(?<![\d.\-])(\d+(?:\.\d+)?)", r"\s*(cm|mm|ሳ\.?ሜ|ሚ\.?ሜ)"
    for pat in (num + unit + r"\.?\s*thick", r"(?:\bt\s*=|thickness(?: of)?|thk\.?|ውፍረት)\s*:?\s*" + num + unit,
                "^" + num + unit):
        m = re.search(pat, t)
        if m:
            return float(m.group(1)) / (1000 if m.group(2).startswith(("mm", "ሚ")) else 100)
    return None


def area_factor(it, norms):
    """በ m² የተጻፈ ኮንክሪት የ m³ ኖርም ከያዘ ውፍረቱን ይመልሳል፤ አለበለዚያ 1"""
    unit = re.sub(r"[ .^]", "", match_norm(it.get("unit")))
    text = match_norm(it.get("description"))
    if unit != "m2" or match_kind(text) != "concrete":
        return 1
    # ሲሚንቶ ≥1.4 ኩንታል ከሆነ ኖርሙ ገና ለ 1 m³ ነው (በእጅ ለ m² የገባ ኖርም አይባዛም)
    per_m3 = any(("cement" in k[1].lower() or "ሲሚንቶ" in k[1]) and (v or 0) >= 1.4 for k, v in norms.items())
    return (thickness_m(text) or 1) if per_m3 else 1


def without_removed(d):
    """የተወገዱትን ከኖርምና (የሌበር ስሞችን) ከወጪ መዝገብ ያወጣል"""
    lab = ("ሌበር", "Labour")
    items = []
    for it in d["items"]:
        norms = {k: v for k, v in it["norms"].items()
                 if not no_norm(*k) and not (k[0] in lab and removed_labor(k[1]))}
        f = area_factor(it, norms)
        if f != 1:
            norms = {k: v * f for k, v in norms.items()}
        items.append({**it, "norms": norms})
    return {**d, "items": items,
            "cost": [r for r in d["cost"] if not (r[4] in lab and removed_labor(r[5]))]}


def map_resource(category, name, unit):
    """(ምድብ, ስም, መለኪያ, ማባዣ) ወይም None"""
    cat = {"labor": "ሌበር", "material": "ማቴሪያል", "machine": "ማሽነሪ", "fuel": "ነዳጅ"}.get(category)
    if not cat:
        return None
    low = " ".join(str(name).lower().split())
    u = re.sub(r"[\s.^]", "", str(unit or "").lower()).replace("³", "3")
    if cat == "ሌበር":
        if removed_labor(name):
            return None
        for pat, col in LABOR_KEYS:
            if re.search(pat, low):
                return cat, col, "ሰው-ቀን", 1
    elif cat == "ማቴሪያል":
        for pat, col in MATERIAL_KEYS:
            if re.search(pat, low):
                if col.startswith("Cement"):
                    if u in ("qt", "qtl", "quintal", "ኩንታል"):
                        return cat, col, "qtl", 1
                    if u in ("kg", "ኪግ"):
                        return cat, col, "qtl", 0.01
                elif u == "m3":
                    return cat, col, "m3", 1
                break
    elif cat == "ማሽነሪ":
        col = MACHINE_KEYS.get(re.sub(r"\s*\(.*\)", "", low))
        if col:
            return cat, col, unit or "", 1
    elif low.startswith("fuel"):
        return cat, "Fuel", "lt", 1
    for col, _, _ in DEFAULTS[cat]:
        if col.lower() == low:
            return cat, col, unit, 1
    return cat, str(name)[:60], unit or "", 1


def merged_rates(d):
    """ነባሪ ዋጋዎች + በመዝገብና በስታንዳርድ የመጡ ስሞች። በመዝገብ የገባ የመጨረሻ ዋጋ ይቀድማል።"""
    d = without_removed(d)
    out = {cat: [list(x) for x in DEFAULTS[cat]] for cat in DEFAULTS}
    index = {(cat, x[0]): x for cat in out for x in out[cat]}
    def add(cat, name, unit):
        if (cat, name) not in index:
            index[(cat, name)] = [name, unit, None]
            out.setdefault(cat, []).append(index[(cat, name)])
        return index[(cat, name)]
    for it in d["items"]:
        for (cat, name) in it["norms"]:
            add(cat, name, (d.get("units") or {}).get((cat, name), ""))
    for row in d["cost"]:
        cat, name, price = row[4], row[5], row[7]
        entry = add(cat, name, "")
        if price:
            entry[2] = price
    return out


def safe(v):
    """ተጠቃሚ የጻፈው ጽሑፍ እንደ ቀመር እንዳይሠራ"""
    if isinstance(v, str) and v.startswith(("=", "+", "-", "@")):
        return " " + v
    return v


def pad(lst, n, blank):
    return lst + [blank] * (n - len(lst))


thin = Side(style="thin", color="808080"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
def st(x, bold=False, bg=None, fmt=None, color="000000", al=None, wrap=False, box=True, size=9):
    x.font = Font(name="Arial", bold=bold, color=color, size=size)
    if bg: x.fill = PatternFill("solid", fgColor=bg)
    if fmt: x.number_format = fmt
    if box: x.border = BOX
    x.alignment = Alignment(horizontal=al, vertical="center", wrap_text=wrap)
def c(ws, r, col, v=None, **k):
    x = ws.cell(r, col, v); st(x, **k); return x
def head(ws, r1, c1, v, r2=None, c2=None):
    r2, c2 = r2 or r1, c2 or c1
    for r in range(r1, r2+1):
        for k in range(c1, c2+1): st(ws.cell(r, k), True, "D9E1F2", al="center", wrap=True)
    ws.cell(r1, c1).value = v
    if (r1, c1) != (r2, c2): ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
INP = dict(bg="FFF2CC", color="0000FF")
# ዜሮ የሆነ ሕዋስ ባዶ ይታያል
M = '#,##0.00;(#,##0.00);""'; Q = '#,##0.##;-#,##0.##;""'; P = '0.0%;-0.0%;""'
def width(ws, d):
    for k, v in d.items(): ws.column_dimensions[k].width = v
def page(ws, title_rows=None, tall=0):
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = tall
    if title_rows: ws.print_title_rows = title_rows


# ---------------- የቀመር ውጤቶችን ፋይሉ ውስጥ ማስቀመጥ
# openpyxl ቀመርን ብቻ ይጽፋል፤ ቴሌግራም/ስልክ/Protected View ቀመር ስለማያሰሉ ሽቶቹ ባዶ ይታያሉ።
# ስለዚህ build() የሚጠቀምባቸውን ተግባራት እዚህ አስልተን ውጤታቸውን ከቀመሩ ጎን እናስቀምጣለን።
TOKEN = re.compile(r"""\s*(?:
    (?P<str>"(?:[^"]|"")*")
  | (?P<ref>(?:(?:'[^']+'|[^\W\d][\w]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)
  | (?P<func>[A-Z]+)\(
  | (?P<num>\d+(?:\.\d+)?)
  | (?P<op><>|<=|>=|[-+*/&=<>(),])
)""", re.X)
PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4}


class XErr(Exception):
    pass


def _parse(formula):
    toks, pos = [], 0
    while pos < len(formula):
        m = TOKEN.match(formula, pos)
        if not m:
            raise ValueError("unknown formula: " + formula)
        toks.append((m.lastgroup, m.group(m.lastgroup)))
        pos = m.end()
    i = 0

    def expr(level=1):
        nonlocal i
        left = atom()
        while i < len(toks) and toks[i][0] == "op" and PREC.get(toks[i][1], 0) >= level:
            op = toks[i][1]; i += 1
            left = ("op", op, left, expr(PREC[op] + 1))
        return left

    def atom():
        nonlocal i
        kind, val = toks[i]; i += 1
        if kind == "num":
            return ("val", float(val))
        if kind == "str":
            return ("val", val[1:-1].replace('""', '"'))
        if kind == "ref":
            return ("ref", val)
        if kind == "func":
            args = []
            while toks[i][1] != ")":
                args.append(expr())
                if toks[i][1] == ",":
                    i += 1
            i += 1
            return ("fn", val, args)
        if val == "(":
            e = expr(); i += 1
            return e
        if val == "-":
            return ("op", "-", ("val", 0.0), atom())
        raise ValueError("unknown formula: " + formula)

    return expr()


def _num(v):
    if v is None:
        return 0.0
    if isinstance(v, str):
        try:
            return float(v)
        except ValueError:
            raise XErr("#VALUE!")
    return float(v)


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _compare(op, a, b):
    if a is None:
        a = "" if isinstance(b, str) else 0.0
    if b is None:
        b = "" if isinstance(a, str) else 0.0
    ka = (1, a.lower()) if isinstance(a, str) else (0, float(a))
    kb = (1, b.lower()) if isinstance(b, str) else (0, float(b))
    return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]


def _matches(v, crit):
    op = "="
    if isinstance(crit, str):
        m = re.match(r"(<=|>=|<>|<|>|=)(.*)$", crit, re.S)
        if m:
            op, crit = m.groups()
            try:
                crit = float(crit)
            except ValueError:
                pass
    if isinstance(crit, str):
        return isinstance(v, str) and _compare(op, v, crit)
    if isinstance(v, (int, float)):
        return _compare(op, v, 0.0 if crit is None else crit)
    return False


def formula_values(wb):
    """{(ሽት, ሕዋስ): ውጤት} ለእያንዳንዱ ቀመር"""
    from openpyxl.utils.cell import range_boundaries
    sheets = {ws.title: {x.coordinate: x.value for row in ws.iter_rows() for x in row if x.value is not None}
              for ws in wb.worksheets}
    done, parsed, ranges, found = {}, {}, {}, {}

    def cell(sheet, ref):
        key = (sheet, ref)
        if key in done:
            return done[key]
        v = sheets[sheet].get(ref)
        if v is None:
            return None
        if isinstance(v, str) and v.startswith("="):
            try:
                if v not in parsed:
                    parsed[v] = _parse(v[1:])
                v = run(parsed[v], sheet)
                if v is None:
                    v = 0.0
            except XErr as e:
                v = e
        elif isinstance(v, int):
            v = float(v)
        done[key] = v
        return v

    def split(ref, sheet):
        if "!" in ref:
            sheet, ref = ref.rsplit("!", 1)
            sheet = sheet.strip("'")
        return sheet, ref.replace("$", "")

    def area(node, sheet):
        sheet, ref = split(node[1], sheet)
        key = (sheet, ref)
        if key not in ranges:
            c1, r1, c2, r2 = range_boundaries(ref)
            ranges[key] = [cell(sheet, f"{L(k)}{r}") for r in range(r1, r2 + 1) for k in range(c1, c2 + 1)]
        return key, ranges[key]

    def scalar(v):
        if isinstance(v, XErr):
            raise v
        return v

    def run(node, sheet):
        kind = node[0]
        if kind == "val":
            return node[1]
        if kind == "ref":
            s, r = split(node[1], sheet)
            return scalar(cell(s, r))
        if kind == "op":
            op, a, b = node[1], run(node[2], sheet), run(node[3], sheet)
            if op == "&":
                return _text(a) + _text(b)
            if op in ("+", "-", "*", "/"):
                a, b = _num(a), _num(b)
                if op == "/" and b == 0:
                    raise XErr("#DIV/0!")
                return a + b if op == "+" else a - b if op == "-" else a * b if op == "*" else a / b
            return _compare(op, a, b)
        name, args = node[1], node[2]
        if name == "IF":
            return run(args[1], sheet) if run(args[0], sheet) else (run(args[2], sheet) if len(args) > 2 else False)
        if name == "IFERROR":
            try:
                return run(args[0], sheet)
            except XErr:
                return run(args[1], sheet)
        if name == "SUM":
            total = 0.0
            for a in args:
                vals = area(a, sheet)[1] if a[0] == "ref" else [run(a, sheet)]
                total += sum(scalar(v) for v in vals if isinstance(v, (float, XErr)))
            return total
        if name in ("MIN", "MAX"):
            vals = []
            for a in args:
                vals += [scalar(v) for v in area(a, sheet)[1] if isinstance(v, (float, XErr))] if a[0] == "ref" else [_num(run(a, sheet))]
            return (min if name == "MIN" else max)(vals) if vals else 0.0
        if name == "SUMPRODUCT":
            cols = [area(a, sheet)[1] for a in args]
            total = 0.0
            for row in zip(*cols):
                p = 1.0
                for v in row:
                    v = scalar(v)
                    p *= v if isinstance(v, float) else 0.0
                total += p
            return total
        if name == "SUMIFS":
            skey, values = area(args[0], sheet)
            hits = None
            for k in range(1, len(args), 2):
                rkey, rng_vals = area(args[k], sheet)
                crit = run(args[k + 1], sheet)
                key = (rkey, type(crit).__name__, crit)
                if key not in found:
                    found[key] = {n for n, v in enumerate(rng_vals) if _matches(v, crit)}
                hits = found[key] if hits is None else hits & found[key]
                if not hits:
                    return 0.0
            return sum(values[n] for n in hits if isinstance(values[n], float))
        if name == "MATCH":
            what = run(args[0], sheet)
            for n, v in enumerate(area(args[1], sheet)[1]):
                if v is not None and _compare("=", v, what):
                    return float(n + 1)
            raise XErr("#N/A")
        if name == "INDEX":
            return scalar(area(args[0], sheet)[1][int(_num(run(args[1], sheet))) - 1])
        if name == "N":
            v = run(args[0], sheet)
            return float(v) if isinstance(v, (float, bool)) else 0.0
        if name == "ISNUMBER":
            try:
                return isinstance(run(args[0], sheet), float)
            except XErr:
                return False
        if name == "OR":
            return any([run(a, sheet) for a in args])
        raise ValueError("unknown function: " + name)

    return {(title, ref): cell(title, ref) for title, cells in sheets.items()
            for ref, v in cells.items() if isinstance(v, str) and v.startswith("=")}


def with_values(wb, content):
    """በ openpyxl በተጻፈው ፋይል ውስጥ የቀመሮቹን ውጤት ያስገባል"""
    values = formula_values(wb)
    pat = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v\s*(?:/>|>\s*</v>)</c>', re.S)
    titles = {f"xl/worksheets/sheet{i}.xml": ws.title for i, ws in enumerate(wb.worksheets, 1)}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(content)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            title = titles.get(item.filename)
            if title:
                def put(m):
                    ref, attrs, f = m.groups()
                    v = values[(title, ref)]
                    if isinstance(v, XErr):
                        t, text = ' t="e"', str(v)
                    elif isinstance(v, bool):
                        t, text = ' t="b"', "1" if v else "0"
                    elif isinstance(v, str):
                        t, text = ' t="str"', escape(v)
                    else:
                        t, text = "", repr(v)
                    return f'<c r="{ref}"{attrs}{t}><f>{f}</f><v>{text}</v></c>'
                data = pat.sub(put, data.decode("utf-8")).encode("utf-8")
            dst.writestr(item, data)
    return out.getvalue()


EN = {'ሌበር': 'Labour', 'ማቴሪያል': 'Material', 'ማሽነሪ': 'Machinery', 'Pipe & Fitting': 'Pipe & Fitting', 'ሠራተኛ': 'Staff', 'ስቴሽነሪ': 'Stationery', 'ነዳጅ': 'Fuel', 'አስተዳደራዊ': 'Administrative', 'ልዩ ልዩ': 'Miscellaneous'}
WORDS = {"ሰው-ቀን": "man-day", "ካርቦን": "Carbon paper", "ቁጥር": "No", "ሌላ 1": "Other 1", "ሌላ 2": "Other 2"}
MONTHS = ["መስከረም","ጥቅምት","ኅዳር","ታኅሣሥ","ጥር","የካቲት","መጋቢት","ሚያዝያ","ግንቦት","ሰኔ","ሐምሌ","ነሐሴ"]
def tr(x):
    return WORDS.get(x, x)


# ================ BOQ ሥራ ስም → ስታንዳርድ ኮድ ማዛመጃ
STD_PREFIX = "AWWCE-"


def match_norm(s):
    s = " ".join(str(s or "").lower().split())
    return s.replace("³", "3").replace("²", "2")


GRADE = r"(?<!/)\b(?:c|grade|m) ?-? ?(\d{1,2})\b"


def match_kind(t):
    """በመግለጫው ላይ መጀመሪያ የተጠቀሰው ሥራ ይወስናል፦
    "C-25 concrete ... fill into formwork" ኮንክሪት ነው፤ "formwork for C-25 concrete" ፎርምወርክ ነው"""
    found = []
    for order, (kind, pat) in enumerate((
        ("formwork", r"form ?-?work|shutter|ፎርም ?ወርክ"),
        # "reinforced concrete" ኮንክሪት እንጂ ብረት አይደለም
        ("rebar", r"reinf(?!\w*\.? +(?:cement +)?(?:c ?-? ?\d\d +)?concrete)|re-?bar|deformed bar|ፌሮ"),
        ("hardcore", r"hard ?-?cor|ሃርድ ?ኮር|ሀርድ ?ኮር"),
        ("masonry", r"mason|ግንብ"),
        ("hcb", r"\bh[cb]{2}\b|hollow"),
        ("plaster", r"plaster|ልስን"),
        ("pipe", r"pipe|fitting|ቧንቧ"),
        ("concrete", r"concrete(?! +(?:pipes?|hollow|blocks?)\b)|ኮንክሪት|አርማታ|(?<!/)\bc ?-? ?\d{1,2}\b"),
        ("other", r"paint|\btil(?:e|ing)|pointing|render|screed|glaz|excavat|ቀለም|ቁፋሮ"),
    )):
        m = re.search(pat, t)
        if m:
            found.append((m.start(), order, kind))
    kind = min(found)[2] if found else None
    return None if kind == "other" else kind


def match_height(t):
    """'low' (≤3ሜ / ሰብ ስትራክቸር)፣ 'high'፣ ወይም None"""
    if re.search(r"above (the )?ground (level|floor)? ?slab", t):
        return None
    if re.search(r"above|super|\bover\b|>\s*=?\s*[23]|3\s*-\s*8|በላይ", t):
        return "high"
    if re.search(r"below|sub[ -]?struct|under|<\s*=?\s*[23]|0\s*-\s*3|up ?to|በታች|ድረስ", t):
        return "low"
    return None


def match_pick(codes, why):
    codes = [STD_PREFIX + c for c in codes]
    return (codes[0] if len(codes) == 1 else None), codes, why


def match_formwork(t):
    off = bool(re.search(r"dismant|remov|strik|ማፍረስ|መፍታት", t))
    if re.search(r"column|ኮለም|ምሰሶ", t):
        m = ("002-05", "002-06")
    elif re.search(r"ground beam|grade beam|footing|foundation|መሠረት|መሰረት", t):
        m = ("002-03", "002-04")
    elif re.search(r"lint[el]{2}|beam|ቢም", t):
        m = ("002-07", "002-08")
    elif re.search(r"wall|reservoir|ግድግዳ", t):
        m = ("002-14", "002-15")
    elif re.search(r"ground (floor )?slab", t):
        m = ("002-01", "002-02")
    elif re.search(r"slab|ስላብ", t):
        if "steel panel" in t:
            return match_pick([] if off else ["002-11"], "ስላብ፣ ስቲል ፓነል")
        m = ("002-12", "002-13") if "sheet metal" in t else ("002-09", "002-10")
    else:
        return match_pick([], "ፎርምወርክ፦ አባሉ (column/beam/slab/wall) አልተጠቀሰም")
    return match_pick([m[off]], "ፎርምወርክ" + (" ማፍረስ" if off else ""))


def match_concrete(t):
    if re.search(r"lean|1\s*:\s*4\s*:\s*8|\bc ?-? ?[57]\b", t):
        return match_pick(["004-01"], "ሊን ኮንክሪት")
    found = re.search(GRADE, t)
    if found:
        g = int(found.group(1))
    else:      # ግሬድ ካልተጻፈ በሚክስ ሬሾ (ስታንዳርዱ ላይ እንዳለው)
        ratio = re.sub(r"\s", "", t)
        g = next((v for k, v in (("1:3:6", 10), ("1:2:4", 15), ("1:2:3", 20)) if k in ratio), None)
    if g is None:
        return match_pick([], "ኮንክሪት፦ ግሬድ (C-..) አልተጠቀሰም")
    h = match_height(t)
    vertical = bool(re.search(r"column|wall|reservoir|ኮለም|ግድግዳ|ምሰሶ", t))
    elevated = bool(re.search(r"suspended|roof|(first|second|third|fourth|upper|1st|2nd|3rd|4th) floor", t))
    if h is None and re.search(r"footing|foundation|grade beam|ground beam|መሠረት|መሰረት", t):
        h = "low"
    elif h is None and elevated:
        h = "high"
    floor = (bool(re.search(r"floor|slab on|ground slab|ወለል", t))
             and not (vertical or elevated or re.search(r"beam|ቢም|footing|stair", t)))
    why = f"ኮንክሪት C-{g}"

    if re.search(r"kg ?/ ?m3|ኪ\.?ግ|batch|truck mix", t):      # ባቺንግ ፕላንት ተከታታይ
        series = {20: (["004-15", "004-16"], ["004-17"]),
                  25: (["004-18", "004-19", "004-20"], ["004-21"]),
                  30: (["004-22"], ["004-23"]),
                  35: (["004-24"], ["004-24"])}.get(g)
        if not series:
            return match_pick([], why + "፦ በስታንዳርዱ የለም")
        low, high = series
        return match_pick(high if h == "high" else low if h == "low" else list(dict.fromkeys(low + high)), why)

    if g in (10, 15, 20):
        return match_pick([{10: "004-02", 15: "004-03", 20: "004-04"}[g]], why)
    series = {25: ("004-05", "004-06", ["004-07"]),
              30: ("004-08", "004-09", ["004-10", "004-11"]),
              35: ("004-12", "004-13", ["004-14"])}.get(g)
    if not series:
        return match_pick([], why + "፦ በስታንዳርዱ የለም")
    fl, low, high = series
    if floor:
        return match_pick([fl], why + "፣ ወለል")
    if h == "low":
        return match_pick([low], why + "፣ ዝቅተኛ ከፍታ")
    if h == "high":
        if g == 30 and re.search(r"(>|above)\s*=?\s*3", t):
            return match_pick(["004-11"], why + "፣ >3ሜ")
        if g == 30 and re.search(r"(>|above)\s*=?\s*2", t):
            return match_pick(["004-10"], why + "፣ >2ሜ")
        return match_pick(high, why + "፣ ከፍ ያለ")
    return match_pick([low, *high] if vertical else [fl, low, *high], why + "፦ ከፍታ/አባል ይምረጡ")


def match_hardcore(t):
    nums = [int(n) for n in re.findall(r"(\d{2})(?=\s*(?:cm|ሳ\.?ሜ|-|up))", t)]
    if nums and 20 <= min(nums) and max(nums) <= 25:
        return match_pick(["005-17"], "ሃርድኮር 20-25ሳ.ሜ")
    if nums and 30 <= min(nums) and max(nums) <= 40:
        return match_pick(["005-18"], "ሃርድኮር 30-40ሳ.ሜ")
    return match_pick(["005-17", "005-18"], "ሃርድኮር፦ ውፍረት ይምረጡ")


def match_rebar(t):
    dias = (6, 8, 10, 12, 14, 16, 20, 24, 32)
    m = re.search(r"(?:ø|#|φ|dia\.?|diameter)\s*-?\s*(\d{1,2})(?!\d)", t)
    if not m or int(m.group(1)) not in dias:
        return match_pick([], "ብረት፦ ዲያሜትር አልተጠቀሰም")
    i, h = dias.index(int(m.group(1))), match_height(t)
    low, high = f"003-{i + 1:02d}", f"003-{i + 10:02d}"
    return match_pick([high] if h == "high" else [low] if h == "low" else [low, high], f"ብረት Ø{m.group(1)}")


MATCH_RULES = {"formwork": match_formwork, "concrete": match_concrete, "hardcore": match_hardcore, "rebar": match_rebar}
MATCH_UNITS = {"formwork": "m2", "concrete": "m3", "hardcore": "m2", "rebar": "kg"}


def match_method(t):
    if re.search(r"by (?:\w+ )?(machine|machinery|excavator|dozer|loader|gr[e]?ader)|using (?:\w+ )?(machine|excavator|dozer|loader)|በማሽን", t):
        return "machine"
    if re.search(r"by (?:hand )?labou?r|manual|by hand|በሰው", t):
        return "labor"
    return None


def match_std(description, unit="", items=()):
    """(code ወይም None, አማራጮች, ምክንያት)። items = standard.json ["items"]"""
    t = match_norm(description)
    kind = match_kind(t)
    u = re.sub(r"[ .^]", "", match_norm(unit))
    if kind in MATCH_RULES:
        if kind == "concrete" and u == "m2":
            thick = thickness_m(t)
            if not thick:
                return None, [], "ኮንክሪት በ m²፦ ውፍረቱ አልተጠቀሰም"
            code, codes, why = match_concrete(t)
            return code, codes, f"{why}፣ m² × {thick:g} ሜ ውፍረት"
        if u and u != MATCH_UNITS[kind]:
            return None, [], f"መለኪያ አይገጥምም፦ {kind} {MATCH_UNITS[kind]} ነው፣ BOQ ላይ {unit}"
        return MATCH_RULES[kind](t)
    # ሌሎች ሥራዎች፦ ከተመሳሳይ ዓይነት ውስጥ ብቻ በቃላት ተመሳሳይነት፤ ምርጫው የተጠቃሚ ነው
    words = lambda s: set(re.findall(r"[a-z0-9.:/]+|[\u1200-\u137f]+", match_norm(s)))
    a, scored = words(t), []
    method = match_method(t)
    for it in items:
        if method and match_method(match_norm(it["name"])) not in (None, method):
            continue
        if match_kind(match_norm(it["name"])) != kind or (u and re.sub(r"[ .^]", "", match_norm(it["unit"])) != u):
            continue
        b = words(it["name"])
        score = len(a & b) / len(a | b) if a | b else 0
        if score >= 0.25:
            scored.append((score, it["code"]))
    codes = [c for _, c in sorted(scored, reverse=True)[:5]]
    exact = [it["code"] for it in items if match_norm(it["name"]) == t]
    if len(exact) == 1:
        return exact[0], exact, "ስሙ በትክክል ይገጥማል"
    return None, codes, "ከአማራጮቹ ይምረጡ" if codes else "አልተገኘም"


def build(d):
    """d: project, site, overhead, date(ቀን,ወር,ዓ.ም), contract, items, work, cost, units, staff(አማራጭ)"""
    d = without_removed(d)
    # ኮድ ላይ ትርፍ ክፍተት ካለ ወይም ቁጥር ሆኖ ከመጣ አይገጥምም፤ ቶታሎቹ ዜሮ (ባዶ) ይሆናሉ
    code = lambda v: v if v is None else str(v).strip()
    d = {**d, "items": [{**it, "item_no": code(it["item_no"])} for it in d["items"]],
         "work": [(*r[:3], code(r[3]), *r[4:]) for r in d["work"]],
         "cost": [(*r[:3], code(r[3]), *r[4:]) for r in d["cost"]]}
    ITEMS = d["items"]
    NI = len(ITEMS) + 5; I0 = 8; I1 = I0 + NI - 1; TR = I1 + 1
    wb = Workbook()
    names = ["Summary","Measurement","Labor","Material","Machinery","Pipe & Fitting",
             "Project Staff","Stationery","Fuel & Lubricant","No Standard","Work Log","Cost Log","Norms","BOQ","Rates"]
    S = {n: wb.create_sheet(n) for n in names}; wb.remove(wb["Sheet"])
    dcba, meas, lab, mat, mac, pipe, staff, stat, fuel, lw, lc, norm, boq, price = [v for k, v in S.items() if k != "No Standard"]
    MR = "'Monthly Report'"                      # ግብአቶቹ (ፕሮጀክት፣ ሳይት፣ ኦቨርሄድ፣ ቀን) እዚህ ሺት ላይ ናቸው
    D_KEY = f"{MR}!$N$4"                       # የሪፖርት ቀን ቁልፍ
    def title(ws, sub, datecol):
        c(ws,1,1,"Water Works Corporation", bold=True, box=False, size=12)
        c(ws,2,1,"Daily Cost Benefit Analysis Format — "+sub, bold=True, box=False, size=11)
        c(ws,3,1,f'="Project Name: "&{MR}!$C$17', bold=True, box=False)
        c(ws,4,1,f'="Specific Site: "&{MR}!$C$18', bold=True, box=False)
        c(ws,4,datecol,f'="Date: "&{MR}!$C$20&" / "&{MR}!$C$21&" / "&{MR}!$C$22', bold=True, box=False)

    # ---------------- ዋጋዎች
    cat_rates = {EN[k]: [(tr(n), tr(u), v) for n,u,v in rows] for k,rows in merged_rates(d).items()}
    active = {r[3] for r in d["work"]} | {r[3] for r in d["cost"]}
    ACT = {i for i, it in enumerate(ITEMS) if it["item_no"] in active}
    used_res = {(EN.get(k, k), tr(n)) for it in ITEMS for (k, n) in it["norms"]}
    used_res |= {(EN.get(r[4], r[4]), tr(r[5])) for r in d["cost"]}
    worked = {r[3] for r in d["work"] if r[5]}
    # ኖርም የሌለው የተሠራ ሥራ ካለ "No Standard" ላይ ማንኛውንም ግብአት ለመምረጥ ሁሉም ዓምዶች ይቀራሉ
    need_all = any(not it["norms"] and it["item_no"] in worked for it in ITEMS)
    NCOL = {}
    for cat in ("Labour", "Material", "Machinery"):
        cat_rates[cat].sort(key=lambda x: (cat, x[0]) not in used_res)
        n_used = sum((cat, x[0]) in used_res for x in cat_rates[cat])
        NCOL[cat] = len(cat_rates[cat]) if need_all else max(1, n_used)
    def block(cat, minimum):
        lst = [tuple(x) for x in cat_rates[cat]]
        return pad(lst, max(minimum, len(lst)), (None, None, None))
    GROUPS = [("Labour",block("Labour",0)), ("Material",block("Material",0)), ("Machinery",block("Machinery",0)),
              ("Pipe & Fitting",block("Pipe & Fitting",25)), ("Staff",block("Staff",20)),
              ("Stationery",block("Stationery",20)), ("Fuel",block("Fuel",10))]
    for k,h in enumerate(["Category","Name","Unit","Unit Price","Key","Qty (Staff)"],1): head(price,1,k,h)
    r = 2; PR = {}
    for cat, items in GROUPS:
        PR[cat] = []
        for name, unit, val in items:
            c(price,r,1,cat); c(price,r,2,safe(name),**INP); c(price,r,3,safe(unit),**INP); c(price,r,4,val,fmt=M,**INP)
            c(price,r,5,f'=IF(B{r}="","",A{r}&"|"&B{r})', color="808080")
            if cat == "Staff": c(price,r,6,1 if name else None,**INP)
            PR[cat].append(r); r += 1
    PEND = r-1
    width(price, {"A":16,"B":28,"C":10,"D":14,"E":34,"F":14}); price.freeze_panes="A2"

    # ---------------- BOQ
    for k,h in enumerate(["Item No.","Work Description","Unit","Qty","Unit Rate","Amount","Weightage"],1): head(boq,7,k,h)
    c(boq,1,1,"All BOQ items", bold=True, box=False, size=11)
    for i in range(NI):
        r = I0+i; it = ITEMS[i] if i < len(ITEMS) else None
        it = it and {**it, "item_no": safe(it["item_no"]), "description": safe(it["description"]), "unit": safe(it["unit"])}
        c(boq,r,1,it and it["item_no"],**INP); c(boq,r,2,it and it["description"],**INP); c(boq,r,3,it and it["unit"],**INP)
        c(boq,r,4,it and it["qty"],fmt=Q,**INP); c(boq,r,5,it and it["rate"],fmt=M,**INP)
        c(boq,r,6,f"=D{r}*E{r}",fmt=M); c(boq,r,7,f"=IF($F${TR+1}=0,0,F{r}/$F${TR+1})",fmt=P)
    c(boq,TR+1,2,"Total contract amount (all BOQ)",bold=True); c(boq,TR+1,6,d["contract"],bold=True,fmt=M)
    width(boq, {"A":9,"B":70,"C":7,"D":11,"E":12,"F":15,"G":11}); boq.freeze_panes="C8"
    ITEMREF = f"BOQ!$A${I0}:$A${I1}"
    def itemcols(ws, r, i):
        br = I0+i
        for k,col in enumerate("ABC",1): c(ws,r,k,f'=IF(BOQ!{col}{br}="","",BOQ!{col}{br})', wrap=False)

    # ---------------- መዝገቦች
    # ኖርም የሌላቸው የተሠሩ ሥራዎች፦ "No Standard" ሉህ ላይ Req እና Used ይሞላሉ
    done_codes = {row[3] for row in d["work"] if row[5]}
    missing = [(i, it) for i, it in enumerate(ITEMS) if not it["norms"] and it["item_no"] in done_codes]
    FILL = [(i, it, cat) for i, it in missing for cat in ("Labour","Material","Machinery") for _ in range(3)]
    NW, NC = len(d["work"]) + 200, len(d["cost"]) + 300 + len(FILL)
    def keyf(r): return f'=IF(OR(A{r}="",B{r}="",C{r}=""),"",C{r}*10000+B{r}*100+A{r})'
    for k,h in enumerate(["Day","Month","Year","Item No.","Plan Qty","Executed Qty","Key","Unit Rate","Plan Birr","Executed Birr","Note"],1): head(lw,1,k,h)
    for r in range(2,NW+2):
        for k in (1,2,3,4,5,6,11): c(lw,r,k,None,**INP)
        lw.cell(r,4).number_format="@"
        c(lw,r,7,keyf(r),color="808080")
        c(lw,r,8,f'=IF(D{r}="","",IFERROR(INDEX(BOQ!$E${I0}:$E${I1},MATCH(D{r},{ITEMREF},0)),"No code"))',fmt=M)
        c(lw,r,9,f'=IF(ISNUMBER(H{r}),N(E{r})*H{r},0)',fmt=M); c(lw,r,10,f'=IF(ISNUMBER(H{r}),N(F{r})*H{r},0)',fmt=M)
    width(lw, {"A":6,"B":6,"C":7,"D":11,"E":12,"F":13,"G":11,"H":12,"I":14,"J":14,"K":30}); lw.freeze_panes="A2"
    for k,h in enumerate(["Day","Month","Year","Item No. (if any)","Category","Name","Used Qty","Price (manual, optional)","Req (Pipe only)","Key","Price","Used Birr","Req Birr (Pipe)"],1): head(lc,1,k,h)
    for r in range(2,NC+2):
        for k in range(1,10): c(lc,r,k,None,**INP)
        lc.cell(r,4).number_format="@"
        c(lc,r,10,keyf(r),color="808080")
        c(lc,r,11,f'=IF(E{r}="","",IF(H{r}<>"",H{r},IFERROR(INDEX(Rates!$D$2:$D${PEND},MATCH(E{r}&"|"&F{r},Rates!$E$2:$E${PEND},0)),0)))',fmt=M)
        c(lc,r,12,f'=IF(J{r}="",0,N(G{r})*N(K{r}))',fmt=M); c(lc,r,13,f'=IF(J{r}="",0,N(I{r})*N(K{r}))',fmt=M)
    dv = DataValidation(type="list", formula1='"'+",".join(EN.values())+'"', allow_blank=True); lc.add_data_validation(dv); dv.add(f"E2:E{NC+1}")
    width(lc, {"A":6,"B":6,"C":7,"D":13,"E":15,"F":26,"G":11,"H":17,"I":13,"J":11,"K":12,"L":14,"M":14}); lc.freeze_panes="A2"
    def rng(ws, col, n): return f"'{ws.title}'!${col}$2:${col}${n+1}"
    WK, WI, WP, WE, WPB, WEB = [rng(lw,x,NW) for x in "GDEFIJ"]
    CK, CI, CC, CN, CQ, CRQ, CA, CRA = [rng(lc,x,NC) for x in "JDEFGILM"]
    def upto(k): return f'{k},"<="&{D_KEY}'
    def on(k): return f'{k},{D_KEY}'

    # ---------------- ኖርም
    RES, c0 = [], 4
    for cat in ("Labour","Material","Machinery"):
        lst = [x[0] for x in cat_rates[cat][:NCOL[cat]]]; RES.append((cat, lst, c0)); c0 += len(lst)
    NORM_COST_COL = c0                          # ከመጨረሻው ግብአት ቀጥሎ ያለው ዓምድ
    c(norm,1,1,"Norms: resources per 1 unit of work (Req = executed qty × norm).", bold=True, color="C00000", box=False, size=11)
    for k,h in enumerate(["Item No.","Work Description","Unit"],1): head(norm,5,k,h,7,k)
    for cat, lst, c0 in RES:
        head(norm,5,c0,cat,5,c0+len(lst)-1)
        for j,n in enumerate(lst):
            head(norm,6,c0+j,f"=Rates!B{PR[cat][j]}",7,c0+j); width(norm,{L(c0+j):11})
    for i in range(NI):
        r=I0+i; itemcols(norm,r,i)
        if i not in ACT: continue
        for cat,lst,c0 in RES:
            for j in range(len(lst)): c(norm,r,c0+j,None,fmt='0.###',**INP)
    for i,it in enumerate(ITEMS):
        for (cat,name),v in it["norms"].items():
            for cc,lst,c0 in RES:
                if cc==EN.get(cat,cat) and tr(name) in lst: norm.cell(I0+i, c0+lst.index(tr(name))).value = v
    width(norm,{"A":9,"B":45,"C":6}); norm.freeze_panes="D8"

    for r,row in enumerate(d["work"],2):
        day,mon,yr,item,plan,done = row
        for k,v in zip((1,2,3,4,5,6),(day,mon,yr,safe(item),plan or None,done or None)): lw.cell(r,k).value=v
    for r,row in enumerate(d["cost"],2):
        day,mon,yr,item,cat,name,qty,pr_,req = row
        for k,v in zip(range(1,10),(day,mon,yr,safe(item),EN.get(cat,cat),safe(tr(name)),qty,pr_,req)): lc.cell(r,k).value=v

    # ---------------- No Standard (በእጅ የሚሞላ)
    ns = S["No Standard"]
    c(ns,1,1,"ስታንዳርድ የሌላቸው ሥራዎች፦ ቢጫ ሕዋሶችን ይሙሉ (የሪፖርቱ ቀን Required እና Used)። ስም ከዝርዝሩ ይምረጡ።", bold=True, box=False, color="C00000", size=11)
    for k,h in enumerate(["Item No.","Work Description","Category","Name","Unit","Executed Qty","Required Qty","Used Qty","Price (optional)","Check"],1): head(ns,3,k,h)
    names_dv = DataValidation(type="list", formula1=f"Rates!$B$2:$B${PEND}", allow_blank=True); ns.add_data_validation(names_dv)
    cat_dv = DataValidation(type="list", formula1='"Labour,Material,Machinery"', allow_blank=True); ns.add_data_validation(cat_dv)
    base_row = len(d["cost"]) + 2
    for n,(i,it,cat) in enumerate(FILL):
        r, lr, br = 4+n, base_row+n, I0+i
        c(ns,r,1,safe(it["item_no"])); c(ns,r,2,safe(it["description"])); c(ns,r,3,cat,**INP)
        c(ns,r,4,None,**INP); c(ns,r,5,None,**INP); c(ns,r,6,f"=Measurement!J{br}",fmt=Q)
        for k,fmt in ((7,Q),(8,Q),(9,M)): c(ns,r,k,None,fmt=fmt,**INP)
        c(ns,r,10,f'=IF(D{r}="",IF(G{r}&H{r}="","","Name?"),"OK")')
        cat_dv.add(f"C{r}"); names_dv.add(f"D{r}")
        ref = f"'No Standard'!"
        for k,v in zip((1,2,3), d["date"]): lc.cell(lr,k).value = v
        for k,col in ((4,"A"),(5,"C"),(6,"D"),(7,"H"),(8,"I")):
            lc.cell(lr,k).value = f'=IF({ref}H{r}="","",{ref}{col}{r})'
            lc.cell(lr,k).number_format = "General"
    if not FILL: c(ns,4,1,"ሁሉም የተሠሩ ሥራዎች ኖርም አላቸው።", box=False)
    width(ns,{"A":12,"B":50,"C":13,"D":26,"E":10,"F":13,"G":14,"H":12,"I":15,"J":8}); ns.freeze_panes="C4"
    nsr = lambda col: f"'No Standard'!${col}$4:${col}${3+max(len(FILL),1)}"
    for i,it in missing:                  # የተሞላው Required → Norms (ለ 1 መለኪያ)
        r = I0+i; base = f"IF(Measurement!J{r}>0,Measurement!J{r},Measurement!K{r})"
        for cat,lst,c0 in RES:
            for j,name in enumerate(lst):
                col = L(c0+j)
                norm.cell(r,c0+j).value = f'=IF({base}=0,0,SUMIFS({nsr("G")},{nsr("A")},$A{r},{nsr("C")},"{cat}",{nsr("D")},{col}$6)/{base})'

    # ---------------- Measurement
    title(meas,"Physical Work Progress (Measurement Certificate)",16)
    H=[("Item No.",1),("Work Description",2),("Unit",3),("Qty",4),("Weightage",5)]
    for h,k in H: head(meas,5,k,h,7,k)
    head(meas,5,6,"Plan & Progress in Quantity",5,13); head(meas,5,14,"Unit Rate",7,14); head(meas,5,15,"Plan & Progress in Birr",5,18)
    for k,h in ((6,"Plan"),(8,"Plan %"),(10,"Achievement"),(12,"Achievement %")): head(meas,6,k,h,6,k+1)
    head(meas,6,15,"Plan",6,16); head(meas,6,17,"Achievement",6,18)
    for k in (6,8,10,12,15,17): head(meas,7,k,"This Day"); head(meas,7,k+1,"Until this Day")
    for i in range(NI):
        r=I0+i; br=I0+i; itemcols(meas,r,i)
        blank=f'$A{r}=""'
        def f(k,expr,fmt): c(meas,r,k,f'=IF({blank},0,{expr})',fmt=fmt)
        f(4,f"BOQ!D{br}",Q); f(5,f"BOQ!G{br}",P)
        if i not in ACT:
            f(14,f"BOQ!E{br}",M)
            continue
        f(6,f"SUMIFS({WP},{WI},$A{r},{on(WK)})",Q); f(7,f"SUMIFS({WP},{WI},$A{r},{upto(WK)})",Q)
        f(10,f"SUMIFS({WE},{WI},$A{r},{on(WK)})",Q); f(11,f"SUMIFS({WE},{WI},$A{r},{upto(WK)})",Q)
        for k,sc in ((8,"F"),(9,"G"),(12,"J"),(13,"K")): f(k,f"IF(D{r}=0,0,{sc}{r}/D{r})",P)
        f(14,f"BOQ!E{br}",M)
        for k,sc in ((15,"F"),(16,"G"),(17,"J"),(18,"K")): f(k,f"{sc}{r}*N{r}",M)
    c(meas,TR+1,2,"TOTAL FOR THE PROJECT",bold=True)
    for k in (15,16,17,18): c(meas,TR+1,k,f"=SUM({L(k)}{I0}:{L(k)}{I1})",bold=True,fmt=M)
    width(meas,{"A":8,"B":45,"C":6,"D":10,"E":9,"N":11,"O":12,"P":13,"Q":12,"R":13})
    for k in range(6,14): width(meas,{L(k):9})
    meas.freeze_panes="D8"; page(meas,"5:7")

    # ---------------- Labor / Material / Machinery
    RS = {}
    for ws,(cat,lst,nc0),label in ((lab,RES[0],"Labor utilization (Labor sheet)"),(mat,RES[1],"Material utilization"),(mac,RES[2],"Machinery utilization (Machinery sheet)")):
        n=len(lst); first_c=6; until_c=first_c+2*n; cost_c=until_c+2*n; end=cost_c+4
        title(ws,label,cost_c)
        for k,h in enumerate(["Item No.","Work Description","Unit","BOQ Qty","Quantity Executed"],1): head(ws,5,k,h,7,k)
        head(ws,5,first_c,f"{cat} Utilization (This Day)",5,until_c-1)
        head(ws,5,until_c,f"{cat} Utilization (Until This Day)",5,cost_c-1)
        head(ws,5,cost_c,f"{cat} Cost",5,cost_c+3); head(ws,5,end,"Remark",7,end)
        head(ws,6,cost_c,"This day",6,cost_c+1); head(ws,6,cost_c+2,"Until This day",6,cost_c+3)
        for k,h in enumerate(["Req.","Used","Req.","Used"]): head(ws,7,cost_c+k,h); width(ws,{L(cost_c+k):13})
        c(ws,8,5,"Rate",bold=True,al="right")
        for k in (1,2,3,4): c(ws,8,k,None)
        for j in range(n):
            pc=first_c+2*j; head(ws,6,pc,f"=Rates!B{PR[cat][j]}",6,pc+1); head(ws,7,pc,"Req."); head(ws,7,pc+1,"Used")
            c(ws,8,pc,f"=N(Rates!D{PR[cat][j]})",bold=True,fmt=M,al="center"); c(ws,8,pc+1,None); ws.merge_cells(start_row=8,start_column=pc,end_row=8,end_column=pc+1)
            width(ws,{L(pc):8,L(pc+1):8})
            uc=until_c+2*j; head(ws,6,uc,f"=Rates!B{PR[cat][j]}",6,uc+1); head(ws,7,uc,"Req."); head(ws,7,uc+1,"Used")
            c(ws,8,uc,f"=N(Rates!D{PR[cat][j]})",bold=True,fmt=M,al="center"); c(ws,8,uc+1,None); ws.merge_cells(start_row=8,start_column=uc,end_row=8,end_column=uc+1)
            width(ws,{L(uc):9,L(uc+1):9})
        top=I0+1; last=top+NI-1; unas=last+1; tot=unas+1
        for i in range(NI):
            r=top+i; br=I0+i; itemcols(ws,r,i)
            c(ws,r,4,f"=BOQ!D{br}",fmt=Q)
            if i not in ACT: continue
            c(ws,r,5,f"=Measurement!J{br}",fmt=Q)
            for j in range(n):
                pc=first_c+2*j; nl=L(nc0+j)
                c(ws,r,pc,f"=$E{r}*N(Norms!{nl}{br})",fmt=Q)
                c(ws,r,pc+1,f'=IF($A{r}="",0,SUMIFS({CQ},{CI},$A{r},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{on(CK)}))',fmt=Q)
                uc=until_c+2*j
                c(ws,r,uc,f"=Measurement!K{br}*N(Norms!{nl}{br})",fmt=Q)
                c(ws,r,uc+1,f'=IF($A{r}="",0,SUMIFS({CQ},{CI},$A{r},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{upto(CK)}))',fmt=Q)
            rate_sum="+".join(f"N(Norms!{L(nc0+j)}{br})*{L(first_c+2*j)}$8" for j in range(n))
            c(ws,r,cost_c,"="+"+".join(f"{L(first_c+2*j)}{r}*{L(first_c+2*j)}$8" for j in range(n)),fmt=M)
            c(ws,r,cost_c+1,f'=IF($A{r}="",0,SUMIFS({CA},{CI},$A{r},{CC},"{cat}",{on(CK)}))',fmt=M)
            c(ws,r,cost_c+2,f"=Measurement!K{br}*({rate_sum})",fmt=M)
            c(ws,r,cost_c+3,f'=IF($A{r}="",0,SUMIFS({CA},{CI},$A{r},{CC},"{cat}",{upto(CK)}))',fmt=M)
            c(ws,r,end,None,**INP)
        c(ws,unas,2,"Not assigned to an item",color="C00000")
        c(ws,unas,cost_c+1,f'=SUMIFS({CA},{CC},"{cat}",{on(CK)})-SUM({L(cost_c+1)}{top}:{L(cost_c+1)}{last})',fmt=M)
        c(ws,unas,cost_c+3,f'=SUMIFS({CA},{CC},"{cat}",{upto(CK)})-SUM({L(cost_c+3)}{top}:{L(cost_c+3)}{last})',fmt=M)
        c(ws,tot,2,"TOTAL FOR THE PROJECT",bold=True)
        # የእያንዳንዱ ግብአት መጠን፦ በአይተም ያልተመደበ + ጠቅላላ ድምር
        for j in range(n):
            for start,when in ((first_c,on(CK)),(until_c,upto(CK))):
                k=start+2*j; used_col=L(k+1)
                c(ws,unas,k+1,f'=SUMIFS({CQ},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{when})-SUM({used_col}{top}:{used_col}{last})',fmt=Q)
                for col in (k,k+1): c(ws,tot,col,f"=SUM({L(col)}{top}:{L(col)}{unas})",bold=True,fmt=Q)
        for k in range(cost_c,cost_c+4): c(ws,tot,k,f"=SUM({L(k)}{top}:{L(k)}{unas})",bold=True,fmt=M)
        width(ws,{"A":8,"B":40,"C":6,"D":11,"E":11,L(end):16}); ws.freeze_panes="F9"; page(ws,"5:8")
        RS[cat]=(ws.title,cost_c,top,tot)

    # ---------------- Pipe & Fitting
    title(pipe,"Pipe and Fitting Cost utilization sheet",10)
    for k,h in enumerate(["No.","Description","Unit","Unit Price"],1): head(pipe,5,k,h,7,k)
    head(pipe,5,5,"Pipe and Fitting Qty",5,8); head(pipe,5,9,"Pipe and Fitting Cost",5,12)
    for k in (5,7,9,11): head(pipe,6,k,"This day" if k in (5,9) else "Until This day",6,k+1); head(pipe,7,k,"Req."); head(pipe,7,k+1,"Used")
    for i,pr in enumerate(PR["Pipe & Fitting"]):
        r=8+i; c(pipe,r,1,i+1)
        for k,col in ((2,"B"),(3,"C")): c(pipe,r,k,f'=IF(Rates!{col}{pr}="","",Rates!{col}{pr})')
        c(pipe,r,4,f"=N(Rates!D{pr})",fmt=M)
        for k,src_,cond,fmt in ((5,CRQ,on(CK),Q),(6,CQ,on(CK),Q),(7,CRQ,upto(CK),Q),(8,CQ,upto(CK),Q),(9,CRA,on(CK),M),(10,CA,on(CK),M),(11,CRA,upto(CK),M),(12,CA,upto(CK),M)):
            c(pipe,r,k,f'=IF($B{r}="",0,SUMIFS({src_},{CC},"Pipe & Fitting",{CN},$B{r},{cond}))',fmt=fmt)
    pt=8+len(PR["Pipe & Fitting"]); c(pipe,pt,2,"TOTAL FOR THE PROJECT",bold=True)
    for k in range(9,13): c(pipe,pt,k,f"=SUM({L(k)}8:{L(k)}{pt-1})",bold=True,fmt=M)
    width(pipe,{"A":6,"B":30,"C":8,"D":12}); [width(pipe,{L(k):11}) for k in range(5,13)]; pipe.freeze_panes="E8"; page(pipe,"5:7")

    # ---------------- Staff / Stationery / Fuel
    def simple(ws,cat,label,heads,kind):
        title(ws,label,7)
        for k,h in enumerate(heads,1): head(ws,6,k,h,7,k)
        for i,pr in enumerate(PR[cat]):
            r=8+i; c(ws,r,1,i+1); c(ws,r,2,f'=IF(Rates!B{pr}="","",Rates!B{pr})'); c(ws,r,3,f'=IF(Rates!C{pr}="","",Rates!C{pr})')
            sq=lambda src_,cond: f'IF($B{r}="",0,SUMIFS({src_},{CC},"{cat}",{CN},$B{r},{cond}))'
            if kind=="staff":
                c(ws,r,4,f"=N(Rates!F{pr})",fmt=Q); c(ws,r,5,"="+sq(CQ,on(CK)),fmt=Q); c(ws,r,6,f"=N(Rates!D{pr})",fmt=M)
                c(ws,r,7,"="+sq(CA,on(CK)),fmt=M); c(ws,r,8,"="+sq(CA,upto(CK)),fmt=M)
            else:
                c(ws,r,4,f"=N(Rates!D{pr})",fmt=M); c(ws,r,5,"="+sq(CQ,on(CK)),fmt=Q); c(ws,r,6,"="+sq(CQ,upto(CK)),fmt=Q)
                c(ws,r,7,"="+sq(CA,on(CK)),fmt=M); c(ws,r,8,"="+sq(CA,upto(CK)),fmt=M)
            c(ws,r,9,None,**INP)
        t=8+len(PR[cat]); c(ws,t,2,"Grand Total",bold=True)
        for k in (7,8): c(ws,t,k,f"=SUM({L(k)}8:{L(k)}{t-1})",bold=True,fmt=M)
        width(ws,{"A":6,"B":28,"C":8,"D":12,"E":14,"F":14,"G":14,"H":15,"I":16}); ws.freeze_panes="C8"; page(ws,"6:7")
        return t
    stf=simple(staff,"Staff","Project Staff",["S.No.","Title","Unit","Qty","Working Day (This day)","Daily Perdiem","Total cost This day","Until This day","Remark"],"staff")
    stt=simple(stat,"Stationery","Stationery and Other cost",["S.No.","Title","Unit","Unit Price","Qty This day","Qty Until This day","Price This day","Price Until This day","Remark"],"q")
    fut=simple(fuel,"Fuel","Project Fuel & Lubricant utilization",["Sr.No","Lub.","Unit","Unit cost","Qty This day","Qty Until This day","Cost This day","Until This day","Remark"],"q")

    # ---------------- DCBA (ዋና ሰመሪ)
    title(dcba,"Summary",24)
    for k,h in ((1,"Item No."),(2,"Work Description")): head(dcba,5,k,h,7,k)
    head(dcba,5,3,"Plan & Progress in Birr",5,6); head(dcba,6,3,"Plan (Birr)",6,4); head(dcba,6,5,"Executed (Birr)",6,6)
    COSTS=["Material Cost","Labour Cost","Machinery Cost used","Fuel and Lubricant Cost","Pipe and Fitting Cost Used","Staff cost used","Project Administrative Cost","Miscellaneous Cost Used","Stationery Cost","Overhead"]
    head(dcba,5,7,"Costs in Birr",5,6+2*len(COSTS))
    for j,n in enumerate(COSTS): head(dcba,6,7+2*j,n,6,8+2*j)
    pf=7+2*len(COSTS)
    head(dcba,5,pf,"Profit / Loss in Birr",5,pf+5); head(dcba,6,pf,"Planned Profit",6,pf+1); head(dcba,6,pf+2,"Expected",6,pf+3); head(dcba,6,pf+4,"Actual",6,pf+5)
    head(dcba,5,pf+6,"Remark",7,pf+6); head(dcba,5,pf+7,"BOQ Qty",7,pf+7)
    for k in range(3,pf+6): head(dcba,7,k,"This day" if (k-3)%2==0 else "Until this day")
    unas=TR; tot=TR+1
    OH=f"{MR}!$C$19"
    def cost_ref(j,r,i,period):   # period 0=this day, 1=until
        name=COSTS[j]
        if name in ("Material Cost","Labour Cost","Machinery Cost used"):
            cat={"Material Cost":"Material","Labour Cost":"Labour","Machinery Cost used":"Machinery"}[name]
            sh,cc,rt,tt=RS[cat]; return f"'{sh}'!{L(cc+1+2*period)}{rt+i}" if i is not None else f"'{sh}'!{L(cc+1+2*period)}{rt+NI}"
        return None
    def total_of(j,period):
        name=COSTS[j]
        cond = on(CK) if period==0 else upto(CK)
        if name=="Pipe and Fitting Cost Used": return f"'Pipe & Fitting'!{'J' if period==0 else 'L'}{pt}"
        if name=="Staff cost used": return f"'Project Staff'!{'GH'[period]}{stf}"
        if name=="Stationery Cost": return f"Stationery!{'GH'[period]}{stt}"
        if name=="Fuel and Lubricant Cost": return f"'Fuel & Lubricant'!{'GH'[period]}{fut}"
        if name=="Project Administrative Cost": return f'SUMIFS({CA},{CC},"Administrative",{cond})'
        if name=="Miscellaneous Cost Used": return f'SUMIFS({CA},{CC},"Miscellaneous",{cond})'
        if name=="Overhead": return f"N({OH})*Measurement!{'QR'[period]}{tot}"
        cat={"Material Cost":"Material","Labour Cost":"Labour","Machinery Cost used":"Machinery"}[name]
        sh,cc,rt,tt=RS[cat]; return f"'{sh}'!{L(cc+1+2*period)}{tt}"
    DIRECT=3
    for i in range(NI+1):
        r=I0+i; isun=(i==NI)
        if isun:
            c(dcba,r,1,None); c(dcba,r,2,"Unallocated (no executed work)",color="C00000")
        else:
            itemcols(dcba,r,i); dcba.cell(r,3).value=None
        if not isun and i not in ACT:
            c(dcba,r,pf+7,f"=BOQ!D{I0+i}",fmt=Q)
            continue
        for p in (0,1):
            if not isun:
                c(dcba,r,3+p,f"=Measurement!{'OP'[p]}{I0+i}",fmt=M); c(dcba,r,5+p,f"=Measurement!{'QR'[p]}{I0+i}",fmt=M)
            else: c(dcba,r,3+p,None); c(dcba,r,5+p,None)
        for j in range(len(COSTS)):
            for p in (0,1):
                k=7+2*j+p; ex=f"{L(5+p)}"
                if j<DIRECT:
                    f="="+cost_ref(j,r,None if isun else i,p)
                elif isun:
                    f=f"=IF({ex}${tot}=0,{total_of(j,p)},0)"
                else:   # በተሠራው ዋጋ ድርሻ ይከፋፈላል
                    f=f"=IF({ex}${tot}=0,0,{total_of(j,p)}*{ex}{r}/{ex}${tot})"
                c(dcba,r,k,f,fmt=M)
        for p in (0,1):
            cost_sum="+".join(f"{L(7+2*j+p)}{r}" for j in range(len(COSTS)))
            indirect="+".join(f"{L(7+2*j+p)}{r}" for j in range(DIRECT,len(COSTS)))
            if isun:    # ያልተመደበ የማሽነሪ ወጪ (ለምሳሌ ቀላል ተሽከርካሪ)
                c(dcba,r,pf+p,None)
                req=f"'{RS['Machinery'][0]}'!{L(RS['Machinery'][1]+1+2*p)}{RS['Machinery'][2]+i}"
            else:
                req="+".join(f"'{RS[x][0]}'!{L(RS[x][1]+2*p)}{RS[x][2]+i}" for x in ("Labour","Material","Machinery"))
                period=on(CK) if p==0 else upto(CK)
                for n_ in OUTSIDE:
                    req+=f'+SUMIFS({CA},{CI},$A{r},{CC},"Machinery",{CN},"{n_}",{period})'
                # Planned = Plan ብር − (Plan መጠን × ኖርም ወጪ)
                perunit="+".join(f"N(Norms!{L(c0+m)}{I0+i})*'{RS[cat][0]}'!{L(6+2*m)}$8" for cat,lst,c0 in RES for m in range(len(lst)))
                c(dcba,r,pf+p,f"={L(3+p)}{r}-Measurement!{'FG'[p]}{I0+i}*({perunit})",fmt=M)
            c(dcba,r,pf+2+p,f"={L(5+p)}{r}-({req})-({indirect})",fmt=M)
            c(dcba,r,pf+4+p,f"={L(5+p)}{r}-({cost_sum})",fmt=M)
        c(dcba,r,pf+6,None,**INP)
        c(dcba,r,pf+7,None if isun else f"=BOQ!D{I0+i}",fmt=Q)
    c(dcba,tot,1,None); c(dcba,tot,2,"TOTAL FOR THE PROJECT",bold=True,bg="E2EFDA")
    for k in range(3,pf+6): c(dcba,tot,k,f"=SUM({L(k)}{I0}:{L(k)}{TR})",bold=True,fmt=M,bg="E2EFDA")
    width(dcba,{"A":8,"B":40}); [width(dcba,{L(k):11}) for k in range(3,pf+6)]; width(dcba,{L(pf+6):16})
    dcba.freeze_panes="C8"; page(dcba,"5:7")

    # ---------------- የገቢና ወጪ መስመሮች (ለሳምንታዊ ሰመሪ)
    LINES=[("Income (Executed)",None),("Material","Material"),("Labour","Labour"),("Machinery","Machinery"),("Fuel & Lubricant","Fuel"),("Pipe & Fitting","Pipe & Fitting"),
           ("Staff (Per diem)","Staff"),("Administrative","Administrative"),("Miscellaneous","Miscellaneous"),("Stationery","Stationery"),("Overhead",0)]
    def amount(cat,lo,hi):
        if cat is None: return f'SUMIFS({WEB},{WK},">="&{lo},{WK},"<="&{hi})'
        if cat==0: return f"N({OH})*"+amount(None,lo,hi)
        return f'SUMIFS({CA},{CC},"{cat}",{CK},">="&{lo},{CK},"<="&{hi})'
    ALL = [a for a,_ in LINES] + ["Total Cost","Profit / Loss"]
    Y,MO=f"{MR}!$P$4",f"{MR}!$O$4"
    base=f"({Y}*10000+{MO}*100"
    start=f"IF({MO}=1,({Y}-1)*10000+1226,{Y}*10000+({MO}-1)*100+26)"
    WEEKS=((start,f"{base}+2)"),(f"{base}+3)",f"{base}+9)"),(f"{base}+10)",f"{base}+16)"),(f"{base}+17)",f"{base}+22)"),(f"{base}+23)",f"{base}+25)"))
    # ---------------- በየሺቱ ግርጌ የራሱ ሳምንታዊ ሰመሪ
    WNAMES = ("Week 1 (26–2)","Week 2 (3–9)","Week 3 (10–16)","Week 4 (17–22)","Week 5 (23–25)")
    def span(i):
        a, b = WEEKS[i]
        return a, f"MIN({b},{D_KEY})"
    def wsum(v, key, i, extra=""):
        a, b = span(i)
        return f'IF({a}>{D_KEY},0,SUMIFS({v}{extra},{key},">="&{a},{key},"<="&{b}))'
    def weekly(ws, label, metrics, rows, total=True):
        """metrics: የዓምድ ስሞች፤ rows: (ስም ቀመር, [ለእያንዳንዱ metric fn(ሳምንት) -> (ቀመር, ፎርማት)])"""
        top = ws.max_row + 3; n = len(metrics)
        c(ws,top,2,f"Weekly Summary — {label}",bold=True,box=False,size=11,color="1F4E78")
        head(ws,top+1,2,"Description",top+2,2)
        nw = len(WNAMES)
        for i,w in enumerate(WNAMES + ("Month Total",)):
            k = 3+n*i
            head(ws,top+1,k,w,top+1,k+n-1)
            for m,name in enumerate(metrics): head(ws,top+2,k+m,name)
        r = first = top+3
        for name, fns in rows:
            c(ws,r,2,name)
            for m,fn in enumerate(fns):
                for i in range(nw):
                    f, fmt = fn(i); c(ws,r,3+n*i+m,"="+f,fmt=fmt)
                c(ws,r,3+n*nw+m,"="+"+".join(f"{L(3+n*i+m)}{r}" for i in range(nw)),fmt=fmt,bold=True)
            r += 1
        if total and rows:
            c(ws,r,2,"Total",bold=True,bg="E2EFDA")
            for k in range(3,3+n*(nw+1)):
                # የተለያዩ መለኪያ ያላቸው መጠኖች አይደመሩም፤ ብር ብቻ
                money = "Birr" in metrics[(k-3)%n]
                c(ws,r,k,f"=SUM({L(k)}{first}:{L(k)}{r-1})" if money else None,fmt=M,bold=True,bg="E2EFDA")
        for k in range(3,3+n*(nw+1)):
            if (ws.column_dimensions[L(k)].width or 0) < 14: ws.column_dimensions[L(k)].width = 14

    # Norms ላይ፦ እያንዳንዱ ሥራ በየሳምንቱ የተሠራው መጠን (ለ Req ስሌት)
    for i in range(len(WNAMES)):
        k = NORM_COST_COL+1+i
        head(norm,5,k,f"Executed {WNAMES[i]}",7,k); width(norm,{L(k):18})
        for j in range(NI):
            if j in ACT:
                r = I0+j
                c(norm,r,k,"="+wsum(WE,WK,i,f",{WI},$A{r}"),fmt=Q)

    def by_name(cat, i, v):
        return lambda r_: wsum(v,CK,i,f',{CC},"{cat}",{CN},{r_}')

    for ws,(cat,lst,nc0) in zip((lab,mat,mac),RES):
        rows = []
        for j in range(len(lst)):
            pr = PR[cat][j]; ref = f"Rates!$B${pr}"; ncol = L(nc0+j)
            def req(i, ncol=ncol):
                e = L(NORM_COST_COL+1+i)
                return f"SUMPRODUCT(Norms!${ncol}${I0}:${ncol}${I1},Norms!${e}${I0}:${e}${I1})"
            rows.append((f"={ref}", [
                lambda i, req=req: (req(i), Q),
                lambda i, ref=ref, cat=cat: (by_name(cat,i,CQ)(ref), Q),
                lambda i, req=req, pr=pr: (f"{req(i)}*N(Rates!$D${pr})", M),
                lambda i, ref=ref, cat=cat: (by_name(cat,i,CA)(ref), M)]))
        weekly(ws, ws.title, ["Req.","Used","Req. Birr","Used Birr"], rows)

    rows = []
    for pr in PR["Pipe & Fitting"]:
        ref = f"Rates!$B${pr}"
        if price.cell(pr,2).value:
            rows.append((f"={ref}", [lambda i, v=v, ref=ref, f=f: (by_name("Pipe & Fitting",i,v)(ref), f)
                                     for v,f in ((CRQ,Q),(CQ,Q),(CRA,M),(CA,M))]))
    weekly(pipe, "Pipe & Fitting", ["Req.","Used","Req. Birr","Used Birr"], rows)

    for ws,cat,qname in ((staff,"Staff","Days"),(stat,"Stationery","Qty"),(fuel,"Fuel","Qty")):
        rows = []
        for pr in PR[cat]:
            ref = f"Rates!$B${pr}"
            if price.cell(pr,2).value:
                rows.append((f"={ref}", [lambda i, v=v, ref=ref, f=f, cat=cat: (by_name(cat,i,v)(ref), f)
                                         for v,f in ((CQ,Q),(CA,M))]))
        weekly(ws, ws.title, [qname,"Birr"], rows)

    rows = []
    for j in range(NI):
        if j not in ACT: continue
        ref = f"BOQ!$A${I0+j}"
        rows.append((f'={ref}&" - "&BOQ!$B${I0+j}', [lambda i, v=v, ref=ref, f=f: (wsum(v,WK,i,f",{WI},{ref}"), f)
                     for v,f in ((WP,Q),(WE,Q),(WPB,M),(WEB,M))]))
    weekly(meas, "Measurement", ["Plan Qty","Done Qty","Plan Birr","Done Birr"], rows)

    # Summary ሺት፦ ገቢ፣ ወጪ በዓይነት፣ ትርፍ/ኪሳራ
    top = dcba.max_row + 3
    c(dcba,top,2,"Weekly Summary — Summary",bold=True,box=False,size=11,color="1F4E78")
    head(dcba,top+1,2,"Description (Birr)",top+2,2)
    for i,w in enumerate(WNAMES):
        head(dcba,top+1,3+2*i,w,top+1,4+2*i); head(dcba,top+2,3+2*i,"This week"); head(dcba,top+2,4+2*i,"Until this week")
    first = top+3
    for n,name in enumerate(ALL):
        r = first+n; bold = n==0 or n>=len(LINES)
        c(dcba,r,2,name,bold=bold)
        for i,(a,b) in enumerate(WEEKS):
            for p in (0,1):
                k = 3+2*i+p; col = L(k)
                if n < len(LINES):
                    f = f"=IF({a}>{D_KEY},0,{amount(LINES[n][1], a if p==0 else '0', f'MIN({b},{D_KEY})')})"
                elif n == len(LINES): f = f"=SUM({col}{first+1}:{col}{first+len(LINES)-1})"
                else: f = f"={col}{first}-{col}{first+len(LINES)}"
                c(dcba,r,k,f,fmt=M,bold=bold)
    for k in range(3,3+2*len(WNAMES)):
        if (dcba.column_dimensions[L(k)].width or 0) < 15: dcba.column_dimensions[L(k)].width = 15

    # ---------------- ወርሃዊ ሰመሪ (Monthly Report)
    nc = NORM_COST_COL
    head(norm,5,nc,"Unit Norm Cost",7,nc); width(norm,{L(nc):16})
    for i in range(NI):
        r = I0+i
        if i not in ACT: continue
        cost = "+".join(f"N({L(k0+m)}{r})*'{RS[cat][0]}'!{L(6+2*m)}$8" for cat,lst,k0 in RES for m in range(len(lst)))
        c(norm,r,nc,"="+(cost or "0"),fmt=M)
    for k,h in ((12,"Unit Norm Cost"),(13,"Plan Cost"),(14,"Executed Norm Cost")): head(lw,1,k,h); width(lw,{L(k):16})
    for r in range(2,NW+2):
        c(lw,r,12,f'=IF(D{r}="",0,IFERROR(INDEX(Norms!${L(nc)}${I0}:${L(nc)}${I1},MATCH(D{r},{ITEMREF},0)),0))',fmt=M)
        c(lw,r,13,f"=N(E{r})*L{r}",fmt=M); c(lw,r,14,f"=N(F{r})*L{r}",fmt=M)
    WPC, WEC = rng(lw,"M",NW), rng(lw,"N",NW)

    mr = wb.create_sheet("Monthly Report", 0); wb.active = 0
    for r,text,size in ((1,"Water Works Corporation",14),(2,"Daily Cost Benefit Analysis Format",12),
                        (3,"MONTHLY REPORT SUMMARY SHEET",12)):
        c(mr,r,1,text,bold=True,box=False,size=size,al="center")
        mr.merge_cells(start_row=r,start_column=1,end_row=r,end_column=12)
    people = d.get("staff") or {}
    d_, m_, y_ = d["date"]
    month = 1 if m_*100+d_ >= 1226 else (m_+1 if d_ >= 26 else m_)
    def line(r, left, right_label, right):
        for a,b in ((1,8),(9,10),(11,12)): mr.merge_cells(start_row=r,start_column=a,end_row=r,end_column=b)
        for k in range(1,13): c(mr,r,k,None,bold=True,size=10)
        for k,v in ((1,left),(9,right_label),(11,right)): mr.cell(r,k).value = v
    line(4, f'="Project Name: "&{MR}!$C$17', "Office Engineer Name", safe(people.get("office_eng","")))
    line(5, safe("P. Manager Name: "+people.get("manager","")), "Report period",
         f'="26/"&IF({MO}=1,12,{MO}-1)&"/"&IF({MO}=1,{Y}-1,{Y})&" - 25/"&{MO}&"/"&{Y}')
    line(6, safe("S. Engineer Name: "+people.get("site_eng","")), "Month", MONTHS[month-1])

    for k,h in ((1,"No."),(2,"Period"),(7,"Expected Profit"),(12,"Remark")): head(mr,7,k,h,8,k)
    for k,h,a,b in ((3,"Income (Birr)","Plan","Executed"),(5,"Expense (Birr)","Plan","Executed"),
                    (8,"Profit (Birr)","Plan","Actual"),(10,"Physical (%)","Plan","Executed")):
        head(mr,7,k,h,7,k+1); head(mr,8,k,a); head(mr,8,k+1,b)

    P2 = '0.00%;-0.00%;""'
    def S_(v, key, lo, hi, extra=""):
        return f'SUMIFS({v},{key},">="&{lo},{key},"<="&{hi}{extra})'
    def fill(r, lo, hi):
        inc = S_(WEB,WK,lo,hi)
        direct = "-".join(S_(CA,CK,lo,hi,f',{CC},"{x}"') for x in ("Labour","Material","Machinery"))
        outside = "".join("+" + S_(CA,CK,lo,hi,f',{CC},"Machinery",{CN},"{n}"') for n in OUTSIDE)
        indirect = f"({S_(CA,CK,lo,hi)}-{direct}{outside}+N({OH})*{inc})"
        for k,f,fmt in ((3,"="+S_(WPB,WK,lo,hi),M), (4,"="+inc,M), (5,"="+S_(WPC,WK,lo,hi),M),
                        (6,f"={S_(CA,CK,lo,hi)}+N({OH})*{inc}",M),
                        (7,f"=IF(D{r}=0,0,D{r}-{S_(WEC,WK,lo,hi)}-{indirect})",M),
                        (8,f"=C{r}-E{r}",M), (9,f"=D{r}-F{r}",M),
                        (10,f"=IF(BOQ!$F${TR+1}=0,0,C{r}/BOQ!$F${TR+1})",P2),
                        (11,f"=IF(BOQ!$F${TR+1}=0,0,D{r}/BOQ!$F${TR+1})",P2)):
            c(mr,r,k,f,fmt=fmt,size=10)
        c(mr,r,12,None,**INP)
    for i,(a,b) in enumerate(WEEKS):
        r = 9+i; c(mr,r,1,i+1,al="center"); c(mr,r,2,f"Week {i+1}",bold=True,size=10); fill(r,a,b)
    c(mr,14,1,None); c(mr,14,2,"THIS MONTH",bold=True,size=10)
    for k in range(3,12): c(mr,14,k,f"=SUM({L(k)}9:{L(k)}13)",bold=True,fmt=P2 if k>9 else M,size=10)
    c(mr,14,12,None,**INP)
    c(mr,15,1,None); c(mr,15,2,"UNTIL PREVIOUS MONTH",bold=True,size=10,wrap=True); fill(15,"0",f"{start}-1")
    c(mr,16,1,None); c(mr,16,2,"TOTAL UP TO THIS MONTH",bold=True,size=10,wrap=True)
    for k in range(3,12): c(mr,16,k,f"={L(k)}14+{L(k)}15",bold=True,fmt=P2 if k>9 else M,size=10,bg="E2EFDA")
    c(mr,16,12,None,**INP)
    for r in range(9,17): mr.row_dimensions[r].height = 28
    width(mr,{"A":6,"B":22,"G":16,"J":10,"K":10,"L":14}); [width(mr,{L(k):16}) for k in (3,4,5,6,8,9)]
    # ---------------- የሪፖርት ግብአቶች (ቢጫ ሕዋሶች)፣ ጠቅላላ ውል እና ፊርማ
    day, mon, year = d["date"]
    for r, label, value, fmt in ((17,"Project Name",safe(d["project"]),None), (18,"Specific Site",safe(d["site"]),None),
                                 (19,"Overhead % (of income)",d["overhead"],"0.0%"), (20,"Report Day (E.C.)",day,None),
                                 (21,"Report Month",mon,None), (22,"Report Year",year,None)):
        c(mr,r,2,label,bold=True,size=10)
        for k in range(3,7): c(mr,r,k,None,fmt=fmt,al="left",size=10,**INP)
        mr.cell(r,3).value = value
        mr.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)
    # የተደበቁ ረዳት ቁልፎች፦ የሪፖርት ቀን፣ የሪፖርት ወር፣ ዓመት
    c(mr,4,14,"=C22*10000+C21*100+C20",color="FFFFFF",box=False)
    c(mr,4,15,"=IF(C21*100+C20>=1226,1,IF(C20>=26,C21+1,C21))",color="FFFFFF",box=False)
    c(mr,4,16,"=C22+IF(C21*100+C20>=1226,1,0)",color="FFFFFF",box=False)
    c(mr,23,2,"Total Contract Amount",bold=True,size=10)
    for k in range(3,7): c(mr,23,k,None,fmt=M,al="left",size=10)
    mr.cell(23,3).value = f"=BOQ!F{TR+1}"
    mr.merge_cells("C23:F23")
    for r,t in ((25,"Prepared by"),(27,"Checked by"),(29,"Approved by")):
        c(mr,r,2,t+": ______________________",box=False,size=10)
    mr.print_area = "A1:L29"
    page(mr,None,1)

    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    try:
        return with_values(wb, buf.getvalue())
    except Exception:
        logging.exception("DCBA: የቀመር ውጤት ማስላት አልተቻለም")
        return buf.getvalue()A (Daily Cost Benefit Analysis) ኤክሴል ማዘጋጃ። ይህ ፋይል ከ bot.py ጎን ይቀመጣል።"""
import io
import logging
import re
import zipfile
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

CATS = ["ሌበር","ማቴሪያል","ማሽነሪ","Pipe & Fitting","ሠራተኛ","ስቴሽነሪ","ነዳጅ","አስተዳደራዊ","ልዩ ልዩ"]
INDIRECT_MONEY = ("አስተዳደራዊ", "ልዩ ልዩ")
LAB = [("Carpenter",1200),("Mason",1200),("Barbender",1200),("Daily Labour",400),("Guard",1200),("Gang Leader",1200),("Water Curing",125),("Mincibet",550),("Fuel Boy",100)]
MAT = [("Cement (qtl)",1460),("Sand (m3)",600),("Gravel (m3)",1610),("Stone (m3)",0),("Water Stopper (m)",3413.4),("Selected Material (m3)",70),("Timber (pcs)",478),("ሌላ 1",None),("ሌላ 2",None)]
MAC = [("Dozer",12800),("Crane Truck",18566.98),("Loader",4148.88),("Compressor Pump",2500),("Dump Truck",8960.01),("Mosa Welding Machine",337),("AC Welding Machine",111),("HDPE Welding Machine",600),("Welding Generator",152),("Light Vehicle",4148.88)]
PIPE = [("Fuel Filter","pcs",3913),("Inner Tube 7.5*16","pcs",3000),("Boots","pcs",4000),("Bushing","pcs",4000),("Benzin","Liter",300)]
STAFF = [("Project Manager",714),("Site Engineer",0),("Office Engineer",714),("Construction Foreman",714),("Store Person",533),("Mobile Cashier",533),("Plumber 1",613),("Driver/Operator",533)]
STAT = [("Note Book","No",65),("Paper","desta",869),("Bic Pen","pen",1086),("Kaki Envelope","Pcs",13),("Printer Toner 59A","No",4173),("Ring","No",286),("Stamp Ink","No",38),("ካርቦን","ቁጥር",690)]
FUEL = [("Fuel","lt",177),("Benzil 1","lt",250),("Benzil 2","lt",150),("Grease","kg",800)]

DEFAULTS = {
    "ሌበር": [(a, "ሰው-ቀን", b) for a, b in LAB], "ማቴሪያል": [(a, "", b) for a, b in MAT if b is not None],
    "ማሽነሪ": [(a, "", b) for a, b in MAC], "Pipe & Fitting": PIPE, "ሠራተኛ": [(a, "No", b) for a, b in STAFF],
    "ስቴሽነሪ": STAT, "ነዳጅ": FUEL, "አስተዳደራዊ": [], "ልዩ ልዩ": [],
}

# ከ Project Staff ፔርዲየም የተወሰዱ ግምቶች (ዋጋዎች ሺት ወይም ሚኒ አፑ ላይ ይቀይሩ)
DEFAULTS["ሌበር"] += [("Plumber", "ሰው-ቀን", 613)]

# የስታንዳርድ ግብአት ስም → DCBA ዓምድ
LABOR_KEYS = (("carpent|አናጢ", "Carpenter"), ("mason|ግንበኛ", "Mason"), ("bar ?bend", "Barbender"),
              (r"^d\.? ?labou?r|daily|የቀን", "Daily Labour"), ("guard|ጥበቃ", "Guard"), ("gang", "Gang Leader"),
              ("curing", "Water Curing"), ("fu[el]{2} ?boy", "Fuel Boy"))
MATERIAL_KEYS = (("cement|ሲሚንቶ", "Cement (qtl)"), ("^sand|river sand|አሸዋ", "Sand (m3)"),
                 ("^(coarse )?gravel|aggregate|ጠጠር", "Gravel (m3)"), ("^stone|ድንጋይ", "Stone (m3)"))
MACHINE_KEYS = {"dozer": "Dozer", "crane": "Crane Truck", "loader": "Loader", "dump truck": "Dump Truck",
                "hdpe welding machine": "HDPE Welding Machine", "light vehicle": "Light Vehicle"}


# ከሌበር (DL) ሙሉ በሙሉ የተወገዱ፤ አጻጻፍ ቢለያይም (ነጥብ፣ ክፍተት) ይያዛሉ
REMOVED_LABOR = re.compile(r"sto?re?keeper|timekeeper|fore?man|mixeroper|mechanic|machineoper|truckmix|"
                           r"batch(ing)?plant|surveyor|lightvd|lightvehicledriver|sh[aoe]+w[aoe]*r?truck|vibratoroper")


def removed_labor(name):
    return bool(REMOVED_LABOR.match(re.sub(r"[^a-z]", "", str(name or "").lower())))


# ከስታንዳርድ ኖርም የማይወሰዱ፦ ነዳጅ፣ ቀላል ተሽከርካሪና ሃንድ ቱል፤ ወጪያቸው በመዝገብ ከውጪ ይገባል።
# ሌሎች ማሽኖች (ኤክስካቫተር፣ ዶዘር፣ ሎደር፣ ሚክሰር...) እንዳሉ ናቸው
OUTSIDE = ("Light Vehicle", "Hand Tools")


def no_norm(cat, name):
    return cat in ("ነዳጅ", "Fuel") or (cat in ("ማሽነሪ", "Machinery")
                                      and bool(re.match(r"(light ?vehicle|hand ?tools)", name.lower())))


def thickness_m(text):
    """ውፍረት በሜትር፤ ካልተጻፈ ወይም ክልል (10-15ሳ.ሜ) ከሆነ None"""
    t = " ".join(str(text or "").lower().split())
    num, unit = r"(?<![\d.\-])(\d+(?:\.\d+)?)", r"\s*(cm|mm|ሳ\.?ሜ|ሚ\.?ሜ)"
    for pat in (num + unit + r"\.?\s*thick", r"(?:\bt\s*=|thickness(?: of)?|thk\.?|ውፍረት)\s*:?\s*" + num + unit,
                "^" + num + unit):
        m = re.search(pat, t)
        if m:
            return float(m.group(1)) / (1000 if m.group(2).startswith(("mm", "ሚ")) else 100)
    return None


def area_factor(it, norms):
    """በ m² የተጻፈ ኮንክሪት የ m³ ኖርም ከያዘ ውፍረቱን ይመልሳል፤ አለበለዚያ 1"""
    unit = re.sub(r"[ .^]", "", match_norm(it.get("unit")))
    text = match_norm(it.get("description"))
    if unit != "m2" or match_kind(text) != "concrete":
        return 1
    # ሲሚንቶ ≥1.4 ኩንታል ከሆነ ኖርሙ ገና ለ 1 m³ ነው (በእጅ ለ m² የገባ ኖርም አይባዛም)
    per_m3 = any(("cement" in k[1].lower() or "ሲሚንቶ" in k[1]) and (v or 0) >= 1.4 for k, v in norms.items())
    return (thickness_m(text) or 1) if per_m3 else 1


def without_removed(d):
    """የተወገዱትን ከኖርምና (የሌበር ስሞችን) ከወጪ መዝገብ ያወጣል"""
    lab = ("ሌበር", "Labour")
    items = []
    for it in d["items"]:
        norms = {k: v for k, v in it["norms"].items()
                 if not no_norm(*k) and not (k[0] in lab and removed_labor(k[1]))}
        f = area_factor(it, norms)
        if f != 1:
            norms = {k: v * f for k, v in norms.items()}
        items.append({**it, "norms": norms})
    return {**d, "items": items,
            "cost": [r for r in d["cost"] if not (r[4] in lab and removed_labor(r[5]))]}


def map_resource(category, name, unit):
    """(ምድብ, ስም, መለኪያ, ማባዣ) ወይም None"""
    cat = {"labor": "ሌበር", "material": "ማቴሪያል", "machine": "ማሽነሪ", "fuel": "ነዳጅ"}.get(category)
    if not cat:
        return None
    low = " ".join(str(name).lower().split())
    u = re.sub(r"[\s.^]", "", str(unit or "").lower()).replace("³", "3")
    if cat == "ሌበር":
        if removed_labor(name):
            return None
        for pat, col in LABOR_KEYS:
            if re.search(pat, low):
                return cat, col, "ሰው-ቀን", 1
    elif cat == "ማቴሪያል":
        for pat, col in MATERIAL_KEYS:
            if re.search(pat, low):
                if col.startswith("Cement"):
                    if u in ("qt", "qtl", "quintal", "ኩንታል"):
                        return cat, col, "qtl", 1
                    if u in ("kg", "ኪግ"):
                        return cat, col, "qtl", 0.01
                elif u == "m3":
                    return cat, col, "m3", 1
                break
    elif cat == "ማሽነሪ":
        col = MACHINE_KEYS.get(re.sub(r"\s*\(.*\)", "", low))
        if col:
            return cat, col, unit or "", 1
    elif low.startswith("fuel"):
        return cat, "Fuel", "lt", 1
    for col, _, _ in DEFAULTS[cat]:
        if col.lower() == low:
            return cat, col, unit, 1
    return cat, str(name)[:60], unit or "", 1


def merged_rates(d):
    """ነባሪ ዋጋዎች + በመዝገብና በስታንዳርድ የመጡ ስሞች። በመዝገብ የገባ የመጨረሻ ዋጋ ይቀድማል።"""
    d = without_removed(d)
    out = {cat: [list(x) for x in DEFAULTS[cat]] for cat in DEFAULTS}
    index = {(cat, x[0]): x for cat in out for x in out[cat]}
    def add(cat, name, unit):
        if (cat, name) not in index:
            index[(cat, name)] = [name, unit, None]
            out.setdefault(cat, []).append(index[(cat, name)])
        return index[(cat, name)]
    for it in d["items"]:
        for (cat, name) in it["norms"]:
            add(cat, name, (d.get("units") or {}).get((cat, name), ""))
    for row in d["cost"]:
        cat, name, price = row[4], row[5], row[7]
        entry = add(cat, name, "")
        if price:
            entry[2] = price
    return out


def safe(v):
    """ተጠቃሚ የጻፈው ጽሑፍ እንደ ቀመር እንዳይሠራ"""
    if isinstance(v, str) and v.startswith(("=", "+", "-", "@")):
        return " " + v
    return v


def pad(lst, n, blank):
    return lst + [blank] * (n - len(lst))


thin = Side(style="thin", color="808080"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
def st(x, bold=False, bg=None, fmt=None, color="000000", al=None, wrap=False, box=True, size=9):
    x.font = Font(name="Arial", bold=bold, color=color, size=size)
    if bg: x.fill = PatternFill("solid", fgColor=bg)
    if fmt: x.number_format = fmt
    if box: x.border = BOX
    x.alignment = Alignment(horizontal=al, vertical="center", wrap_text=wrap)
def c(ws, r, col, v=None, **k):
    x = ws.cell(r, col, v); st(x, **k); return x
def head(ws, r1, c1, v, r2=None, c2=None):
    r2, c2 = r2 or r1, c2 or c1
    for r in range(r1, r2+1):
        for k in range(c1, c2+1): st(ws.cell(r, k), True, "D9E1F2", al="center", wrap=True)
    ws.cell(r1, c1).value = v
    if (r1, c1) != (r2, c2): ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
INP = dict(bg="FFF2CC", color="0000FF")
# ዜሮ የሆነ ሕዋስ ባዶ ይታያል
M = '#,##0.00;(#,##0.00);""'; Q = '#,##0.##;-#,##0.##;""'; P = '0.0%;-0.0%;""'
def width(ws, d):
    for k, v in d.items(): ws.column_dimensions[k].width = v
def page(ws, title_rows=None, tall=0):
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = tall
    if title_rows: ws.print_title_rows = title_rows


# ---------------- የቀመር ውጤቶችን ፋይሉ ውስጥ ማስቀመጥ
# openpyxl ቀመርን ብቻ ይጽፋል፤ ቴሌግራም/ስልክ/Protected View ቀመር ስለማያሰሉ ሽቶቹ ባዶ ይታያሉ።
# ስለዚህ build() የሚጠቀምባቸውን ተግባራት እዚህ አስልተን ውጤታቸውን ከቀመሩ ጎን እናስቀምጣለን።
TOKEN = re.compile(r"""\s*(?:
    (?P<str>"(?:[^"]|"")*")
  | (?P<ref>(?:(?:'[^']+'|[^\W\d][\w]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)
  | (?P<func>[A-Z]+)\(
  | (?P<num>\d+(?:\.\d+)?)
  | (?P<op><>|<=|>=|[-+*/&=<>(),])
)""", re.X)
PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4}


class XErr(Exception):
    pass


def _parse(formula):
    toks, pos = [], 0
    while pos < len(formula):
        m = TOKEN.match(formula, pos)
        if not m:
            raise ValueError("unknown formula: " + formula)
        toks.append((m.lastgroup, m.group(m.lastgroup)))
        pos = m.end()
    i = 0

    def expr(level=1):
        nonlocal i
        left = atom()
        while i < len(toks) and toks[i][0] == "op" and PREC.get(toks[i][1], 0) >= level:
            op = toks[i][1]; i += 1
            left = ("op", op, left, expr(PREC[op] + 1))
        return left

    def atom():
        nonlocal i
        kind, val = toks[i]; i += 1
        if kind == "num":
            return ("val", float(val))
        if kind == "str":
            return ("val", val[1:-1].replace('""', '"'))
        if kind == "ref":
            return ("ref", val)
        if kind == "func":
            args = []
            while toks[i][1] != ")":
                args.append(expr())
                if toks[i][1] == ",":
                    i += 1
            i += 1
            return ("fn", val, args)
        if val == "(":
            e = expr(); i += 1
            return e
        if val == "-":
            return ("op", "-", ("val", 0.0), atom())
        raise ValueError("unknown formula: " + formula)

    return expr()


def _num(v):
    if v is None:
        return 0.0
    if isinstance(v, str):
        try:
            return float(v)
        except ValueError:
            raise XErr("#VALUE!")
    return float(v)


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _compare(op, a, b):
    if a is None:
        a = "" if isinstance(b, str) else 0.0
    if b is None:
        b = "" if isinstance(a, str) else 0.0
    ka = (1, a.lower()) if isinstance(a, str) else (0, float(a))
    kb = (1, b.lower()) if isinstance(b, str) else (0, float(b))
    return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]


def _matches(v, crit):
    op = "="
    if isinstance(crit, str):
        m = re.match(r"(<=|>=|<>|<|>|=)(.*)$", crit, re.S)
        if m:
            op, crit = m.groups()
            try:
                crit = float(crit)
            except ValueError:
                pass
    if isinstance(crit, str):
        return isinstance(v, str) and _compare(op, v, crit)
    if isinstance(v, (int, float)):
        return _compare(op, v, 0.0 if crit is None else crit)
    return False


def formula_values(wb):
    """{(ሽት, ሕዋስ): ውጤት} ለእያንዳንዱ ቀመር"""
    from openpyxl.utils.cell import range_boundaries
    sheets = {ws.title: {x.coordinate: x.value for row in ws.iter_rows() for x in row if x.value is not None}
              for ws in wb.worksheets}
    done, parsed, ranges, found = {}, {}, {}, {}

    def cell(sheet, ref):
        key = (sheet, ref)
        if key in done:
            return done[key]
        v = sheets[sheet].get(ref)
        if v is None:
            return None
        if isinstance(v, str) and v.startswith("="):
            try:
                if v not in parsed:
                    parsed[v] = _parse(v[1:])
                v = run(parsed[v], sheet)
                if v is None:
                    v = 0.0
            except XErr as e:
                v = e
        elif isinstance(v, int):
            v = float(v)
        done[key] = v
        return v

    def split(ref, sheet):
        if "!" in ref:
            sheet, ref = ref.rsplit("!", 1)
            sheet = sheet.strip("'")
        return sheet, ref.replace("$", "")

    def area(node, sheet):
        sheet, ref = split(node[1], sheet)
        key = (sheet, ref)
        if key not in ranges:
            c1, r1, c2, r2 = range_boundaries(ref)
            ranges[key] = [cell(sheet, f"{L(k)}{r}") for r in range(r1, r2 + 1) for k in range(c1, c2 + 1)]
        return key, ranges[key]

    def scalar(v):
        if isinstance(v, XErr):
            raise v
        return v

    def run(node, sheet):
        kind = node[0]
        if kind == "val":
            return node[1]
        if kind == "ref":
            s, r = split(node[1], sheet)
            return scalar(cell(s, r))
        if kind == "op":
            op, a, b = node[1], run(node[2], sheet), run(node[3], sheet)
            if op == "&":
                return _text(a) + _text(b)
            if op in ("+", "-", "*", "/"):
                a, b = _num(a), _num(b)
                if op == "/" and b == 0:
                    raise XErr("#DIV/0!")
                return a + b if op == "+" else a - b if op == "-" else a * b if op == "*" else a / b
            return _compare(op, a, b)
        name, args = node[1], node[2]
        if name == "IF":
            return run(args[1], sheet) if run(args[0], sheet) else (run(args[2], sheet) if len(args) > 2 else False)
        if name == "IFERROR":
            try:
                return run(args[0], sheet)
            except XErr:
                return run(args[1], sheet)
        if name == "SUM":
            total = 0.0
            for a in args:
                vals = area(a, sheet)[1] if a[0] == "ref" else [run(a, sheet)]
                total += sum(scalar(v) for v in vals if isinstance(v, (float, XErr)))
            return total
        if name in ("MIN", "MAX"):
            vals = []
            for a in args:
                vals += [scalar(v) for v in area(a, sheet)[1] if isinstance(v, (float, XErr))] if a[0] == "ref" else [_num(run(a, sheet))]
            return (min if name == "MIN" else max)(vals) if vals else 0.0
        if name == "SUMPRODUCT":
            cols = [area(a, sheet)[1] for a in args]
            total = 0.0
            for row in zip(*cols):
                p = 1.0
                for v in row:
                    v = scalar(v)
                    p *= v if isinstance(v, float) else 0.0
                total += p
            return total
        if name == "SUMIFS":
            skey, values = area(args[0], sheet)
            hits = None
            for k in range(1, len(args), 2):
                rkey, rng_vals = area(args[k], sheet)
                crit = run(args[k + 1], sheet)
                key = (rkey, type(crit).__name__, crit)
                if key not in found:
                    found[key] = {n for n, v in enumerate(rng_vals) if _matches(v, crit)}
                hits = found[key] if hits is None else hits & found[key]
                if not hits:
                    return 0.0
            return sum(values[n] for n in hits if isinstance(values[n], float))
        if name == "MATCH":
            what = run(args[0], sheet)
            for n, v in enumerate(area(args[1], sheet)[1]):
                if v is not None and _compare("=", v, what):
                    return float(n + 1)
            raise XErr("#N/A")
        if name == "INDEX":
            return scalar(area(args[0], sheet)[1][int(_num(run(args[1], sheet))) - 1])
        if name == "N":
            v = run(args[0], sheet)
            return float(v) if isinstance(v, (float, bool)) else 0.0
        if name == "ISNUMBER":
            try:
                return isinstance(run(args[0], sheet), float)
            except XErr:
                return False
        if name == "OR":
            return any([run(a, sheet) for a in args])
        raise ValueError("unknown function: " + name)

    return {(title, ref): cell(title, ref) for title, cells in sheets.items()
            for ref, v in cells.items() if isinstance(v, str) and v.startswith("=")}


def with_values(wb, content):
    """በ openpyxl በተጻፈው ፋይል ውስጥ የቀመሮቹን ውጤት ያስገባል"""
    values = formula_values(wb)
    pat = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v\s*(?:/>|>\s*</v>)</c>', re.S)
    titles = {f"xl/worksheets/sheet{i}.xml": ws.title for i, ws in enumerate(wb.worksheets, 1)}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(content)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            title = titles.get(item.filename)
            if title:
                def put(m):
                    ref, attrs, f = m.groups()
                    v = values[(title, ref)]
                    if isinstance(v, XErr):
                        t, text = ' t="e"', str(v)
                    elif isinstance(v, bool):
                        t, text = ' t="b"', "1" if v else "0"
                    elif isinstance(v, str):
                        t, text = ' t="str"', escape(v)
                    else:
                        t, text = "", repr(v)
                    return f'<c r="{ref}"{attrs}{t}><f>{f}</f><v>{text}</v></c>'
                data = pat.sub(put, data.decode("utf-8")).encode("utf-8")
            dst.writestr(item, data)
    return out.getvalue()


EN = {'ሌበር': 'Labour', 'ማቴሪያል': 'Material', 'ማሽነሪ': 'Machinery', 'Pipe & Fitting': 'Pipe & Fitting', 'ሠራተኛ': 'Staff', 'ስቴሽነሪ': 'Stationery', 'ነዳጅ': 'Fuel', 'አስተዳደራዊ': 'Administrative', 'ልዩ ልዩ': 'Miscellaneous'}
WORDS = {"ሰው-ቀን": "man-day", "ካርቦን": "Carbon paper", "ቁጥር": "No", "ሌላ 1": "Other 1", "ሌላ 2": "Other 2"}
MONTHS = ["መስከረም","ጥቅምት","ኅዳር","ታኅሣሥ","ጥር","የካቲት","መጋቢት","ሚያዝያ","ግንቦት","ሰኔ","ሐምሌ","ነሐሴ"]
def tr(x):
    return WORDS.get(x, x)


# ================ BOQ ሥራ ስም → ስታንዳርድ ኮድ ማዛመጃ
STD_PREFIX = "AWWCE-"


def match_norm(s):
    s = " ".join(str(s or "").lower().split())
    return s.replace("³", "3").replace("²", "2")


GRADE = r"(?<!/)\b(?:c|grade|m) ?-? ?(\d{1,2})\b"


def match_kind(t):
    """በመግለጫው ላይ መጀመሪያ የተጠቀሰው ሥራ ይወስናል፦
    "C-25 concrete ... fill into formwork" ኮንክሪት ነው፤ "formwork for C-25 concrete" ፎርምወርክ ነው"""
    found = []
    for order, (kind, pat) in enumerate((
        ("formwork", r"form ?-?work|shutter|ፎርም ?ወርክ"),
        # "reinforced concrete" ኮንክሪት እንጂ ብረት አይደለም
        ("rebar", r"reinf(?!\w*\.? +(?:cement +)?(?:c ?-? ?\d\d +)?concrete)|re-?bar|deformed bar|ፌሮ"),
        ("hardcore", r"hard ?-?cor|ሃርድ ?ኮር|ሀርድ ?ኮር"),
        ("masonry", r"mason|ግንብ"),
        ("hcb", r"\bh[cb]{2}\b|hollow"),
        ("plaster", r"plaster|ልስን"),
        ("pipe", r"pipe|fitting|ቧንቧ"),
        ("concrete", r"concrete(?! +(?:pipes?|hollow|blocks?)\b)|ኮንክሪት|አርማታ|(?<!/)\bc ?-? ?\d{1,2}\b"),
        ("other", r"paint|\btil(?:e|ing)|pointing|render|screed|glaz|excavat|ቀለም|ቁፋሮ"),
    )):
        m = re.search(pat, t)
        if m:
            found.append((m.start(), order, kind))
    kind = min(found)[2] if found else None
    return None if kind == "other" else kind


def match_height(t):
    """'low' (≤3ሜ / ሰብ ስትራክቸር)፣ 'high'፣ ወይም None"""
    if re.search(r"above (the )?ground (level|floor)? ?slab", t):
        return None
    if re.search(r"above|super|\bover\b|>\s*=?\s*[23]|3\s*-\s*8|በላይ", t):
        return "high"
    if re.search(r"below|sub[ -]?struct|under|<\s*=?\s*[23]|0\s*-\s*3|up ?to|በታች|ድረስ", t):
        return "low"
    return None


def match_pick(codes, why):
    codes = [STD_PREFIX + c for c in codes]
    return (codes[0] if len(codes) == 1 else None), codes, why


def match_formwork(t):
    off = bool(re.search(r"dismant|remov|strik|ማፍረስ|መፍታት", t))
    if re.search(r"column|ኮለም|ምሰሶ", t):
        m = ("002-05", "002-06")
    elif re.search(r"ground beam|grade beam|footing|foundation|መሠረት|መሰረት", t):
        m = ("002-03", "002-04")
    elif re.search(r"lint[el]{2}|beam|ቢም", t):
        m = ("002-07", "002-08")
    elif re.search(r"wall|reservoir|ግድግዳ", t):
        m = ("002-14", "002-15")
    elif re.search(r"ground (floor )?slab", t):
        m = ("002-01", "002-02")
    elif re.search(r"slab|ስላብ", t):
        if "steel panel" in t:
            return match_pick([] if off else ["002-11"], "ስላብ፣ ስቲል ፓነል")
        m = ("002-12", "002-13") if "sheet metal" in t else ("002-09", "002-10")
    else:
        return match_pick([], "ፎርምወርክ፦ አባሉ (column/beam/slab/wall) አልተጠቀሰም")
    return match_pick([m[off]], "ፎርምወርክ" + (" ማፍረስ" if off else ""))


def match_concrete(t):
    if re.search(r"lean|1\s*:\s*4\s*:\s*8|\bc ?-? ?[57]\b", t):
        return match_pick(["004-01"], "ሊን ኮንክሪት")
    found = re.search(GRADE, t)
    if found:
        g = int(found.group(1))
    else:      # ግሬድ ካልተጻፈ በሚክስ ሬሾ (ስታንዳርዱ ላይ እንዳለው)
        ratio = re.sub(r"\s", "", t)
        g = next((v for k, v in (("1:3:6", 10), ("1:2:4", 15), ("1:2:3", 20)) if k in ratio), None)
    if g is None:
        return match_pick([], "ኮንክሪት፦ ግሬድ (C-..) አልተጠቀሰም")
    h = match_height(t)
    vertical = bool(re.search(r"column|wall|reservoir|ኮለም|ግድግዳ|ምሰሶ", t))
    elevated = bool(re.search(r"suspended|roof|(first|second|third|fourth|upper|1st|2nd|3rd|4th) floor", t))
    if h is None and re.search(r"footing|foundation|grade beam|ground beam|መሠረት|መሰረት", t):
        h = "low"
    elif h is None and elevated:
        h = "high"
    floor = (bool(re.search(r"floor|slab on|ground slab|ወለል", t))
             and not (vertical or elevated or re.search(r"beam|ቢም|footing|stair", t)))
    why = f"ኮንክሪት C-{g}"

    if re.search(r"kg ?/ ?m3|ኪ\.?ግ|batch|truck mix", t):      # ባቺንግ ፕላንት ተከታታይ
        series = {20: (["004-15", "004-16"], ["004-17"]),
                  25: (["004-18", "004-19", "004-20"], ["004-21"]),
                  30: (["004-22"], ["004-23"]),
                  35: (["004-24"], ["004-24"])}.get(g)
        if not series:
            return match_pick([], why + "፦ በስታንዳርዱ የለም")
        low, high = series
        return match_pick(high if h == "high" else low if h == "low" else list(dict.fromkeys(low + high)), why)

    if g in (10, 15, 20):
        return match_pick([{10: "004-02", 15: "004-03", 20: "004-04"}[g]], why)
    series = {25: ("004-05", "004-06", ["004-07"]),
              30: ("004-08", "004-09", ["004-10", "004-11"]),
              35: ("004-12", "004-13", ["004-14"])}.get(g)
    if not series:
        return match_pick([], why + "፦ በስታንዳርዱ የለም")
    fl, low, high = series
    if floor:
        return match_pick([fl], why + "፣ ወለል")
    if h == "low":
        return match_pick([low], why + "፣ ዝቅተኛ ከፍታ")
    if h == "high":
        if g == 30 and re.search(r"(>|above)\s*=?\s*3", t):
            return match_pick(["004-11"], why + "፣ >3ሜ")
        if g == 30 and re.search(r"(>|above)\s*=?\s*2", t):
            return match_pick(["004-10"], why + "፣ >2ሜ")
        return match_pick(high, why + "፣ ከፍ ያለ")
    return match_pick([low, *high] if vertical else [fl, low, *high], why + "፦ ከፍታ/አባል ይምረጡ")


def match_hardcore(t):
    nums = [int(n) for n in re.findall(r"(\d{2})(?=\s*(?:cm|ሳ\.?ሜ|-|up))", t)]
    if nums and 20 <= min(nums) and max(nums) <= 25:
        return match_pick(["005-17"], "ሃርድኮር 20-25ሳ.ሜ")
    if nums and 30 <= min(nums) and max(nums) <= 40:
        return match_pick(["005-18"], "ሃርድኮር 30-40ሳ.ሜ")
    return match_pick(["005-17", "005-18"], "ሃርድኮር፦ ውፍረት ይምረጡ")


def match_rebar(t):
    dias = (6, 8, 10, 12, 14, 16, 20, 24, 32)
    m = re.search(r"(?:ø|#|φ|dia\.?|diameter)\s*-?\s*(\d{1,2})(?!\d)", t)
    if not m or int(m.group(1)) not in dias:
        return match_pick([], "ብረት፦ ዲያሜትር አልተጠቀሰም")
    i, h = dias.index(int(m.group(1))), match_height(t)
    low, high = f"003-{i + 1:02d}", f"003-{i + 10:02d}"
    return match_pick([high] if h == "high" else [low] if h == "low" else [low, high], f"ብረት Ø{m.group(1)}")


MATCH_RULES = {"formwork": match_formwork, "concrete": match_concrete, "hardcore": match_hardcore, "rebar": match_rebar}
MATCH_UNITS = {"formwork": "m2", "concrete": "m3", "hardcore": "m2", "rebar": "kg"}


def match_method(t):
    if re.search(r"by (?:\w+ )?(machine|machinery|excavator|dozer|loader|gr[e]?ader)|using (?:\w+ )?(machine|excavator|dozer|loader)|በማሽን", t):
        return "machine"
    if re.search(r"by (?:hand )?labou?r|manual|by hand|በሰው", t):
        return "labor"
    return None


def match_std(description, unit="", items=()):
    """(code ወይም None, አማራጮች, ምክንያት)። items = standard.json ["items"]"""
    t = match_norm(description)
    kind = match_kind(t)
    u = re.sub(r"[ .^]", "", match_norm(unit))
    if kind in MATCH_RULES:
        if kind == "concrete" and u == "m2":
            thick = thickness_m(t)
            if not thick:
                return None, [], "ኮንክሪት በ m²፦ ውፍረቱ አልተጠቀሰም"
            code, codes, why = match_concrete(t)
            return code, codes, f"{why}፣ m² × {thick:g} ሜ ውፍረት"
        if u and u != MATCH_UNITS[kind]:
            return None, [], f"መለኪያ አይገጥምም፦ {kind} {MATCH_UNITS[kind]} ነው፣ BOQ ላይ {unit}"
        return MATCH_RULES[kind](t)
    # ሌሎች ሥራዎች፦ ከተመሳሳይ ዓይነት ውስጥ ብቻ በቃላት ተመሳሳይነት፤ ምርጫው የተጠቃሚ ነው
    words = lambda s: set(re.findall(r"[a-z0-9.:/]+|[\u1200-\u137f]+", match_norm(s)))
    a, scored = words(t), []
    method = match_method(t)
    for it in items:
        if method and match_method(match_norm(it["name"])) not in (None, method):
            continue
        if match_kind(match_norm(it["name"])) != kind or (u and re.sub(r"[ .^]", "", match_norm(it["unit"])) != u):
            continue
        b = words(it["name"])
        score = len(a & b) / len(a | b) if a | b else 0
        if score >= 0.25:
            scored.append((score, it["code"]))
    codes = [c for _, c in sorted(scored, reverse=True)[:5]]
    exact = [it["code"] for it in items if match_norm(it["name"]) == t]
    if len(exact) == 1:
        return exact[0], exact, "ስሙ በትክክል ይገጥማል"
    return None, codes, "ከአማራጮቹ ይምረጡ" if codes else "አልተገኘም"


def build(d):
    """d: project, site, overhead, date(ቀን,ወር,ዓ.ም), contract, items, work, cost, units, staff(አማራጭ)"""
    d = without_removed(d)
    # ኮድ ላይ ትርፍ ክፍተት ካለ ወይም ቁጥር ሆኖ ከመጣ አይገጥምም፤ ቶታሎቹ ዜሮ (ባዶ) ይሆናሉ
    code = lambda v: v if v is None else str(v).strip()
    d = {**d, "items": [{**it, "item_no": code(it["item_no"])} for it in d["items"]],
         "work": [(*r[:3], code(r[3]), *r[4:]) for r in d["work"]],
         "cost": [(*r[:3], code(r[3]), *r[4:]) for r in d["cost"]]}
    ITEMS = d["items"]
    NI = len(ITEMS) + 5; I0 = 8; I1 = I0 + NI - 1; TR = I1 + 1
    wb = Workbook()
    names = ["Summary","Measurement","Labor","Material","Machinery","Pipe & Fitting",
             "Project Staff","Stationery","Fuel & Lubricant","No Standard","Work Log","Cost Log","Norms","BOQ","Rates"]
    S = {n: wb.create_sheet(n) for n in names}; wb.remove(wb["Sheet"])
    dcba, meas, lab, mat, mac, pipe, staff, stat, fuel, lw, lc, norm, boq, price = [v for k, v in S.items() if k != "No Standard"]
    MR = "'Monthly Report'"                      # ግብአቶቹ (ፕሮጀክት፣ ሳይት፣ ኦቨርሄድ፣ ቀን) እዚህ ሺት ላይ ናቸው
    D_KEY = f"{MR}!$N$4"                       # የሪፖርት ቀን ቁልፍ
    def title(ws, sub, datecol):
        c(ws,1,1,"Water Works Corporation", bold=True, box=False, size=12)
        c(ws,2,1,"Daily Cost Benefit Analysis Format — "+sub, bold=True, box=False, size=11)
        c(ws,3,1,f'="Project Name: "&{MR}!$C$17', bold=True, box=False)
        c(ws,4,1,f'="Specific Site: "&{MR}!$C$18', bold=True, box=False)
        c(ws,4,datecol,f'="Date: "&{MR}!$C$20&" / "&{MR}!$C$21&" / "&{MR}!$C$22', bold=True, box=False)

    # ---------------- ዋጋዎች
    cat_rates = {EN[k]: [(tr(n), tr(u), v) for n,u,v in rows] for k,rows in merged_rates(d).items()}
    active = {r[3] for r in d["work"]} | {r[3] for r in d["cost"]}
    ACT = {i for i, it in enumerate(ITEMS) if it["item_no"] in active}
    used_res = {(EN.get(k, k), tr(n)) for it in ITEMS for (k, n) in it["norms"]}
    used_res |= {(EN.get(r[4], r[4]), tr(r[5])) for r in d["cost"]}
    worked = {r[3] for r in d["work"] if r[5]}
    # ኖርም የሌለው የተሠራ ሥራ ካለ "No Standard" ላይ ማንኛውንም ግብአት ለመምረጥ ሁሉም ዓምዶች ይቀራሉ
    need_all = any(not it["norms"] and it["item_no"] in worked for it in ITEMS)
    NCOL = {}
    for cat in ("Labour", "Material", "Machinery"):
        cat_rates[cat].sort(key=lambda x: (cat, x[0]) not in used_res)
        n_used = sum((cat, x[0]) in used_res for x in cat_rates[cat])
        NCOL[cat] = len(cat_rates[cat]) if need_all else max(1, n_used)
    def block(cat, minimum):
        lst = [tuple(x) for x in cat_rates[cat]]
        return pad(lst, max(minimum, len(lst)), (None, None, None))
    GROUPS = [("Labour",block("Labour",0)), ("Material",block("Material",0)), ("Machinery",block("Machinery",0)),
              ("Pipe & Fitting",block("Pipe & Fitting",25)), ("Staff",block("Staff",20)),
              ("Stationery",block("Stationery",20)), ("Fuel",block("Fuel",10))]
    for k,h in enumerate(["Category","Name","Unit","Unit Price","Key","Qty (Staff)"],1): head(price,1,k,h)
    r = 2; PR = {}
    for cat, items in GROUPS:
        PR[cat] = []
        for name, unit, val in items:
            c(price,r,1,cat); c(price,r,2,safe(name),**INP); c(price,r,3,safe(unit),**INP); c(price,r,4,val,fmt=M,**INP)
            c(price,r,5,f'=IF(B{r}="","",A{r}&"|"&B{r})', color="808080")
            if cat == "Staff": c(price,r,6,1 if name else None,**INP)
            PR[cat].append(r); r += 1
    PEND = r-1
    width(price, {"A":16,"B":28,"C":10,"D":14,"E":34,"F":14}); price.freeze_panes="A2"

    # ---------------- BOQ
    for k,h in enumerate(["Item No.","Work Description","Unit","Qty","Unit Rate","Amount","Weightage"],1): head(boq,7,k,h)
    c(boq,1,1,"All BOQ items", bold=True, box=False, size=11)
    for i in range(NI):
        r = I0+i; it = ITEMS[i] if i < len(ITEMS) else None
        it = it and {**it, "item_no": safe(it["item_no"]), "description": safe(it["description"]), "unit": safe(it["unit"])}
        c(boq,r,1,it and it["item_no"],**INP); c(boq,r,2,it and it["description"],**INP); c(boq,r,3,it and it["unit"],**INP)
        c(boq,r,4,it and it["qty"],fmt=Q,**INP); c(boq,r,5,it and it["rate"],fmt=M,**INP)
        c(boq,r,6,f"=D{r}*E{r}",fmt=M); c(boq,r,7,f"=IF($F${TR+1}=0,0,F{r}/$F${TR+1})",fmt=P)
    c(boq,TR+1,2,"Total contract amount (all BOQ)",bold=True); c(boq,TR+1,6,d["contract"],bold=True,fmt=M)
    width(boq, {"A":9,"B":70,"C":7,"D":11,"E":12,"F":15,"G":11}); boq.freeze_panes="C8"
    ITEMREF = f"BOQ!$A${I0}:$A${I1}"
    def itemcols(ws, r, i):
        br = I0+i
        for k,col in enumerate("ABC",1): c(ws,r,k,f'=IF(BOQ!{col}{br}="","",BOQ!{col}{br})', wrap=False)

    # ---------------- መዝገቦች
    # ኖርም የሌላቸው የተሠሩ ሥራዎች፦ "No Standard" ሉህ ላይ Req እና Used ይሞላሉ
    done_codes = {row[3] for row in d["work"] if row[5]}
    missing = [(i, it) for i, it in enumerate(ITEMS) if not it["norms"] and it["item_no"] in done_codes]
    FILL = [(i, it, cat) for i, it in missing for cat in ("Labour","Material","Machinery") for _ in range(3)]
    NW, NC = len(d["work"]) + 200, len(d["cost"]) + 300 + len(FILL)
    def keyf(r): return f'=IF(OR(A{r}="",B{r}="",C{r}=""),"",C{r}*10000+B{r}*100+A{r})'
    for k,h in enumerate(["Day","Month","Year","Item No.","Plan Qty","Executed Qty","Key","Unit Rate","Plan Birr","Executed Birr","Note"],1): head(lw,1,k,h)
    for r in range(2,NW+2):
        for k in (1,2,3,4,5,6,11): c(lw,r,k,None,**INP)
        lw.cell(r,4).number_format="@"
        c(lw,r,7,keyf(r),color="808080")
        c(lw,r,8,f'=IF(D{r}="","",IFERROR(INDEX(BOQ!$E${I0}:$E${I1},MATCH(D{r},{ITEMREF},0)),"No code"))',fmt=M)
        c(lw,r,9,f'=IF(ISNUMBER(H{r}),N(E{r})*H{r},0)',fmt=M); c(lw,r,10,f'=IF(ISNUMBER(H{r}),N(F{r})*H{r},0)',fmt=M)
    width(lw, {"A":6,"B":6,"C":7,"D":11,"E":12,"F":13,"G":11,"H":12,"I":14,"J":14,"K":30}); lw.freeze_panes="A2"
    for k,h in enumerate(["Day","Month","Year","Item No. (if any)","Category","Name","Used Qty","Price (manual, optional)","Req (Pipe only)","Key","Price","Used Birr","Req Birr (Pipe)"],1): head(lc,1,k,h)
    for r in range(2,NC+2):
        for k in range(1,10): c(lc,r,k,None,**INP)
        lc.cell(r,4).number_format="@"
        c(lc,r,10,keyf(r),color="808080")
        c(lc,r,11,f'=IF(E{r}="","",IF(H{r}<>"",H{r},IFERROR(INDEX(Rates!$D$2:$D${PEND},MATCH(E{r}&"|"&F{r},Rates!$E$2:$E${PEND},0)),0)))',fmt=M)
        c(lc,r,12,f'=IF(J{r}="",0,N(G{r})*N(K{r}))',fmt=M); c(lc,r,13,f'=IF(J{r}="",0,N(I{r})*N(K{r}))',fmt=M)
    dv = DataValidation(type="list", formula1='"'+",".join(EN.values())+'"', allow_blank=True); lc.add_data_validation(dv); dv.add(f"E2:E{NC+1}")
    width(lc, {"A":6,"B":6,"C":7,"D":13,"E":15,"F":26,"G":11,"H":17,"I":13,"J":11,"K":12,"L":14,"M":14}); lc.freeze_panes="A2"
    def rng(ws, col, n): return f"'{ws.title}'!${col}$2:${col}${n+1}"
    WK, WI, WP, WE, WPB, WEB = [rng(lw,x,NW) for x in "GDEFIJ"]
    CK, CI, CC, CN, CQ, CRQ, CA, CRA = [rng(lc,x,NC) for x in "JDEFGILM"]
    def upto(k): return f'{k},"<="&{D_KEY}'
    def on(k): return f'{k},{D_KEY}'

    # ---------------- ኖርም
    RES, c0 = [], 4
    for cat in ("Labour","Material","Machinery"):
        lst = [x[0] for x in cat_rates[cat][:NCOL[cat]]]; RES.append((cat, lst, c0)); c0 += len(lst)
    NORM_COST_COL = c0                          # ከመጨረሻው ግብአት ቀጥሎ ያለው ዓምድ
    c(norm,1,1,"Norms: resources per 1 unit of work (Req = executed qty × norm).", bold=True, color="C00000", box=False, size=11)
    for k,h in enumerate(["Item No.","Work Description","Unit"],1): head(norm,5,k,h,7,k)
    for cat, lst, c0 in RES:
        head(norm,5,c0,cat,5,c0+len(lst)-1)
        for j,n in enumerate(lst):
            head(norm,6,c0+j,f"=Rates!B{PR[cat][j]}",7,c0+j); width(norm,{L(c0+j):11})
    for i in range(NI):
        r=I0+i; itemcols(norm,r,i)
        if i not in ACT: continue
        for cat,lst,c0 in RES:
            for j in range(len(lst)): c(norm,r,c0+j,None,fmt='0.###',**INP)
    for i,it in enumerate(ITEMS):
        for (cat,name),v in it["norms"].items():
            for cc,lst,c0 in RES:
                if cc==EN.get(cat,cat) and tr(name) in lst: norm.cell(I0+i, c0+lst.index(tr(name))).value = v
    width(norm,{"A":9,"B":45,"C":6}); norm.freeze_panes="D8"

    for r,row in enumerate(d["work"],2):
        day,mon,yr,item,plan,done = row
        for k,v in zip((1,2,3,4,5,6),(day,mon,yr,safe(item),plan or None,done or None)): lw.cell(r,k).value=v
    for r,row in enumerate(d["cost"],2):
        day,mon,yr,item,cat,name,qty,pr_,req = row
        for k,v in zip(range(1,10),(day,mon,yr,safe(item),EN.get(cat,cat),safe(tr(name)),qty,pr_,req)): lc.cell(r,k).value=v

    # ---------------- No Standard (በእጅ የሚሞላ)
    ns = S["No Standard"]
    c(ns,1,1,"ስታንዳርድ የሌላቸው ሥራዎች፦ ቢጫ ሕዋሶችን ይሙሉ (የሪፖርቱ ቀን Required እና Used)። ስም ከዝርዝሩ ይምረጡ።", bold=True, box=False, color="C00000", size=11)
    for k,h in enumerate(["Item No.","Work Description","Category","Name","Unit","Executed Qty","Required Qty","Used Qty","Price (optional)","Check"],1): head(ns,3,k,h)
    names_dv = DataValidation(type="list", formula1=f"Rates!$B$2:$B${PEND}", allow_blank=True); ns.add_data_validation(names_dv)
    cat_dv = DataValidation(type="list", formula1='"Labour,Material,Machinery"', allow_blank=True); ns.add_data_validation(cat_dv)
    base_row = len(d["cost"]) + 2
    for n,(i,it,cat) in enumerate(FILL):
        r, lr, br = 4+n, base_row+n, I0+i
        c(ns,r,1,safe(it["item_no"])); c(ns,r,2,safe(it["description"])); c(ns,r,3,cat,**INP)
        c(ns,r,4,None,**INP); c(ns,r,5,None,**INP); c(ns,r,6,f"=Measurement!J{br}",fmt=Q)
        for k,fmt in ((7,Q),(8,Q),(9,M)): c(ns,r,k,None,fmt=fmt,**INP)
        c(ns,r,10,f'=IF(D{r}="",IF(G{r}&H{r}="","","Name?"),"OK")')
        cat_dv.add(f"C{r}"); names_dv.add(f"D{r}")
        ref = f"'No Standard'!"
        for k,v in zip((1,2,3), d["date"]): lc.cell(lr,k).value = v
        for k,col in ((4,"A"),(5,"C"),(6,"D"),(7,"H"),(8,"I")):
            lc.cell(lr,k).value = f'=IF({ref}H{r}="","",{ref}{col}{r})'
            lc.cell(lr,k).number_format = "General"
    if not FILL: c(ns,4,1,"ሁሉም የተሠሩ ሥራዎች ኖርም አላቸው።", box=False)
    width(ns,{"A":12,"B":50,"C":13,"D":26,"E":10,"F":13,"G":14,"H":12,"I":15,"J":8}); ns.freeze_panes="C4"
    nsr = lambda col: f"'No Standard'!${col}$4:${col}${3+max(len(FILL),1)}"
    for i,it in missing:                  # የተሞላው Required → Norms (ለ 1 መለኪያ)
        r = I0+i; base = f"IF(Measurement!J{r}>0,Measurement!J{r},Measurement!K{r})"
        for cat,lst,c0 in RES:
            for j,name in enumerate(lst):
                col = L(c0+j)
                norm.cell(r,c0+j).value = f'=IF({base}=0,0,SUMIFS({nsr("G")},{nsr("A")},$A{r},{nsr("C")},"{cat}",{nsr("D")},{col}$6)/{base})'

    # ---------------- Measurement
    title(meas,"Physical Work Progress (Measurement Certificate)",16)
    H=[("Item No.",1),("Work Description",2),("Unit",3),("Qty",4),("Weightage",5)]
    for h,k in H: head(meas,5,k,h,7,k)
    head(meas,5,6,"Plan & Progress in Quantity",5,13); head(meas,5,14,"Unit Rate",7,14); head(meas,5,15,"Plan & Progress in Birr",5,18)
    for k,h in ((6,"Plan"),(8,"Plan %"),(10,"Achievement"),(12,"Achievement %")): head(meas,6,k,h,6,k+1)
    head(meas,6,15,"Plan",6,16); head(meas,6,17,"Achievement",6,18)
    for k in (6,8,10,12,15,17): head(meas,7,k,"This Day"); head(meas,7,k+1,"Until this Day")
    for i in range(NI):
        r=I0+i; br=I0+i; itemcols(meas,r,i)
        blank=f'$A{r}=""'
        def f(k,expr,fmt): c(meas,r,k,f'=IF({blank},0,{expr})',fmt=fmt)
        f(4,f"BOQ!D{br}",Q); f(5,f"BOQ!G{br}",P)
        if i not in ACT:
            f(14,f"BOQ!E{br}",M)
            continue
        f(6,f"SUMIFS({WP},{WI},$A{r},{on(WK)})",Q); f(7,f"SUMIFS({WP},{WI},$A{r},{upto(WK)})",Q)
        f(10,f"SUMIFS({WE},{WI},$A{r},{on(WK)})",Q); f(11,f"SUMIFS({WE},{WI},$A{r},{upto(WK)})",Q)
        for k,sc in ((8,"F"),(9,"G"),(12,"J"),(13,"K")): f(k,f"IF(D{r}=0,0,{sc}{r}/D{r})",P)
        f(14,f"BOQ!E{br}",M)
        for k,sc in ((15,"F"),(16,"G"),(17,"J"),(18,"K")): f(k,f"{sc}{r}*N{r}",M)
    c(meas,TR+1,2,"TOTAL FOR THE PROJECT",bold=True)
    for k in (15,16,17,18): c(meas,TR+1,k,f"=SUM({L(k)}{I0}:{L(k)}{I1})",bold=True,fmt=M)
    width(meas,{"A":8,"B":45,"C":6,"D":10,"E":9,"N":11,"O":12,"P":13,"Q":12,"R":13})
    for k in range(6,14): width(meas,{L(k):9})
    meas.freeze_panes="D8"; page(meas,"5:7")

    # ---------------- Labor / Material / Machinery
    RS = {}
    for ws,(cat,lst,nc0),label in ((lab,RES[0],"Labor utilization (Labor sheet)"),(mat,RES[1],"Material utilization"),(mac,RES[2],"Machinery utilization (Machinery sheet)")):
        n=len(lst); first_c=6; until_c=first_c+2*n; cost_c=until_c+2*n; end=cost_c+4
        title(ws,label,cost_c)
        for k,h in enumerate(["Item No.","Work Description","Unit","BOQ Qty","Quantity Executed"],1): head(ws,5,k,h,7,k)
        head(ws,5,first_c,f"{cat} Utilization (This Day)",5,until_c-1)
        head(ws,5,until_c,f"{cat} Utilization (Until This Day)",5,cost_c-1)
        head(ws,5,cost_c,f"{cat} Cost",5,cost_c+3); head(ws,5,end,"Remark",7,end)
        head(ws,6,cost_c,"This day",6,cost_c+1); head(ws,6,cost_c+2,"Until This day",6,cost_c+3)
        for k,h in enumerate(["Req.","Used","Req.","Used"]): head(ws,7,cost_c+k,h); width(ws,{L(cost_c+k):13})
        c(ws,8,5,"Rate",bold=True,al="right")
        for k in (1,2,3,4): c(ws,8,k,None)
        for j in range(n):
            pc=first_c+2*j; head(ws,6,pc,f"=Rates!B{PR[cat][j]}",6,pc+1); head(ws,7,pc,"Req."); head(ws,7,pc+1,"Used")
            c(ws,8,pc,f"=N(Rates!D{PR[cat][j]})",bold=True,fmt=M,al="center"); c(ws,8,pc+1,None); ws.merge_cells(start_row=8,start_column=pc,end_row=8,end_column=pc+1)
            width(ws,{L(pc):8,L(pc+1):8})
            uc=until_c+2*j; head(ws,6,uc,f"=Rates!B{PR[cat][j]}",6,uc+1); head(ws,7,uc,"Req."); head(ws,7,uc+1,"Used")
            c(ws,8,uc,f"=N(Rates!D{PR[cat][j]})",bold=True,fmt=M,al="center"); c(ws,8,uc+1,None); ws.merge_cells(start_row=8,start_column=uc,end_row=8,end_column=uc+1)
            width(ws,{L(uc):9,L(uc+1):9})
        top=I0+1; last=top+NI-1; unas=last+1; tot=unas+1
        for i in range(NI):
            r=top+i; br=I0+i; itemcols(ws,r,i)
            c(ws,r,4,f"=BOQ!D{br}",fmt=Q)
            if i not in ACT: continue
            c(ws,r,5,f"=Measurement!J{br}",fmt=Q)
            for j in range(n):
                pc=first_c+2*j; nl=L(nc0+j)
                c(ws,r,pc,f"=$E{r}*N(Norms!{nl}{br})",fmt=Q)
                c(ws,r,pc+1,f'=IF($A{r}="",0,SUMIFS({CQ},{CI},$A{r},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{on(CK)}))',fmt=Q)
                uc=until_c+2*j
                c(ws,r,uc,f"=Measurement!K{br}*N(Norms!{nl}{br})",fmt=Q)
                c(ws,r,uc+1,f'=IF($A{r}="",0,SUMIFS({CQ},{CI},$A{r},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{upto(CK)}))',fmt=Q)
            rate_sum="+".join(f"N(Norms!{L(nc0+j)}{br})*{L(first_c+2*j)}$8" for j in range(n))
            c(ws,r,cost_c,"="+"+".join(f"{L(first_c+2*j)}{r}*{L(first_c+2*j)}$8" for j in range(n)),fmt=M)
            c(ws,r,cost_c+1,f'=IF($A{r}="",0,SUMIFS({CA},{CI},$A{r},{CC},"{cat}",{on(CK)}))',fmt=M)
            c(ws,r,cost_c+2,f"=Measurement!K{br}*({rate_sum})",fmt=M)
            c(ws,r,cost_c+3,f'=IF($A{r}="",0,SUMIFS({CA},{CI},$A{r},{CC},"{cat}",{upto(CK)}))',fmt=M)
            c(ws,r,end,None,**INP)
        c(ws,unas,2,"Not assigned to an item",color="C00000")
        c(ws,unas,cost_c+1,f'=SUMIFS({CA},{CC},"{cat}",{on(CK)})-SUM({L(cost_c+1)}{top}:{L(cost_c+1)}{last})',fmt=M)
        c(ws,unas,cost_c+3,f'=SUMIFS({CA},{CC},"{cat}",{upto(CK)})-SUM({L(cost_c+3)}{top}:{L(cost_c+3)}{last})',fmt=M)
        c(ws,tot,2,"TOTAL FOR THE PROJECT",bold=True)
        # የእያንዳንዱ ግብአት መጠን፦ በአይተም ያልተመደበ + ጠቅላላ ድምር
        for j in range(n):
            for start,when in ((first_c,on(CK)),(until_c,upto(CK))):
                k=start+2*j; used_col=L(k+1)
                c(ws,unas,k+1,f'=SUMIFS({CQ},{CC},"{cat}",{CN},Rates!$B${PR[cat][j]},{when})-SUM({used_col}{top}:{used_col}{last})',fmt=Q)
                for col in (k,k+1): c(ws,tot,col,f"=SUM({L(col)}{top}:{L(col)}{unas})",bold=True,fmt=Q)
        for k in range(cost_c,cost_c+4): c(ws,tot,k,f"=SUM({L(k)}{top}:{L(k)}{unas})",bold=True,fmt=M)
        width(ws,{"A":8,"B":40,"C":6,"D":11,"E":11,L(end):16}); ws.freeze_panes="F9"; page(ws,"5:8")
        RS[cat]=(ws.title,cost_c,top,tot)

    # ---------------- Pipe & Fitting
    title(pipe,"Pipe and Fitting Cost utilization sheet",10)
    for k,h in enumerate(["No.","Description","Unit","Unit Price"],1): head(pipe,5,k,h,7,k)
    head(pipe,5,5,"Pipe and Fitting Qty",5,8); head(pipe,5,9,"Pipe and Fitting Cost",5,12)
    for k in (5,7,9,11): head(pipe,6,k,"This day" if k in (5,9) else "Until This day",6,k+1); head(pipe,7,k,"Req."); head(pipe,7,k+1,"Used")
    for i,pr in enumerate(PR["Pipe & Fitting"]):
        r=8+i; c(pipe,r,1,i+1)
        for k,col in ((2,"B"),(3,"C")): c(pipe,r,k,f'=IF(Rates!{col}{pr}="","",Rates!{col}{pr})')
        c(pipe,r,4,f"=N(Rates!D{pr})",fmt=M)
        for k,src_,cond,fmt in ((5,CRQ,on(CK),Q),(6,CQ,on(CK),Q),(7,CRQ,upto(CK),Q),(8,CQ,upto(CK),Q),(9,CRA,on(CK),M),(10,CA,on(CK),M),(11,CRA,upto(CK),M),(12,CA,upto(CK),M)):
            c(pipe,r,k,f'=IF($B{r}="",0,SUMIFS({src_},{CC},"Pipe & Fitting",{CN},$B{r},{cond}))',fmt=fmt)
    pt=8+len(PR["Pipe & Fitting"]); c(pipe,pt,2,"TOTAL FOR THE PROJECT",bold=True)
    for k in range(9,13): c(pipe,pt,k,f"=SUM({L(k)}8:{L(k)}{pt-1})",bold=True,fmt=M)
    width(pipe,{"A":6,"B":30,"C":8,"D":12}); [width(pipe,{L(k):11}) for k in range(5,13)]; pipe.freeze_panes="E8"; page(pipe,"5:7")

    # ---------------- Staff / Stationery / Fuel
    def simple(ws,cat,label,heads,kind):
        title(ws,label,7)
        for k,h in enumerate(heads,1): head(ws,6,k,h,7,k)
        for i,pr in enumerate(PR[cat]):
            r=8+i; c(ws,r,1,i+1); c(ws,r,2,f'=IF(Rates!B{pr}="","",Rates!B{pr})'); c(ws,r,3,f'=IF(Rates!C{pr}="","",Rates!C{pr})')
            sq=lambda src_,cond: f'IF($B{r}="",0,SUMIFS({src_},{CC},"{cat}",{CN},$B{r},{cond}))'
            if kind=="staff":
                c(ws,r,4,f"=N(Rates!F{pr})",fmt=Q); c(ws,r,5,"="+sq(CQ,on(CK)),fmt=Q); c(ws,r,6,f"=N(Rates!D{pr})",fmt=M)
                c(ws,r,7,"="+sq(CA,on(CK)),fmt=M); c(ws,r,8,"="+sq(CA,upto(CK)),fmt=M)
            else:
                c(ws,r,4,f"=N(Rates!D{pr})",fmt=M); c(ws,r,5,"="+sq(CQ,on(CK)),fmt=Q); c(ws,r,6,"="+sq(CQ,upto(CK)),fmt=Q)
                c(ws,r,7,"="+sq(CA,on(CK)),fmt=M); c(ws,r,8,"="+sq(CA,upto(CK)),fmt=M)
            c(ws,r,9,None,**INP)
        t=8+len(PR[cat]); c(ws,t,2,"Grand Total",bold=True)
        for k in (7,8): c(ws,t,k,f"=SUM({L(k)}8:{L(k)}{t-1})",bold=True,fmt=M)
        width(ws,{"A":6,"B":28,"C":8,"D":12,"E":14,"F":14,"G":14,"H":15,"I":16}); ws.freeze_panes="C8"; page(ws,"6:7")
        return t
    stf=simple(staff,"Staff","Project Staff",["S.No.","Title","Unit","Qty","Working Day (This day)","Daily Perdiem","Total cost This day","Until This day","Remark"],"staff")
    stt=simple(stat,"Stationery","Stationery and Other cost",["S.No.","Title","Unit","Unit Price","Qty This day","Qty Until This day","Price This day","Price Until This day","Remark"],"q")
    fut=simple(fuel,"Fuel","Project Fuel & Lubricant utilization",["Sr.No","Lub.","Unit","Unit cost","Qty This day","Qty Until This day","Cost This day","Until This day","Remark"],"q")

    # ---------------- DCBA (ዋና ሰመሪ)
    title(dcba,"Summary",24)
    for k,h in ((1,"Item No."),(2,"Work Description")): head(dcba,5,k,h,7,k)
    head(dcba,5,3,"Plan & Progress in Birr",5,6); head(dcba,6,3,"Plan (Birr)",6,4); head(dcba,6,5,"Executed (Birr)",6,6)
    COSTS=["Material Cost","Labour Cost","Machinery Cost used","Fuel and Lubricant Cost","Pipe and Fitting Cost Used","Staff cost used","Project Administrative Cost","Miscellaneous Cost Used","Stationery Cost","Overhead"]
    head(dcba,5,7,"Costs in Birr",5,6+2*len(COSTS))
    for j,n in enumerate(COSTS): head(dcba,6,7+2*j,n,6,8+2*j)
    pf=7+2*len(COSTS)
    head(dcba,5,pf,"Profit / Loss in Birr",5,pf+5); head(dcba,6,pf,"Planned Profit",6,pf+1); head(dcba,6,pf+2,"Expected",6,pf+3); head(dcba,6,pf+4,"Actual",6,pf+5)
    head(dcba,5,pf+6,"Remark",7,pf+6); head(dcba,5,pf+7,"BOQ Qty",7,pf+7)
    for k in range(3,pf+6): head(dcba,7,k,"This day" if (k-3)%2==0 else "Until this day")
    unas=TR; tot=TR+1
    OH=f"{MR}!$C$19"
    def cost_ref(j,r,i,period):   # period 0=this day, 1=until
        name=COSTS[j]
        if name in ("Material Cost","Labour Cost","Machinery Cost used"):
            cat={"Material Cost":"Material","Labour Cost":"Labour","Machinery Cost used":"Machinery"}[name]
            sh,cc,rt,tt=RS[cat]; return f"'{sh}'!{L(cc+1+2*period)}{rt+i}" if i is not None else f"'{sh}'!{L(cc+1+2*period)}{rt+NI}"
        return None
    def total_of(j,period):
        name=COSTS[j]
        cond = on(CK) if period==0 else upto(CK)
        if name=="Pipe and Fitting Cost Used": return f"'Pipe & Fitting'!{'J' if period==0 else 'L'}{pt}"
        if name=="Staff cost used": return f"'Project Staff'!{'GH'[period]}{stf}"
        if name=="Stationery Cost": return f"Stationery!{'GH'[period]}{stt}"
        if name=="Fuel and Lubricant Cost": return f"'Fuel & Lubricant'!{'GH'[period]}{fut}"
        if name=="Project Administrative Cost": return f'SUMIFS({CA},{CC},"Administrative",{cond})'
        if name=="Miscellaneous Cost Used": return f'SUMIFS({CA},{CC},"Miscellaneous",{cond})'
        if name=="Overhead": return f"N({OH})*Measurement!{'QR'[period]}{tot}"
        cat={"Material Cost":"Material","Labour Cost":"Labour","Machinery Cost used":"Machinery"}[name]
        sh,cc,rt,tt=RS[cat]; return f"'{sh}'!{L(cc+1+2*period)}{tt}"
    DIRECT=3
    for i in range(NI+1):
        r=I0+i; isun=(i==NI)
        if isun:
            c(dcba,r,1,None); c(dcba,r,2,"Unallocated (no executed work)",color="C00000")
        else:
            itemcols(dcba,r,i); dcba.cell(r,3).value=None
        if not isun and i not in ACT:
            c(dcba,r,pf+7,f"=BOQ!D{I0+i}",fmt=Q)
            continue
        for p in (0,1):
            if not isun:
                c(dcba,r,3+p,f"=Measurement!{'OP'[p]}{I0+i}",fmt=M); c(dcba,r,5+p,f"=Measurement!{'QR'[p]}{I0+i}",fmt=M)
            else: c(dcba,r,3+p,None); c(dcba,r,5+p,None)
        for j in range(len(COSTS)):
            for p in (0,1):
                k=7+2*j+p; ex=f"{L(5+p)}"
                if j<DIRECT:
                    f="="+cost_ref(j,r,None if isun else i,p)
                elif isun:
                    f=f"=IF({ex}${tot}=0,{total_of(j,p)},0)"
                else:   # በተሠራው ዋጋ ድርሻ ይከፋፈላል
                    f=f"=IF({ex}${tot}=0,0,{total_of(j,p)}*{ex}{r}/{ex}${tot})"
                c(dcba,r,k,f,fmt=M)
        for p in (0,1):
            cost_sum="+".join(f"{L(7+2*j+p)}{r}" for j in range(len(COSTS)))
            indirect="+".join(f"{L(7+2*j+p)}{r}" for j in range(DIRECT,len(COSTS)))
            if isun:    # ያልተመደበ የማሽነሪ ወጪ (ለምሳሌ ቀላል ተሽከርካሪ)
                c(dcba,r,pf+p,None)
                req=f"'{RS['Machinery'][0]}'!{L(RS['Machinery'][1]+1+2*p)}{RS['Machinery'][2]+i}"
            else:
                req="+".join(f"'{RS[x][0]}'!{L(RS[x][1]+2*p)}{RS[x][2]+i}" for x in ("Labour","Material","Machinery"))
                period=on(CK) if p==0 else upto(CK)
                for n_ in OUTSIDE:
                    req+=f'+SUMIFS({CA},{CI},$A{r},{CC},"Machinery",{CN},"{n_}",{period})'
                # Planned = Plan ብር − (Plan መጠን × ኖርም ወጪ)
                perunit="+".join(f"N(Norms!{L(c0+m)}{I0+i})*'{RS[cat][0]}'!{L(6+2*m)}$8" for cat,lst,c0 in RES for m in range(len(lst)))
                c(dcba,r,pf+p,f"={L(3+p)}{r}-Measurement!{'FG'[p]}{I0+i}*({perunit})",fmt=M)
            c(dcba,r,pf+2+p,f"={L(5+p)}{r}-({req})-({indirect})",fmt=M)
            c(dcba,r,pf+4+p,f"={L(5+p)}{r}-({cost_sum})",fmt=M)
        c(dcba,r,pf+6,None,**INP)
        c(dcba,r,pf+7,None if isun else f"=BOQ!D{I0+i}",fmt=Q)
    c(dcba,tot,1,None); c(dcba,tot,2,"TOTAL FOR THE PROJECT",bold=True,bg="E2EFDA")
    for k in range(3,pf+6): c(dcba,tot,k,f"=SUM({L(k)}{I0}:{L(k)}{TR})",bold=True,fmt=M,bg="E2EFDA")
    width(dcba,{"A":8,"B":40}); [width(dcba,{L(k):11}) for k in range(3,pf+6)]; width(dcba,{L(pf+6):16})
    dcba.freeze_panes="C8"; page(dcba,"5:7")

    # ---------------- የገቢና ወጪ መስመሮች (ለሳምንታዊ ሰመሪ)
    LINES=[("Income (Executed)",None),("Material","Material"),("Labour","Labour"),("Machinery","Machinery"),("Fuel & Lubricant","Fuel"),("Pipe & Fitting","Pipe & Fitting"),
           ("Staff (Per diem)","Staff"),("Administrative","Administrative"),("Miscellaneous","Miscellaneous"),("Stationery","Stationery"),("Overhead",0)]
    def amount(cat,lo,hi):
        if cat is None: return f'SUMIFS({WEB},{WK},">="&{lo},{WK},"<="&{hi})'
        if cat==0: return f"N({OH})*"+amount(None,lo,hi)
        return f'SUMIFS({CA},{CC},"{cat}",{CK},">="&{lo},{CK},"<="&{hi})'
    ALL = [a for a,_ in LINES] + ["Total Cost","Profit / Loss"]
    Y,MO=f"{MR}!$P$4",f"{MR}!$O$4"
    base=f"({Y}*10000+{MO}*100"
    start=f"IF({MO}=1,({Y}-1)*10000+1226,{Y}*10000+({MO}-1)*100+26)"
    WEEKS=((start,f"{base}+2)"),(f"{base}+3)",f"{base}+9)"),(f"{base}+10)",f"{base}+16)"),(f"{base}+17)",f"{base}+25)"))
    # ---------------- በየሺቱ ግርጌ የራሱ ሳምንታዊ ሰመሪ
    WNAMES = ("Week 1 (26–2)","Week 2 (3–9)","Week 3 (10–16)","Week 4 (17–25)")
    def span(i):
        a, b = WEEKS[i]
        return a, f"MIN({b},{D_KEY})"
    def wsum(v, key, i, extra=""):
        a, b = span(i)
        return f'IF({a}>{D_KEY},0,SUMIFS({v}{extra},{key},">="&{a},{key},"<="&{b}))'
    def weekly(ws, label, metrics, rows, total=True):
        """metrics: የዓምድ ስሞች፤ rows: (ስም ቀመር, [ለእያንዳንዱ metric fn(ሳምንት) -> (ቀመር, ፎርማት)])"""
        top = ws.max_row + 3; n = len(metrics)
        c(ws,top,2,f"Weekly Summary — {label}",bold=True,box=False,size=11,color="1F4E78")
        head(ws,top+1,2,"Description",top+2,2)
        for i,w in enumerate(WNAMES + ("Month Total",)):
            k = 3+n*i
            head(ws,top+1,k,w,top+1,k+n-1)
            for m,name in enumerate(metrics): head(ws,top+2,k+m,name)
        r = first = top+3
        for name, fns in rows:
            c(ws,r,2,name)
            for m,fn in enumerate(fns):
                for i in range(4):
                    f, fmt = fn(i); c(ws,r,3+n*i+m,"="+f,fmt=fmt)
                c(ws,r,3+n*4+m,"="+"+".join(f"{L(3+n*i+m)}{r}" for i in range(4)),fmt=fmt,bold=True)
            r += 1
        if total and rows:
            c(ws,r,2,"Total",bold=True,bg="E2EFDA")
            for k in range(3,3+n*5):
                # የተለያዩ መለኪያ ያላቸው መጠኖች አይደመሩም፤ ብር ብቻ
                money = "Birr" in metrics[(k-3)%n]
                c(ws,r,k,f"=SUM({L(k)}{first}:{L(k)}{r-1})" if money else None,fmt=M,bold=True,bg="E2EFDA")
        for k in range(3,3+n*5):
            if (ws.column_dimensions[L(k)].width or 0) < 14: ws.column_dimensions[L(k)].width = 14

    # Norms ላይ፦ እያንዳንዱ ሥራ በየሳምንቱ የተሠራው መጠን (ለ Req ስሌት)
    for i in range(4):
        k = NORM_COST_COL+1+i
        head(norm,5,k,f"Executed {WNAMES[i]}",7,k); width(norm,{L(k):18})
        for j in range(NI):
            if j in ACT:
                r = I0+j
                c(norm,r,k,"="+wsum(WE,WK,i,f",{WI},$A{r}"),fmt=Q)

    def by_name(cat, i, v):
        return lambda r_: wsum(v,CK,i,f',{CC},"{cat}",{CN},{r_}')

    for ws,(cat,lst,nc0) in zip((lab,mat,mac),RES):
        rows = []
        for j in range(len(lst)):
            pr = PR[cat][j]; ref = f"Rates!$B${pr}"; ncol = L(nc0+j)
            def req(i, ncol=ncol):
                e = L(NORM_COST_COL+1+i)
                return f"SUMPRODUCT(Norms!${ncol}${I0}:${ncol}${I1},Norms!${e}${I0}:${e}${I1})"
            rows.append((f"={ref}", [
                lambda i, req=req: (req(i), Q),
                lambda i, ref=ref, cat=cat: (by_name(cat,i,CQ)(ref), Q),
                lambda i, req=req, pr=pr: (f"{req(i)}*N(Rates!$D${pr})", M),
                lambda i, ref=ref, cat=cat: (by_name(cat,i,CA)(ref), M)]))
        weekly(ws, ws.title, ["Req.","Used","Req. Birr","Used Birr"], rows)

    rows = []
    for pr in PR["Pipe & Fitting"]:
        ref = f"Rates!$B${pr}"
        if price.cell(pr,2).value:
            rows.append((f"={ref}", [lambda i, v=v, ref=ref, f=f: (by_name("Pipe & Fitting",i,v)(ref), f)
                                     for v,f in ((CRQ,Q),(CQ,Q),(CRA,M),(CA,M))]))
    weekly(pipe, "Pipe & Fitting", ["Req.","Used","Req. Birr","Used Birr"], rows)

    for ws,cat,qname in ((staff,"Staff","Days"),(stat,"Stationery","Qty"),(fuel,"Fuel","Qty")):
        rows = []
        for pr in PR[cat]:
            ref = f"Rates!$B${pr}"
            if price.cell(pr,2).value:
                rows.append((f"={ref}", [lambda i, v=v, ref=ref, f=f, cat=cat: (by_name(cat,i,v)(ref), f)
                                         for v,f in ((CQ,Q),(CA,M))]))
        weekly(ws, ws.title, [qname,"Birr"], rows)

    rows = []
    for j in range(NI):
        if j not in ACT: continue
        ref = f"BOQ!$A${I0+j}"
        rows.append((f'={ref}&" - "&BOQ!$B${I0+j}', [lambda i, v=v, ref=ref, f=f: (wsum(v,WK,i,f",{WI},{ref}"), f)
                     for v,f in ((WP,Q),(WE,Q),(WPB,M),(WEB,M))]))
    weekly(meas, "Measurement", ["Plan Qty","Done Qty","Plan Birr","Done Birr"], rows)

    # Summary ሺት፦ ገቢ፣ ወጪ በዓይነት፣ ትርፍ/ኪሳራ
    top = dcba.max_row + 3
    c(dcba,top,2,"Weekly Summary — Summary",bold=True,box=False,size=11,color="1F4E78")
    head(dcba,top+1,2,"Description (Birr)",top+2,2)
    for i,w in enumerate(WNAMES):
        head(dcba,top+1,3+2*i,w,top+1,4+2*i); head(dcba,top+2,3+2*i,"This week"); head(dcba,top+2,4+2*i,"Until this week")
    first = top+3
    for n,name in enumerate(ALL):
        r = first+n; bold = n==0 or n>=len(LINES)
        c(dcba,r,2,name,bold=bold)
        for i,(a,b) in enumerate(WEEKS):
            for p in (0,1):
                k = 3+2*i+p; col = L(k)
                if n < len(LINES):
                    f = f"=IF({a}>{D_KEY},0,{amount(LINES[n][1], a if p==0 else '0', f'MIN({b},{D_KEY})')})"
                elif n == len(LINES): f = f"=SUM({col}{first+1}:{col}{first+len(LINES)-1})"
                else: f = f"={col}{first}-{col}{first+len(LINES)}"
                c(dcba,r,k,f,fmt=M,bold=bold)
    for k in range(3,11):
        if (dcba.column_dimensions[L(k)].width or 0) < 15: dcba.column_dimensions[L(k)].width = 15

    # ---------------- ወርሃዊ ሰመሪ (Monthly Report)
    nc = NORM_COST_COL
    head(norm,5,nc,"Unit Norm Cost",7,nc); width(norm,{L(nc):16})
    for i in range(NI):
        r = I0+i
        if i not in ACT: continue
        cost = "+".join(f"N({L(k0+m)}{r})*'{RS[cat][0]}'!{L(6+2*m)}$8" for cat,lst,k0 in RES for m in range(len(lst)))
        c(norm,r,nc,"="+(cost or "0"),fmt=M)
    for k,h in ((12,"Unit Norm Cost"),(13,"Plan Cost"),(14,"Executed Norm Cost")): head(lw,1,k,h); width(lw,{L(k):16})
    for r in range(2,NW+2):
        c(lw,r,12,f'=IF(D{r}="",0,IFERROR(INDEX(Norms!${L(nc)}${I0}:${L(nc)}${I1},MATCH(D{r},{ITEMREF},0)),0))',fmt=M)
        c(lw,r,13,f"=N(E{r})*L{r}",fmt=M); c(lw,r,14,f"=N(F{r})*L{r}",fmt=M)
    WPC, WEC = rng(lw,"M",NW), rng(lw,"N",NW)

    mr = wb.create_sheet("Monthly Report", 0); wb.active = 0
    for r,text,size in ((1,"Water Works Corporation",14),(2,"Daily Cost Benefit Analysis Format",12),
                        (3,"MONTHLY REPORT SUMMARY SHEET",12)):
        c(mr,r,1,text,bold=True,box=False,size=size,al="center")
        mr.merge_cells(start_row=r,start_column=1,end_row=r,end_column=12)
    people = d.get("staff") or {}
    d_, m_, y_ = d["date"]
    month = 1 if m_*100+d_ >= 1226 else (m_+1 if d_ >= 26 else m_)
    def line(r, left, right_label, right):
        for a,b in ((1,8),(9,10),(11,12)): mr.merge_cells(start_row=r,start_column=a,end_row=r,end_column=b)
        for k in range(1,13): c(mr,r,k,None,bold=True,size=10)
        for k,v in ((1,left),(9,right_label),(11,right)): mr.cell(r,k).value = v
    line(4, f'="Project Name: "&{MR}!$C$17', "Office Engineer Name", safe(people.get("office_eng","")))
    line(5, safe("P. Manager Name: "+people.get("manager","")), "Report period",
         f'="26/"&IF({MO}=1,12,{MO}-1)&"/"&IF({MO}=1,{Y}-1,{Y})&" - 25/"&{MO}&"/"&{Y}')
    line(6, safe("S. Engineer Name: "+people.get("site_eng","")), "Month", MONTHS[month-1])

    for k,h in ((1,"No."),(2,"Period"),(7,"Expected Profit"),(12,"Remark")): head(mr,7,k,h,8,k)
    for k,h,a,b in ((3,"Income (Birr)","Plan","Executed"),(5,"Expense (Birr)","Plan","Executed"),
                    (8,"Profit (Birr)","Plan","Actual"),(10,"Physical (%)","Plan","Executed")):
        head(mr,7,k,h,7,k+1); head(mr,8,k,a); head(mr,8,k+1,b)

    P2 = '0.00%;-0.00%;""'
    def S_(v, key, lo, hi, extra=""):
        return f'SUMIFS({v},{key},">="&{lo},{key},"<="&{hi}{extra})'
    def fill(r, lo, hi):
        inc = S_(WEB,WK,lo,hi)
        direct = "-".join(S_(CA,CK,lo,hi,f',{CC},"{x}"') for x in ("Labour","Material","Machinery"))
        outside = "".join("+" + S_(CA,CK,lo,hi,f',{CC},"Machinery",{CN},"{n}"') for n in OUTSIDE)
        indirect = f"({S_(CA,CK,lo,hi)}-{direct}{outside}+N({OH})*{inc})"
        for k,f,fmt in ((3,"="+S_(WPB,WK,lo,hi),M), (4,"="+inc,M), (5,"="+S_(WPC,WK,lo,hi),M),
                        (6,f"={S_(CA,CK,lo,hi)}+N({OH})*{inc}",M),
                        (7,f"=IF(D{r}=0,0,D{r}-{S_(WEC,WK,lo,hi)}-{indirect})",M),
                        (8,f"=C{r}-E{r}",M), (9,f"=D{r}-F{r}",M),
                        (10,f"=IF(BOQ!$F${TR+1}=0,0,C{r}/BOQ!$F${TR+1})",P2),
                        (11,f"=IF(BOQ!$F${TR+1}=0,0,D{r}/BOQ!$F${TR+1})",P2)):
            c(mr,r,k,f,fmt=fmt,size=10)
        c(mr,r,12,None,**INP)
    for i,(a,b) in enumerate(WEEKS):
        r = 9+i; c(mr,r,1,i+1,al="center"); c(mr,r,2,f"Week {i+1}",bold=True,size=10); fill(r,a,b)
    c(mr,13,1,None); c(mr,13,2,"THIS MONTH",bold=True,size=10)
    for k in range(3,12): c(mr,13,k,f"=SUM({L(k)}9:{L(k)}12)",bold=True,fmt=P2 if k>9 else M,size=10)
    c(mr,13,12,None,**INP)
    c(mr,14,1,None); c(mr,14,2,"UNTIL PREVIOUS MONTH",bold=True,size=10,wrap=True); fill(14,"0",f"{start}-1")
    c(mr,15,1,None); c(mr,15,2,"TOTAL UP TO THIS MONTH",bold=True,size=10,wrap=True)
    for k in range(3,12): c(mr,15,k,f"={L(k)}13+{L(k)}14",bold=True,fmt=P2 if k>9 else M,size=10,bg="E2EFDA")
    c(mr,15,12,None,**INP)
    for r in range(9,16): mr.row_dimensions[r].height = 28
    width(mr,{"A":6,"B":22,"G":16,"J":10,"K":10,"L":14}); [width(mr,{L(k):16}) for k in (3,4,5,6,8,9)]
    # ---------------- የሪፖርት ግብአቶች (ቢጫ ሕዋሶች)፣ ጠቅላላ ውል እና ፊርማ
    day, mon, year = d["date"]
    for r, label, value, fmt in ((17,"Project Name",safe(d["project"]),None), (18,"Specific Site",safe(d["site"]),None),
                                 (19,"Overhead % (of income)",d["overhead"],"0.0%"), (20,"Report Day (E.C.)",day,None),
                                 (21,"Report Month",mon,None), (22,"Report Year",year,None)):
        c(mr,r,2,label,bold=True,size=10)
        for k in range(3,7): c(mr,r,k,None,fmt=fmt,al="left",size=10,**INP)
        mr.cell(r,3).value = value
        mr.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)
    # የተደበቁ ረዳት ቁልፎች፦ የሪፖርት ቀን፣ የሪፖርት ወር፣ ዓመት
    c(mr,4,14,"=C22*10000+C21*100+C20",color="FFFFFF",box=False)
    c(mr,4,15,"=IF(C21*100+C20>=1226,1,IF(C20>=26,C21+1,C21))",color="FFFFFF",box=False)
    c(mr,4,16,"=C22+IF(C21*100+C20>=1226,1,0)",color="FFFFFF",box=False)
    c(mr,23,2,"Total Contract Amount",bold=True,size=10)
    for k in range(3,7): c(mr,23,k,None,fmt=M,al="left",size=10)
    mr.cell(23,3).value = f"=BOQ!F{TR+1}"
    mr.merge_cells("C23:F23")
    for r,t in ((25,"Prepared by"),(27,"Checked by"),(29,"Approved by")):
        c(mr,r,2,t+": ______________________",box=False,size=10)
    mr.print_area = "A1:L29"
    page(mr,None,1)

    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    try:
        return with_values(wb, buf.getvalue())
    except Exception:
        logging.exception("DCBA: የቀመር ውጤት ማስላት አልተቻለም")
        return buf.getvalue()
