import io, os, subprocess, tempfile, shutil
from decimal import Decimal as D, ROUND_HALF_UP
import fitz, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# code|name|unit|price
RAW = """E01|مخارج البرايز (الأفياش)|نقطة|100
E02|مخارج التيار الخفيف|نقطة|100
E03|مخارج الإنارة|نقطة|100
E04|مفاتيح الإنارة|عدد|50
E05|مخارج التكييف|نقطة|120
E06|التأريض - كابل 50 مم²|عدد|10
E07|لوحة توزيع كهرباء 36 خط|عدد|750
E08|لوحة كهرباء رئيسية|عدد|1500
E09|صواعد الكهرباء|مقطوعية|1000
E10|مخارج القوى (طلمبة + سخانات)|نقطة|120
P01|تأسيس الحمامات|عدد|1500
P01-B|تأسيس الحمامات (دفن)|عدد|2500
P02|تأسيس المغاسل|عدد|500
P03|تأسيس المطبخ|عدد|2500
P04|الخزان الأرضي|عدد|5000
P05|صرف مياه الأمطار|مقطوعية|2500
P06|صرف التكييفات|مقطوعية|2500
P07|صواعد السباكة|مقطوعية|5000"""
PRICES = {c: dict(name=n, unit=u, price=D(p)) for c, n, u, p in (l.split("|") for l in RAW.splitlines())}
SECTIONS = {"E": "أعمال الكهرباء", "P": "أعمال السباكة"}
HEAD = ["م", "وصف البند", "الوحدة", "الكمية", "سعر الوحدة", "الإجمالي"]

def money(x): return D(str(x)).quantize(D("0.01"), ROUND_HALF_UP)

def totals(lines):
    sub = sum((money(l["qty"] * l["price"]) for l in lines), D(0))
    vat = money(sub * D("0.15"))
    return sub, vat, sub + vat

def _below1000(n, fem=False):
    ones = ["", "واحدة" if fem else "واحد", "اثنتان" if fem else "اثنان"] + (
        "ثلاث أربع خمس ست سبع ثماني تسع عشر" if fem else
        "ثلاثة أربعة خمسة ستة سبعة ثمانية تسعة عشرة").split()
    h = ["", "مئة", "مئتان", "ثلاثمئة", "أربعمئة", "خمسمئة", "ستمئة", "سبعمئة", "ثمانمئة", "تسعمئة"]
    tens = "عشرون ثلاثون أربعون خمسون ستون سبعون ثمانون تسعون".split()
    out = [h[n // 100]]; r = n % 100
    if r <= 10: out.append(ones[r])
    elif r < 20:
        first = {11: "إحدى" if fem else "أحد", 12: "اثنتا" if fem else "اثنا"}.get(r, ones[r % 10])
        out.append(first + (" عشرة" if fem else " عشر"))
    else: out += [ones[r % 10], tens[r // 10 - 2]]
    return " و".join(p for p in out if p)

def _int_words(n):
    parts = []
    for size, one, two, few, acc in [(10**6, "مليون", "مليونان", "ملايين", "مليوناً"), (1000, "ألف", "ألفان", "آلاف", "ألفاً")]:
        q, n = divmod(n, size)
        if not q: continue
        r = q % 100
        if q == 1: parts.append(one)
        elif q == 2: parts.append(two)
        else:
            w = _below1000(q).replace("مئتان", "مئتا") if q == 200 else _below1000(q)
            parts.append(w + " " + (few if 3 <= r <= 10 else acc if r >= 11 else one))
    if n: parts.append(_below1000(n))
    return " و".join(parts)

def words(amount):
    r, h = divmod(int(money(amount) * 100), 100)
    m = r % 100
    cur = "ريالات سعودية" if 3 <= m <= 10 else "ريالاً سعودياً" if m >= 11 else "ريال سعودي"
    s = f"{_int_words(r) or 'صفر'} {cur}"
    if h:
        unit = "هللات" if 3 <= h <= 10 else "هللة"
        s += f" و{_below1000(h, True)} {unit}"
    return s + " فقط لا غير"

def excel(lines, meta, floors_rows):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "عرض سعر"
    thin = Side(style="thin"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    def row(vals, bold=False, fill=None):
        ws.append(vals)
        for c in ws[ws.max_row]:
            c.font = Font(name="Arial", bold=bold); c.border = box
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
            if fill: c.fill = PatternFill("solid", fgColor=fill)
        return ws.max_row
    def merged(vals, fmt="#,##0.00"):
        r = row(vals, True); ws.merge_cells(f"A{r}:E{r}"); ws[f"F{r}"].number_format = fmt
        return r
    row(HEAD, True, "D9E2F3"); subs = []; n = 0
    for k, title in SECTIONS.items():
        sec = [l for l in lines if l["section"] == k]
        if not sec: continue
        r = row([title] + [None]*5, True, "EEEEEE"); ws.merge_cells(f"A{r}:F{r}")
        first = r + 1
        for l in sec:
            n += 1; i = ws.max_row + 1
            row([n, l["name"], l["unit"], float(l["qty"]), float(l["price"]), f"=ROUND(D{i}*E{i},2)"])
            ws[f"E{i}"].number_format = ws[f"F{i}"].number_format = "#,##0.00"
        subs.append(merged([f"مجموع {title}", None, None, None, None, f"=SUM(F{first}:F{ws.max_row})"]))
    s = merged(["الإجمالي قبل الضريبة", None, None, None, None, "=" + "+".join(f"F{x}" for x in subs)])
    v = merged(["ضريبة القيمة المضافة 15%", None, None, None, None, f"=ROUND(F{s}*0.15,2)"])
    merged(["الإجمالي شامل الضريبة", None, None, None, None, f"=F{s}+F{v}"])
    r = row([words(totals(lines)[2])] + [None]*5, True); ws.merge_cells(f"A{r}:F{r}")
    for col, w in zip("ABCDEF", [6, 42, 12, 10, 14, 16]): ws.column_dimensions[col].width = w
    t = wb.create_sheet("حصر الكميات")
    t.append(["م", "كود البند", "وصف البند", "الوحدة", "الكمية", "الدور/المنطقة", "ملاحظات"])
    for i, l in enumerate(floors_rows, 1):
        t.append([i, l["code"], l["name"], l["unit"], float(l["qty"]), l["floor"] or "-", l["note"] or "-"])
    for col, w in zip("ABCDEFG", [6, 10, 42, 12, 10, 16, 30]): t.column_dimensions[col].width = w
    for s_ in (ws, t):
        s_.sheet_view.rightToLeft = True; s_.freeze_panes = "A2"; s_.print_title_rows = "1:1"
        s_.page_setup.paperSize = 9; s_.sheet_properties.pageSetUpPr.fitToPage = True; s_.page_setup.fitToHeight = 0
    b = io.BytesIO(); wb.save(b); return b.getvalue()

def _rtl(p, text, bold=False, size=11, align=None):
    pp = p._p.get_or_add_pPr(); pp.append(OxmlElement("w:bidi"))
    if align == "center": p.alignment = 1
    run = p.add_run(str(text)); rp = run._r.get_or_add_rPr()
    run.font.name = "Arial"; rp.rFonts.set(qn("w:cs"), "Arial"); run.bold = bold; run.font.size = Pt(size)
    for tag, val in (("w:rtl", None), ("w:szCs", str(size*2))) + ((("w:bCs", None),) if bold else ()):
        e = OxmlElement(tag)
        if val: e.set(qn("w:val"), val)
        rp.append(e)

def _crop(page, rect):
    return io.BytesIO(page.get_pixmap(clip=fitz.Rect(*rect), dpi=300).tobytes("png"))

def _box(x, y, w, h): return (x, y, x + w, y + h)

def word(lines, meta, letterhead=None, kind=None, cfg=None, overlay=False):
    cfg = cfg or {}
    doc = Document(io.BytesIO(letterhead)) if kind == "docx" else Document()
    sec = doc.sections[0]
    page = fitz.open(stream=letterhead, filetype="pdf")[0] if kind == "pdf" else None
    if kind != "docx":
        sec.page_width, sec.page_height = Pt(595), Pt(842)
        sec.top_margin, sec.bottom_margin = Pt(cfg.get("top", 90)), Pt(cfg.get("bottom", 80))
        sec.left_margin = sec.right_margin = Pt(50)
    if page is not None and not overlay:  # editable DOCX: letterhead images in header/footer
        sec.header_distance = sec.footer_distance = Pt(7)
        hp = sec.header.paragraphs[0]
        hp.add_run().add_picture(_crop(page, _box(216.5, 21.8, 345.4, 45.4)), width=Pt(345))
        hp.add_run("  "); hp.add_run().add_picture(_crop(page, _box(28, 7, 80, 66)), width=Pt(80))
        sec.footer.paragraphs[0].add_run().add_picture(_crop(page, _box(31, 776.9, 535, 55.4)), width=Pt(495))
    P = lambda t="", **k: _rtl(doc.add_paragraph(), t, **k)
    P("عرض سعر", bold=True, size=16, align="center")
    for label, key in [("التاريخ", "date"), ("رقم العرض", "number"), ("العميل", "client"), ("المشروع", "project"), ("الموقع", "location")]:
        P(f"{label}: {meta[key]}")
    P(meta["greeting"])
    rows = [HEAD]; n = 0
    for k, title in SECTIONS.items():
        sl = [l for l in lines if l["section"] == k]
        if not sl: continue
        rows.append([title])
        for l in sl:
            n += 1
            rows.append([n, l["name"], l["unit"], f"{l['qty']:f}", f"{l['price']:,.2f}", f"{money(l['qty']*l['price']):,.2f}"])
        rows.append([f"مجموع {title}", f"{totals(sl)[0]:,.2f}"])
    sub, vat, tot = totals(lines)
    rows += [["الإجمالي قبل الضريبة", f"{sub:,.2f}"], ["ضريبة القيمة المضافة 15%", f"{vat:,.2f}"], ["الإجمالي شامل الضريبة", f"{tot:,.2f}"]]
    t = doc.add_table(rows=len(rows), cols=6)
    if "Table Grid" in [s.name for s in doc.styles]: t.style = "Table Grid"
    t._tbl.tblPr.append(OxmlElement("w:bidiVisual"))
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    widths = [30, 190, 60, 50, 75, 90]
    for i, r in enumerate(rows):
        cells = t.rows[i].cells
        for c, w in zip(cells, widths): c.width = Pt(w)
        if len(r) == 1: targets = [cells[0].merge(cells[5])]
        elif len(r) == 2: targets = [cells[0].merge(cells[4]), cells[5]]
        else: targets = cells
        for c, val in zip(targets, r):
            _rtl(c.paragraphs[0], val, bold=i == 0 or len(r) < 6, size=10, align="center")
    P(words(tot), bold=True)
    for label, key in [("نطاق العمل", "scope"), ("الاستثناءات", "exclusions"), ("الشروط", "terms")]:
        P(label, bold=True); P(meta[key])
    P("التوقيع والختم", bold=True)
    P("مؤسسة جاسم عقيل عبدالخالق حسن للمقاولات")
    if page is not None:
        x, y, w, h = cfg.get("stamp", (72, 605.3, 128.3, 87.8))
        doc.add_paragraph().add_run().add_picture(_crop(page, _box(x, y, w, h)), width=Pt(w))
    b = io.BytesIO(); doc.save(b); return b.getvalue()

def pdf(lines, meta, letterhead=None, kind=None, cfg=None):
    exe = shutil.which("soffice") or shutil.which("libreoffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "q.docx")
        open(path, "wb").write(word(lines, meta, letterhead, kind, cfg, overlay=True))
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", d, path], check=True, capture_output=True, timeout=120)
        body = fitz.open(os.path.join(d, "q.pdf"))
        if kind != "pdf": return body.tobytes()
        lh = fitz.open(stream=letterhead, filetype="pdf")
        x, y, w, h = (cfg or {}).get("stamp", (72, 605.3, 128.3, 87.8))
        lh[0].add_redact_annot(fitz.Rect(*_box(x, y, w, h)), fill=(1, 1, 1)); lh[0].apply_redactions()
        out = fitz.open()
        for i in range(len(body)):
            p = out.new_page(width=595, height=842)
            p.show_pdf_page(p.rect, lh, 0); p.show_pdf_page(p.rect, body, i)
        return out.tobytes()
