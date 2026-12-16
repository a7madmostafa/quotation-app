import datetime as dt
import json
from pathlib import Path
from decimal import Decimal as D
import pandas as pd, streamlit as st
import core, takeoff, automap

st.set_page_config(page_title="عرض سعر", layout="wide")
st.markdown("<style>.stApp{direction:rtl;text-align:right}</style>", unsafe_allow_html=True)
st.title("مولّد عروض الأسعار")

st.header("١. الملفات والبيانات")
lh = st.file_uploader("ورقة المؤسسة (PDF أو DOCX)", type=["pdf", "docx"])
qf = st.file_uploader("ملف الكميات (اختياري) بأعمدة: code, qty, floor, note", type=["xlsx", "csv"])
a, b = st.columns(2)
meta = dict(client=a.text_input("العميل"), project=a.text_input("المشروع"), location=b.text_input("الموقع"),
            number=b.text_input("رقم العرض", f"JA-{dt.date.today().year}-001"),
            date=dt.date.today().strftime("%d/%m/%Y"))

st.header("٢. الكميات")
base = pd.DataFrame([dict(code=c, name=p["name"], qty=0.0, floor="", note="") for c, p in core.PRICES.items()])
if qf:
    up = pd.read_csv(qf) if qf.name.endswith("csv") else pd.read_excel(qf)
    if not {"code", "qty"} <= set(up.columns):
        st.error("الملف يجب أن يحتوي على العمودين code و qty"); st.stop()
    up["code"] = up["code"].astype(str).str.strip()
    unknown = up[~up["code"].isin(core.PRICES)]
    if len(unknown):
        st.warning("أكواد غير موجودة في قاعدة الأسعار. أضفها في جدول البنود غير المسعرة أو صحح الملف:")
        st.dataframe(unknown)
    for _, r in up[up["code"].isin(core.PRICES)].iterrows():
        i = base.index[base["code"] == r["code"]][0]
        base.loc[i, "qty"] += float(r["qty"]) if pd.notna(r["qty"]) else 0
        for col in ("floor", "note"):
            if col in up and pd.notna(r[col]): base.loc[i, col] = str(r[col])
st.subheader("حصر الكميات من ملفات DXF")
SKIP, XE, XP = "استبعاد", "كهرباء - غير مسعر", "سباكة - غير مسعر"
MAP = Path(__file__).with_name("symbol_map.json")
saved = json.loads(MAP.read_text(encoding="utf-8")) if MAP.exists() else {}
dxfs = st.file_uploader("المخططات (DXF) - ملف لكل دور", type=["dxf"], accept_multiple_files=True)
rows, dxf_lines, pending = [], [], []
for f in dxfs or []:
    try:
        counts, lengths, iu = st.cache_data(takeoff.read_dxf)(f.getvalue())
    except Exception as e:
        st.error(f"تعذر قراءة {f.name}: {e}"); st.stop()
    factor = takeoff.UNITS.get(iu)
    if not factor:
        pick = st.selectbox(f"وحدة الرسم في {f.name}", ["مم", "سم", "م"], index=None, key="u" + f.file_id)
        factor = {"مم": .001, "سم": .01, "م": 1.0}.get(pick)
        if not factor: pending.append(f"حدد وحدة الرسم: {f.name}")
    for (block_name, layer), n in counts.items():
        rows.append(dict(key=f"B|{block_name}|{layer}", file=f.name, symbol=block_name, layer=layer, qty=float(n), unit="عدد"))
    for layer, v in lengths.items():
        if factor: rows.append(dict(key=f"L|{layer}", file=f.name, symbol="(أطوال خطوط)", layer=layer, qty=round(v * factor, 2), unit="م.ط"))
if rows:
    df = pd.DataFrame(rows)
    def default(k, field, other):
        return saved.get(k, {}).get(field, other)
    bath = None
    if any(automap.guess(x) == "P01" for x in df.symbol):
        bath = st.radio("نوع تأسيس الحمامات", ["P01", "P01-B"], index=None, horizontal=True,
                        format_func=lambda c: f"{core.PRICES[c]['name']} - {core.PRICES[c]['price']}")
    def auto(k, symbol):
        if k.startswith("L|"): return SKIP
        g = automap.guess(symbol)
        return bath if g == "P01" else SKIP if g == "SKIP" else g
    df["code"] = [default(k, "code", auto(k, x)) for k, x in zip(df.key, df.symbol)]
    df["name"] = [default(k, "name", "") for k in df.key]
    df["price"] = [default(k, "price", None) for k in df.key]
    df["price"] = df["price"].astype(float)
    st.caption("اختر البند لكل رمز. للبنود غير المسعرة أدخل الوصف والسعر. الرموز المتداخلة قد تتكرر، فاستبعد البلوك الحاوي.")
    mapped = st.data_editor(df, hide_index=True, width="stretch", key=f"m{bath}" + "".join(f.file_id for f in dxfs),
        disabled=["file", "symbol", "layer", "qty", "unit"],
        column_config={"key": None, "code": st.column_config.SelectboxColumn(options=[SKIP, XE, XP, *core.PRICES])})
    for _, r in mapped.iterrows():
        if pd.isna(r.code): pending.append(f"رمز بدون اختيار: {r.symbol} / {r.layer}"); continue
        if r.code == SKIP: continue
        if r.code in (XE, XP):
            if not str(r["name"] or "").strip() or pd.isna(r.price) or r.price <= 0:
                pending.append(f"أكمل الوصف والسعر: {r.symbol} / {r.layer}"); continue
            if "طفاي" in r["name"]: pending.append("لا يسمح بإدراج طفايات الحريق"); continue
            dxf_lines.append(dict(code="-", section="E" if r.code == XE else "P", name=r["name"], unit=r.unit,
                price=D(str(r.price)), qty=D(str(r.qty)), floor=r.file, note="DXF"))
        else:
            if r.unit == "م.ط" and core.PRICES[r.code]["unit"] != "م.ط":
                pending.append(f"لا يمكن ربط أطوال ببند وحدته {core.PRICES[r.code]['unit']}: {r.layer}"); continue
            i = base.index[base["code"] == r.code][0]
            base.loc[i, "qty"] += r.qty
            base.loc[i, "floor"] = "، ".join(dict.fromkeys(filter(None, [*base.loc[i, "floor"].split("، "), r.file])))
    if st.button("حفظ ربط الرموز"):
        for _, r in mapped.dropna(subset=["code"]).iterrows():
            saved[r.key] = dict(code=r.code, name=r["name"], price=None if pd.isna(r.price) else float(r.price))
        MAP.write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
        st.success("تم الحفظ")
st.caption("أدخل الكمية للبنود المطلوبة فقط. P01-B هو خيار الدفن للحمامات.")
table = st.data_editor(base, disabled=["code", "name"], hide_index=True, width="stretch",
                       key=f"q{qf.file_id if qf else ''}{base.qty.tolist()}")
st.subheader("بنود غير مسعرة (تُضاف فقط إذا أدخلت سعرها)")
extra = st.data_editor(pd.DataFrame(columns=["section", "name", "unit", "qty", "price"]), num_rows="dynamic",
    column_config={"section": st.column_config.SelectboxColumn(options=["E", "P"]),
                   "qty": st.column_config.NumberColumn(), "price": st.column_config.NumberColumn()},
    width="stretch")

lines, errors = list(dxf_lines), list(pending)
for _, r in table.iterrows():
    if pd.isna(r.qty) or r.qty == 0: continue
    if r.qty < 0: errors.append(f"كمية سالبة: {r.code}"); continue
    p = core.PRICES[r.code]
    lines.append(dict(code=r.code, section=r.code[0], name=p["name"], unit=p["unit"], price=p["price"],
                      qty=D(str(r.qty)), floor=r.floor, note=r.note))
for _, r in extra.iterrows():
    if r.isna().any() or not str(r["name"]).strip() or r.qty <= 0 or r.price <= 0:
        errors.append("يوجد بند غير مسعر ناقص البيانات: أكمله أو احذف الصف"); continue
    if "طفاي" in r["name"]: errors.append("لا يسمح بإدراج طفايات الحريق"); continue
    lines.append(dict(code="-", section=r.section, name=r["name"], unit=r.unit, price=D(str(r.price)),
                      qty=D(str(r.qty)), floor="", note="سعر مدخل يدوياً"))
codes = {l["code"] for l in lines}
if {"P01", "P01-B"} <= codes: st.warning("تم إدخال الحمامات العادية والدفن معاً، تأكد أنها ليست مكررة.")
if "E06" in codes: st.warning("التأريض: تأكد من الوحدة والكمية (عدد أم متر طولي).")

st.header("٣. الشروط")
meta["greeting"] = st.text_input("التحية", "السلام عليكم ورحمة الله وبركاته،")
meta["scope"] = st.text_area("نطاق العمل", "تنفيذ أعمال الكهرباء والسباكة حسب البنود والكميات الواردة في الجدول. أي أعمال إضافية تُحتسب بعد الاتفاق عليها كتابياً.")
meta["exclusions"] = st.text_area("الاستثناءات", "توريد الأجهزة الصحية والخلاطات ووحدات الإنارة والمراوح والسخانات والمضخات وأجهزة التكييف؛ أعمال الحفر والردم والأعمال المدنية وإعادة التشطيبات؛ رسوم شركتي الكهرباء والمياه والجهات الحكومية.")
meta["terms"] = st.text_area("الشروط", "الدفعات: 30% مقدمة، 60% حسب مراحل الإنجاز، 10% عند التسليم.\nالمدة: حسب البرنامج الزمني وجاهزية الموقع.\nصلاحية العرض: 15 يوماً.\nالضمان: سنة واحدة على أعمال التنفيذ من تاريخ التسليم.", height=130)
with st.expander("إعدادات ورقة المؤسسة (بالنقاط)"):
    cfg = dict(top=st.number_input("الهامش العلوي", value=90.0), bottom=st.number_input("الهامش السفلي", value=80.0),
               stamp=tuple(st.number_input(f"الختم {n}", value=v) for n, v in [("x", 72.0), ("y", 605.3), ("العرض", 128.3), ("الارتفاع", 87.8)]))

st.header("٤. المراجعة والتنزيل")
if not lines: st.info("أدخل كمية واحدة على الأقل."); st.stop()
sub, vat, total = core.totals(lines)
for col, (label, v) in zip(st.columns(3), [("قبل الضريبة", sub), ("الضريبة 15%", vat), ("الإجمالي", total)]):
    col.metric(label, f"{v:,.2f}")
st.write(core.words(total))
errors += [f"حقل مطلوب: {n}" for k, n in [("client", "العميل"), ("project", "المشروع"), ("location", "الموقع"), ("number", "رقم العرض")] if not meta[k].strip()]
for e in dict.fromkeys(errors): st.error(e)
ok = st.checkbox("راجعت الكميات والأسعار وأعتمدها")
if not errors and ok and st.button("إنشاء الملفات"):
    data = lh.getvalue() if lh else None
    kind = lh.name.rsplit(".", 1)[-1].lower() if lh else None
    name = f"عرض سعر - {meta['project']}"
    st.download_button("Excel", core.excel(lines, meta, lines), name + ".xlsx", on_click="ignore")
    st.download_button("Word", core.word(lines, meta, data, kind, cfg), name + ".docx", on_click="ignore")