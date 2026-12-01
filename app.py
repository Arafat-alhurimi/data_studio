# -*- coding: utf-8 -*-
"""
استوديو تحليل البيانات (Data Analysis Studio)
تطبيق ويب تفاعلي مكتوب بلغة Python فقط (Streamlit + Pandas + Plotly)

التشغيل:
    pip install -r requirements.txt
    streamlit run app.py
"""
import io
import json
import os
import sqlite3
import tempfile
import warnings
from datetime import datetime
from html import escape

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

warnings.filterwarnings("ignore")

st.set_page_config(page_title="استوديو تحليل البيانات",
                   page_icon="📊", layout="wide")

# ───────────────────────── الثوابت ─────────────────────────
NONE = "— بدون —"
PAGES = [
    "📁 رفع البيانات",
    "🔍 التعرف على البيانات",
    "🧹 تنظيف البيانات",
    "📊 استكشاف البيانات",
    "📐 التحليل الإحصائي",
    "🎨 استوديو المخططات",
    "🧭 لوحة التحكم",
    "📤 التصدير",
]
FORMAT_LABELS = {
    "csv": "CSV / نص مفصول بفواصل",
    "xlsx": "Excel (XLSX)",
    "xls": "Excel القديم (XLS)",
    "json": "JSON",
    "sqlite": "قاعدة بيانات SQLite",
}
PALETTES = {
    "Plotly": px.colors.qualitative.Plotly,
    "D3": px.colors.qualitative.D3,
    "Set2": px.colors.qualitative.Set2,
    "Pastel": px.colors.qualitative.Pastel,
    "Bold": px.colors.qualitative.Bold,
    "Vivid": px.colors.qualitative.Vivid,
    "Safe": px.colors.qualitative.Safe,
    "Dark24": px.colors.qualitative.Dark24,
}
TEMPLATES = ["plotly", "plotly_white", "plotly_dark",
             "ggplot2", "seaborn", "simple_white"]
CHART_TYPES = {
    "نقطي (Scatter)": "scatter",
    "خطي (Line)": "line",
    "أعمدة (Bar)": "bar",
    "مدرج تكراري (Histogram)": "histogram",
    "صندوقي (Box)": "box",
    "كمان (Violin)": "violin",
    "دائري (Pie)": "pie",
    "مساحي (Area)": "area",
    "خريطة كثافة (Density)": "density",
    "خريطة حرارية للارتباط": "corr",
}
AGG = {
    "بدون (البيانات الخام)": "none",
    "العدد": "count",
    "المجموع": "sum",
    "المتوسط": "mean",
    "الوسيط": "median",
    "الأدنى": "min",
    "الأعلى": "max",
}
KPI_METRICS = {
    "المتوسط": "mean", "الوسيط": "median", "المجموع": "sum", "الأدنى": "min",
    "الأعلى": "max", "العدد": "count", "الانحراف المعياري": "std",
    "عدد القيم الفريدة": "nunique", "نسبة المفقود %": "missing",
}

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700&display=swap');
.stApp, .stSidebar { direction: rtl; font-family: 'Tajawal', sans-serif; }
.stApp h1, .stApp h2, .stApp h3, .stApp p, .stApp label, .stApp li { text-align: right; }
div[data-testid="stDataFrame"], .js-plotly-plot, div[data-testid="stCode"] { direction: ltr; }
section[data-testid="stSidebar"] .stButton button { width: 100%; justify-content: flex-start; text-align: right; }
section[data-testid="stSidebar"] .stButton button p { text-align: right; }
div[data-testid="stMetric"] { background: rgba(120,120,160,.10); border-radius: 12px; padding: 12px 16px; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ───────────────────────── أدوات عامة ─────────────────────────
def init_state():
    defaults = dict(raw=None, df=None, name=None, log=[], charts=[], kpis=[], flash=None,
                    upload_key=None, upload_bytes=None, fmt=None, page=0, visited={0})
    for k, v in defaults.items():
        st.session_state.setdefault(k, v)


def flash(msg, kind="success"):
    st.session_state.flash = (kind, msg)


def log(msg):
    st.session_state.log.append(f"{datetime.now():%H:%M:%S} — {msg}")


def df_view(df, **kw):
    try:
        st.dataframe(df, width="stretch", **kw)
    except TypeError:
        st.dataframe(df, use_container_width=True, **kw)


def plot(fig, key):
    try:
        st.plotly_chart(fig, width="stretch", key=key)
    except TypeError:
        st.plotly_chart(fig, use_container_width=True, key=key)


def require_data():
    if st.session_state.df is None:
        st.warning("لا توجد بيانات محمّلة. ابدأ من صفحة «رفع البيانات».")
        st.stop()
    return st.session_state.df


def set_df(df, msg):
    st.session_state.df = df
    log(msg)
    flash(msg)
    st.rerun()


# ───────────────────────── رفع البيانات ─────────────────────────
def detect_format(name, data):
    head = data[:16]
    if head.startswith(b"SQLite format 3"):
        return "sqlite"
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return "xls"
    if head.startswith(b"PK"):
        return "xlsx"
    first = data.lstrip(b"\xef\xbb\xbf \r\n\t")[:1]
    ext = os.path.splitext(name)[1].lower()
    if first in (b"{", b"[") and ext not in (".csv", ".tsv"):
        return "json"
    if ext in (".db", ".sqlite", ".sqlite3"):
        return "sqlite"
    if ext == ".json":
        return "json"
    return "csv"


def list_sqlite_tables(data):
    with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as f:
        f.write(data)
        path = f.name
    try:
        con = sqlite3.connect(path)
        rows = con.execute(
            "SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%'"
        ).fetchall()
        con.close()
        return [r[0] for r in rows]
    finally:
        os.unlink(path)


def read_sqlite(data, table):
    with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as f:
        f.write(data)
        path = f.name
    try:
        con = sqlite3.connect(path)
        df = pd.read_sql_query(f'SELECT * FROM "{table}"', con)
        con.close()
        return df
    finally:
        os.unlink(path)


def read_json(data):
    text = data.decode("utf-8-sig")
    try:
        obj = json.loads(text)
    except json.JSONDecodeError:
        return pd.read_json(io.StringIO(text), lines=True)
    if isinstance(obj, list):
        return pd.json_normalize(obj)
    if isinstance(obj, dict):
        for v in obj.values():  # أول قائمة سجلات داخل الكائن
            if isinstance(v, list) and v and isinstance(v[0], dict):
                return pd.json_normalize(v)
        try:
            return pd.DataFrame(obj)
        except ValueError:
            return pd.json_normalize([obj])
    return pd.DataFrame({"value": [obj]})


def read_csv(data):
    last = None
    for enc in ("utf-8-sig", "utf-8", "cp1256", "latin-1"):
        try:
            return pd.read_csv(io.BytesIO(data), sep=None, engine="python", encoding=enc)
        except UnicodeDecodeError as e:
            last = e
    raise last


def tidy_frame(df):
    """أسماء أعمدة فريدة نصية + تحويل القوائم/القواميس إلى نص."""
    seen, cols = {}, []
    for c in df.columns:
        c = str(c).strip() or "عمود"
        if c in seen:
            seen[c] += 1
            c = f"{c}_{seen[c]}"
        else:
            seen[c] = 0
        cols.append(c)
    df = df.copy()
    df.columns = cols
    for c in df.columns:
        if (pd.api.types.is_object_dtype(df[c]) or pd.api.types.is_string_dtype(df[c])) and df[c].map(lambda v: isinstance(v, (list, dict, set))).any():
            df[c] = df[c].map(lambda v: json.dumps(
                v, ensure_ascii=False) if isinstance(v, (list, dict)) else v)
    return df


def smart_convert(df):
    """تحويل الأعمدة النصية إلى أرقام/تواريخ عند ملاءمتها (≥ 90%)."""
    df = df.copy()
    for c in df.columns:
        if not (pd.api.types.is_object_dtype(df[c]) or pd.api.types.is_string_dtype(df[c])):
            continue
        s = df[c].dropna()
        if s.empty:
            continue
        s = s.astype(str).str.strip()
        num = pd.to_numeric(s.str.replace(
            ",", "", regex=False), errors="coerce")
        if num.notna().mean() >= 0.9:
            df[c] = pd.to_numeric(df[c].astype(str).str.replace(
                ",", "", regex=False).str.strip(), errors="coerce")
            continue
        if s.str.len().mean() <= 40 and s.str.contains(r"[-/:]", regex=True).mean() > 0.8:
            try:
                dtm = pd.to_datetime(s, errors="coerce", format="mixed")
            except Exception:
                dtm = pd.to_datetime(s, errors="coerce")
            if dtm.notna().mean() >= 0.9:
                try:
                    df[c] = pd.to_datetime(
                        df[c], errors="coerce", format="mixed")
                except Exception:
                    df[c] = pd.to_datetime(df[c], errors="coerce")
    return df


def sample_df():
    rng = np.random.default_rng(42)
    n = 500
    df = pd.DataFrame({
        "التاريخ": pd.date_range("2025-01-01", periods=n, freq="D"),
        "المنطقة": rng.choice(["الرياض", "جدة", "الدمام", "القاهرة", "دبي"], n),
        "الفئة": rng.choice(["إلكترونيات", "ملابس", "أغذية", "أثاث"], n),
        "الكمية": rng.integers(1, 50, n).astype(float),
        "السعر": rng.normal(100, 25, n).round(2),
        "التقييم": rng.choice([1, 2, 3, 4, 5], n, p=[.05, .1, .25, .35, .25]),
    })
    df["الإيرادات"] = (df["الكمية"] * df["السعر"]).round(2)
    df.loc[rng.choice(n, 30, replace=False), "السعر"] = np.nan
    df.loc[rng.choice(n, 20, replace=False), "المنطقة"] = np.nan
    df.loc[rng.choice(n, 6, replace=False), "الإيرادات"] *= 15
    return pd.concat([df, df.sample(12, random_state=1)], ignore_index=True)


def page_upload():
    st.header("📁 رفع البيانات")
    st.caption(
        "يدعم: CSV · XLSX · JSON · SQLite — يتم التعرّف على النوع تلقائياً من محتوى الملف.")
    c1, c2 = st.columns([3, 1])
    up = c1.file_uploader("اختر ملف البيانات", type=[
                          "csv", "tsv", "txt", "xlsx", "xls", "json", "db", "sqlite", "sqlite3"])
    if c2.button("🧪 تجربة ببيانات تجريبية"):
        df = sample_df()
        st.session_state.raw, st.session_state.df, st.session_state.name = df.copy(
        ), df, "بيانات_تجريبية"
        st.session_state.log = []
        st.session_state.charts, st.session_state.kpis = [], []
        st.session_state.visited = {0}
        log("تم تحميل البيانات التجريبية")
        flash("تم تحميل البيانات التجريبية (تحتوي عمداً على مفقودات وتكرارات وقيم متطرفة).")
        st.rerun()

    if up is not None:
        data = up.getvalue()
        key = (up.name, len(data))
        if st.session_state.upload_key != key:
            st.session_state.upload_key = key
            st.session_state.upload_bytes = data
            st.session_state.fmt = detect_format(up.name, data)
        fmt = st.session_state.fmt
        st.info(
            f"✅ تم التعرف تلقائياً على نوع الملف: **{FORMAT_LABELS[fmt]}**")
        sheet = table = None
        try:
            if fmt in ("xlsx", "xls"):
                sheet = st.selectbox("ورقة العمل", pd.ExcelFile(
                    io.BytesIO(data)).sheet_names)
            elif fmt == "sqlite":
                tables = list_sqlite_tables(data)
                if not tables:
                    st.error("لا توجد جداول في قاعدة البيانات.")
                    return
                table = st.selectbox("الجدول", tables)
        except Exception as e:
            st.error(f"تعذّر فتح الملف: {e}")
            return
        auto = st.checkbox(
            "تحويل الأنواع تلقائياً (نص ← رقم/تاريخ عند الإمكان)", value=True)
        if st.button("تحميل البيانات", type="primary"):
            try:
                if fmt == "csv":
                    df = read_csv(data)
                elif fmt in ("xlsx", "xls"):
                    df = pd.read_excel(io.BytesIO(data), sheet_name=sheet)
                elif fmt == "json":
                    df = read_json(data)
                else:
                    df = read_sqlite(data, table)
                df = tidy_frame(df)
                if auto:
                    df = smart_convert(df)
                st.session_state.raw, st.session_state.df = df.copy(), df
                st.session_state.name = os.path.splitext(up.name)[0]
                st.session_state.log = []
                st.session_state.charts, st.session_state.kpis = [], []
                st.session_state.visited = {0}
                log(
                    f"تم تحميل «{up.name}» ({len(df):,} صف × {df.shape[1]} عمود)")
                flash(f"تم التحميل: {len(df):,} صف × {df.shape[1]} عمود")
                st.rerun()
            except Exception as e:
                st.error(f"فشل تحميل الملف: {e}")
                if fmt == "xls":
                    st.caption(
                        "لملفات XLS القديمة ثبّت الحزمة: pip install xlrd")

    df = st.session_state.df
    if df is not None:
        st.subheader("معاينة")
        a, b, c = st.columns(3)
        a.metric("الصفوف", f"{len(df):,}")
        b.metric("الأعمدة", df.shape[1])
        c.metric(
            "الذاكرة", f"{df.memory_usage(deep=True).sum() / 1024:,.0f} KB")
        df_view(df.head(50))


# ───────────────────────── التعرف على البيانات ─────────────────────────
def column_kind(s):
    if pd.api.types.is_bool_dtype(s):
        return "منطقي"
    if pd.api.types.is_datetime64_any_dtype(s):
        return "تاريخ/وقت"
    if pd.api.types.is_numeric_dtype(s):
        return "رقمي"
    n = s.dropna()
    if n.empty:
        return "فارغ"
    n = n.astype(str)
    if n.str.len().mean() > 40 and n.nunique() / len(n) > 0.5:
        return "نصي"
    return "تصنيفي"


def kinds(df):
    return {c: column_kind(df[c]) for c in df.columns}


def num_cols(df):
    return [c for c in df.columns if column_kind(df[c]) == "رقمي"]


def cat_cols(df):
    return [c for c in df.columns if column_kind(df[c]) in ("تصنيفي", "منطقي")]


def date_cols(df):
    return [c for c in df.columns if column_kind(df[c]) == "تاريخ/وقت"]


def profile_table(df):
    k = kinds(df)
    rows = []
    for c in df.columns:
        s = df[c]
        ex = s.dropna()
        rows.append({
            "العمود": c, "النوع المكتشف": k[c], "نوع التخزين": str(s.dtype),
            "القيم الفريدة": int(s.nunique()), "المفقود": int(s.isna().sum()),
            "المفقود %": round(s.isna().mean() * 100, 2),
            "مثال": str(ex.iloc[0])[:40] if len(ex) else "—",
        })
    return pd.DataFrame(rows)


def page_detect():
    df = require_data()
    st.header("🔍 التعرف على البيانات")
    k = kinds(df)
    a, b, c, d, e = st.columns(5)
    a.metric("الصفوف", f"{len(df):,}")
    b.metric("الأعمدة", df.shape[1])
    c.metric("رقمية", sum(v == "رقمي" for v in k.values()))
    d.metric("تصنيفية", sum(v in ("تصنيفي", "منطقي") for v in k.values()))
    e.metric("تواريخ", sum(v == "تاريخ/وقت" for v in k.values()))

    prof = profile_table(df)
    df_view(prof, hide_index=True)

    left, right = st.columns(2)
    dist = prof["النوع المكتشف"].value_counts().reset_index()
    dist.columns = ["النوع", "العدد"]
    with left:
        plot(px.pie(dist, names="النوع", values="العدد",
             hole=.45, title="توزيع أنواع الأعمدة"), "detect_pie")
    with right:
        st.subheader("ملاحظات تلقائية")
        notes = []
        for c in df.columns:
            nun, n = df[c].nunique(dropna=True), len(df)
            if n > 1 and nun == n:
                notes.append(
                    f"🔑 **{c}**: قيم فريدة بالكامل — غالباً معرّف (ID).")
            if nun <= 1:
                notes.append(
                    f"⚪ **{c}**: عمود ثابت (قيمة واحدة) — قليل الفائدة التحليلية.")
            if df[c].isna().mean() > .4:
                notes.append(f"⚠️ **{c}**: أكثر من 40% من القيم مفقودة.")
            if k[c] == "رقمي" and nun <= 10 and nun > 1:
                notes.append(
                    f"🏷️ **{c}**: رقمي بعدد قيم قليل ({nun}) — قد يكون تصنيفاً.")
        dup = int(df.duplicated().sum())
        if dup:
            notes.append(f"♻️ يوجد **{dup:,}** صف مكرر.")
        for c in date_cols(df):
            notes.append(
                f"📅 **{c}**: من {df[c].min():%Y-%m-%d} إلى {df[c].max():%Y-%m-%d}.")
        if notes:
            for n_ in notes:
                st.markdown(n_)
        else:
            st.success("لا توجد ملاحظات — البيانات تبدو سليمة.")


# ───────────────────────── تنظيف البيانات ─────────────────────────
def outlier_mask(s, method, thr):
    s = pd.to_numeric(s, errors="coerce")
    if method == "IQR":
        q1, q3 = s.quantile(.25), s.quantile(.75)
        iqr = q3 - q1
        lo, hi = q1 - thr * iqr, q3 + thr * iqr
    else:
        m, sd = s.mean(), s.std()
        lo, hi = m - thr * sd, m + thr * sd
    return (s < lo) | (s > hi), lo, hi


def apply_missing(df, cols, strat, const):
    df, skipped = df.copy(), []
    if strat == "drop_rows":
        return df.dropna(subset=cols), skipped
    for c in cols:
        s = df[c]
        isnum = pd.api.types.is_numeric_dtype(s)
        if strat in ("mean", "median", "interpolate") and not isnum:
            skipped.append(c)
            continue
        if strat == "mean":
            df[c] = s.fillna(s.mean())
        elif strat == "median":
            df[c] = s.fillna(s.median())
        elif strat == "interpolate":
            df[c] = s.interpolate()
        elif strat == "mode":
            m = s.mode(dropna=True)
            if len(m):
                df[c] = s.fillna(m.iloc[0])
        elif strat == "ffill":
            df[c] = s.ffill()
        elif strat == "bfill":
            df[c] = s.bfill()
        elif strat == "const":
            try:
                if isnum:
                    val = float(const)
                elif pd.api.types.is_datetime64_any_dtype(s):
                    val = pd.to_datetime(const)
                else:
                    val = const
                df[c] = s.fillna(val)
            except Exception:
                skipped.append(c)
    return df, skipped


def convert_col(s, target):
    if target == "رقمي":
        if pd.api.types.is_numeric_dtype(s):
            return s
        s2 = s.astype("string").str.replace(",", "", regex=False).str.strip()
        return pd.to_numeric(s2, errors="coerce").astype("float64")
    if target == "تاريخ/وقت":
        try:
            return pd.to_datetime(s, errors="coerce", format="mixed")
        except Exception:
            return pd.to_datetime(s, errors="coerce")
    if target == "منطقي":
        mp = {"true": True, "yes": True, "1": True, "نعم": True, "صح": True, "y": True,
              "false": False, "no": False, "0": False, "لا": False, "خطأ": False, "n": False}
        return s.astype(str).str.strip().str.lower().map(mp).astype("boolean")
    return s.where(s.isna(), s.astype(str))  # نصي / تصنيفي


def page_clean():
    df = require_data()
    st.header("🧹 تنظيف البيانات")
    a, b, c = st.columns(3)
    a.metric("الصفوف", f"{len(df):,}",
             delta=f"{len(df) - len(st.session_state.raw):,}")
    b.metric("إجمالي المفقود", f"{int(df.isna().sum().sum()):,}")
    c.metric("الصفوف المكررة", f"{int(df.duplicated().sum()):,}")

    t_miss, t_dup, t_out, t_type, t_col = st.tabs(
        ["القيم المفقودة", "التكرارات", "القيم المتطرفة", "الأخطاء والأنواع", "الأعمدة والاستعادة"])

    with t_miss:
        miss = df.isna().sum()
        miss = miss[miss > 0]
        if miss.empty:
            st.success("لا توجد قيم مفقودة 🎉")
        else:
            mt = pd.DataFrame({"العمود": miss.index, "المفقود": miss.values,
                               "النسبة %": (miss.values / len(df) * 100).round(2)})
            df_view(mt, hide_index=True)
            thr = st.slider(
                "حذف الأعمدة التي تتجاوز نسبة المفقود فيها (%)", 10, 100, 60, key="miss_thr")
            drop_c = [c_ for c_ in df.columns if df[c_].isna().mean()
                      * 100 > thr]
            if st.button(f"حذف {len(drop_c)} عمود", disabled=not drop_c):
                set_df(df.drop(columns=drop_c),
                       f"حذف أعمدة بمفقود > {thr}%: {', '.join(drop_c)}")
            st.divider()
            cols = st.multiselect("الأعمدة المراد معالجتها", list(
                miss.index), default=list(miss.index))
            strategies = {
                "الوسيط (رقمي)": "median", "المتوسط (رقمي)": "mean", "المنوال (الأكثر تكراراً)": "mode",
                "قيمة ثابتة": "const", "نسخ القيمة السابقة": "ffill", "نسخ القيمة اللاحقة": "bfill",
                "استيفاء خطي (رقمي)": "interpolate", "حذف الصفوف": "drop_rows",
            }
            sname = st.selectbox("الطريقة", list(strategies))
            const = st.text_input(
                "القيمة الثابتة", "غير معروف") if strategies[sname] == "const" else ""
            if st.button("تطبيق معالجة المفقود", type="primary", disabled=not cols):
                new, skipped = apply_missing(
                    df, cols, strategies[sname], const)
                msg = f"معالجة المفقود ({sname}) للأعمدة: {', '.join(cols)}"
                if skipped:
                    msg += f" — تم تخطي: {', '.join(skipped)}"
                set_df(new, msg)

    with t_dup:
        sub = st.multiselect(
            "الأعمدة المعتمدة للمقارنة (فارغ = كل الأعمدة)", list(df.columns))
        keep = st.radio("الاحتفاظ بـ", [
                        "first", "last"], format_func=lambda x: "أول نسخة" if x == "first" else "آخر نسخة", horizontal=True)
        mask = df.duplicated(subset=sub or None, keep=False)
        st.write(
            f"الصفوف المشاركة في التكرار: **{int(mask.sum()):,}** — الصفوف التي ستُحذف: **{int(df.duplicated(subset=sub or None, keep=keep).sum()):,}**")
        if mask.any():
            df_view(df[mask].sort_values(
                sub or list(df.columns)[:1]).head(100))
        if st.button("حذف التكرارات", type="primary", disabled=not mask.any()):
            set_df(df.drop_duplicates(subset=sub or None,
                   keep=keep), "حذف الصفوف المكررة")

    with t_out:
        nc = num_cols(df)
        if not nc:
            st.info("لا توجد أعمدة رقمية.")
        else:
            cols = st.multiselect("الأعمدة الرقمية", nc,
                                  default=nc, key="out_cols")
            method = st.radio("الطريقة", ["IQR", "Z-score"], horizontal=True)
            thr = st.slider("العتبة", 1.0, 5.0,
                            1.5 if method == "IQR" else 3.0, 0.1)
            rows = []
            for c_ in cols:
                m, lo, hi = outlier_mask(df[c_], method, thr)
                rows.append({"العمود": c_, "عدد المتطرفة": int(
                    m.sum()), "الحد الأدنى": round(lo, 3), "الحد الأعلى": round(hi, 3)})
            if rows:
                df_view(pd.DataFrame(rows), hide_index=True)
            if cols:
                pc = st.selectbox("معاينة عمود", cols)
                plot(px.box(df, y=pc, points="outliers",
                     title=f"صندوق {pc}"), "out_box")
            action = st.selectbox(
                "الإجراء", ["حذف الصفوف", "تقييد بالحدود (Winsorize)", "استبدال بقيمة مفقودة"])
            if st.button("تطبيق", type="primary", disabled=not cols, key="apply_out"):
                new = df.copy()
                keep = pd.Series(True, index=new.index)
                for c_ in cols:
                    m, lo, hi = outlier_mask(new[c_], method, thr)
                    if action == "حذف الصفوف":
                        keep &= ~m.fillna(False)
                    elif action.startswith("تقييد"):
                        new[c_] = new[c_].clip(lo, hi)
                    else:
                        new.loc[m.fillna(False), c_] = np.nan
                set_df(
                    new[keep], f"معالجة القيم المتطرفة ({method}, {thr}) — {action}")

    with t_type:
        st.markdown("**1) تحويل رموز الأخطاء إلى قيم مفقودة**")
        toks = st.text_input("رموز تُعتبر مفقودة (مفصولة بفاصلة)",
                             "N/A, NA, null, none, -, ?, nan, غير متوفر")
        if st.button("استبدال الرموز بقيم مفقودة"):
            tl = {t.strip().lower() for t in toks.split(",") if t.strip()}
            new = df.copy()
            for c_ in new.columns:
                if (pd.api.types.is_object_dtype(new[c_]) or pd.api.types.is_string_dtype(new[c_])):
                    new[c_] = new[c_].map(lambda v: np.nan if isinstance(
                        v, str) and v.strip().lower() in tl else v)
            set_df(new, "استبدال رموز الأخطاء بقيم مفقودة")
        st.divider()
        st.markdown("**2) تحويل نوع عمود**")
        c1, c2 = st.columns(2)
        col = c1.selectbox("العمود", list(df.columns), key="conv_col")
        tgt = c2.selectbox(
            "النوع الهدف", ["رقمي", "نصي", "تاريخ/وقت", "منطقي"])
        if st.button("تحويل النوع"):
            new = df.copy()
            before = int(new[col].isna().sum())
            new[col] = convert_col(new[col], tgt)
            set_df(
                new, f"تحويل «{col}» إلى {tgt} (قيم أصبحت مفقودة: {int(new[col].isna().sum()) - before})")
        st.divider()
        st.markdown("**3) تنظيف النصوص**")
        txt = [c_ for c_ in df.columns if (pd.api.types.is_object_dtype(df[c_]) or pd.api.types.is_string_dtype(df[c_]))]
        tcols = st.multiselect("الأعمدة النصية", txt)
        ops = st.multiselect("العمليات", ["إزالة المسافات الزائدة", "تحويل لأحرف صغيرة", "توحيد المسافات المتعددة"],
                             default=["إزالة المسافات الزائدة"])
        if st.button("تنظيف النصوص", disabled=not tcols):
            new = df.copy()
            for c_ in tcols:
                s = new[c_].astype("string")
                if "إزالة المسافات الزائدة" in ops:
                    s = s.str.strip()
                if "تحويل لأحرف صغيرة" in ops:
                    s = s.str.lower()
                if "توحيد المسافات المتعددة" in ops:
                    s = s.str.replace(r"\s+", " ", regex=True)
                new[c_] = s.astype(object).where(s.notna(), np.nan)
            set_df(new, f"تنظيف النصوص في: {', '.join(tcols)}")
        st.divider()
        st.markdown("**4) قاعدة نطاق مسموح (حذف القيم غير المنطقية)**")
        nc = num_cols(df)
        if nc:
            r1, r2, r3 = st.columns(3)
            rc = r1.selectbox("العمود الرقمي", nc, key="rng_col")
            lo = r2.number_input("الحد الأدنى", value=float(
                df[rc].min()) if df[rc].notna().any() else 0.0)
            hi = r3.number_input("الحد الأعلى", value=float(
                df[rc].max()) if df[rc].notna().any() else 0.0)
            bad = ~df[rc].between(lo, hi) & df[rc].notna()
            st.write(f"الصفوف خارج النطاق: **{int(bad.sum()):,}**")
            if st.button("حذف الصفوف خارج النطاق", disabled=not bad.any()):
                set_df(
                    df[~bad], f"حذف {int(bad.sum())} صف خارج النطاق [{lo}, {hi}] في «{rc}»")

    with t_col:
        drop = st.multiselect("حذف أعمدة", list(df.columns))
        if st.button("حذف الأعمدة المحددة", disabled=not drop):
            set_df(df.drop(columns=drop), f"حذف الأعمدة: {', '.join(drop)}")
        r1, r2 = st.columns(2)
        old = r1.selectbox("إعادة تسمية عمود", list(df.columns), key="ren_old")
        new_name = r2.text_input("الاسم الجديد")
        if st.button("إعادة التسمية", disabled=not new_name.strip() or new_name in df.columns):
            set_df(df.rename(columns={old: new_name.strip()}),
                   f"إعادة تسمية «{old}» إلى «{new_name.strip()}»")
        st.divider()
        if st.button("↩️ استعادة البيانات الأصلية", type="secondary"):
            st.session_state.df = st.session_state.raw.copy()
            log("استعادة البيانات الأصلية")
            flash("تمت استعادة البيانات الأصلية.", "info")
            st.rerun()
        st.subheader("سجل العمليات")
        for line in reversed(st.session_state.log):
            st.markdown(f"- {line}")


# ───────────────────────── استكشاف البيانات ─────────────────────────
def page_explore():
    df = require_data()
    st.header("📊 استكشاف البيانات")
    t1, t2, t3, t4 = st.tabs(
        ["عرض البيانات", "إحصاءات وصفية", "المفقودات", "التوزيعات"])
    with t1:
        mode = st.radio(
            "العرض", ["أول", "آخر", "عينة عشوائية"], horizontal=True)
        n = st.slider("عدد الصفوف", 5, min(500, len(df))
                      if len(df) > 5 else 6, min(20, len(df)))
        q = st.text_input("بحث نصي داخل البيانات")
        view = df
        if q:
            view = df[df.astype(str).apply(lambda col: col.str.contains(
                q, case=False, na=False)).any(axis=1)]
            st.caption(f"{len(view):,} نتيجة")
        view = view.head(n) if mode == "أول" else view.tail(
            n) if mode == "آخر" else view.sample(min(n, len(view)), random_state=None)
        df_view(view)
    with t2:
        nc = num_cols(df)
        if nc:
            st.markdown("**الأعمدة الرقمية**")
            df_view(df[nc].describe().T.round(3))
        oc = cat_cols(df)
        if oc:
            st.markdown("**الأعمدة التصنيفية**")
            df_view(df[oc].astype(str).describe().T)
    with t3:
        miss = df.isna().mean().mul(100).round(2).sort_values(ascending=False)
        mdf = miss.reset_index()
        mdf.columns = ["العمود", "نسبة المفقود %"]
        plot(px.bar(mdf, x="العمود", y="نسبة المفقود %",
             title="نسبة القيم المفقودة لكل عمود"), "exp_missing")
    with t4:
        col = st.selectbox("اختر عموداً", list(df.columns))
        kind = column_kind(df[col])
        if kind == "رقمي":
            bins = st.slider("عدد الفئات", 5, 100, 30)
            plot(px.histogram(df, x=col, nbins=bins,
                 marginal="box", title=f"توزيع {col}"), "exp_hist")
        elif kind == "تاريخ/وقت":
            cnt = df[col].dt.to_period("M").astype(
                str).value_counts().sort_index().reset_index()
            cnt.columns = [col, "العدد"]
            plot(px.bar(cnt, x=col, y="العدد",
                 title=f"عدد السجلات شهرياً — {col}"), "exp_date")
        else:
            top = st.slider("أعلى N قيمة", 3, 50, 15)
            vc = df[col].astype(str).value_counts().head(top).reset_index()
            vc.columns = [col, "العدد"]
            plot(px.bar(vc, x=col, y="العدد",
                 title=f"تكرار قيم {col}"), "exp_cat")


# ───────────────────────── التحليل الإحصائي ─────────────────────────
def descriptive(df):
    rows = []
    for c in num_cols(df):
        s = df[c].dropna()
        if s.empty:
            continue
        m = s.mode()
        mean = s.mean()
        rows.append({
            "العمود": c, "العدد": len(s), "المتوسط": mean, "الوسيط": s.median(),
            "المنوال": m.iloc[0] if len(m) else np.nan, "الانحراف المعياري": s.std(),
            "التباين": s.var(), "الأدنى": s.min(), "Q1": s.quantile(.25), "Q3": s.quantile(.75),
            "الأعلى": s.max(), "المدى": s.max() - s.min(), "الالتواء": s.skew(), "التفلطح": s.kurt(),
            "معامل الاختلاف %": s.std() / mean * 100 if mean else np.nan,
        })
    return pd.DataFrame(rows)


def page_stats():
    df = require_data()
    st.header("📐 التحليل الإحصائي")
    nc = num_cols(df)
    t1, t2, t3, t4 = st.tabs(
        ["الإحصاءات الوصفية", "الارتباطات", "التجميع والمحاور", "الاختبارات الإحصائية"])

    with t1:
        d = descriptive(df)
        if d.empty:
            st.info("لا توجد أعمدة رقمية.")
        else:
            df_view(d.round(3), hide_index=True)
        oc = cat_cols(df)
        if oc:
            st.markdown("**المنوال والتكرار للأعمدة التصنيفية**")
            rows = []
            for c in oc:
                vc = df[c].value_counts(dropna=True)
                if len(vc):
                    rows.append({"العمود": c, "عدد الفئات": len(vc), "المنوال": vc.index[0],
                                 "تكراره": int(vc.iloc[0]), "نسبته %": round(vc.iloc[0] / vc.sum() * 100, 2)})
            df_view(pd.DataFrame(rows), hide_index=True)

    with t2:
        if len(nc) < 2:
            st.info("تحتاج إلى عمودين رقميين على الأقل.")
        else:
            c1, c2 = st.columns([3, 1])
            cols = c1.multiselect("الأعمدة", nc, default=nc[:12])
            method = c2.selectbox(
                "الطريقة", ["pearson", "spearman", "kendall"])
            if len(cols) >= 2:
                corr = df[cols].corr(method=method)
                plot(px.imshow(corr, text_auto=".2f", color_continuous_scale="RdBu_r", zmin=-1, zmax=1,
                               title=f"مصفوفة الارتباط ({method})"), "stat_corr")
                pairs = corr.where(
                    np.triu(np.ones(corr.shape, dtype=bool), k=1)).stack().reset_index()
                pairs.columns = ["المتغير 1", "المتغير 2", "معامل الارتباط"]
                pairs["القوة"] = pairs["معامل الارتباط"].abs().map(
                    lambda v: "قوي جداً" if v >= .8 else "قوي" if v >= .6 else "متوسط" if v >= .4 else "ضعيف" if v >= .2 else "شبه معدوم")
                st.markdown("**أقوى الأزواج**")
                df_view(pairs.reindex(pairs["معامل الارتباط"].abs().sort_values(
                    ascending=False).index).round(3).head(15), hide_index=True)

    with t3:
        allc = list(df.columns)
        gb = st.multiselect("التجميع حسب", cat_cols(df) or allc)
        vals = st.multiselect("الأعمدة الرقمية", nc)
        aggs = st.multiselect("الدوال", [
                              "count", "sum", "mean", "median", "min", "max", "std"], default=["mean", "sum"])
        if gb and vals and aggs:
            res = df.groupby(gb, dropna=False)[vals].agg(aggs)
            res.columns = [f"{a}_{b}" for a, b in res.columns]
            df_view(res.reset_index().round(3), hide_index=True)
        elif len(gb) == 2 and not vals:
            st.markdown("**جدول تقاطعي**")
            df_view(pd.crosstab(df[gb[0]], df[gb[1]], margins=True))

    with t4:
        try:
            from scipy import stats as sps
        except ImportError:
            st.warning("ثبّت scipy لتفعيل الاختبارات: pip install scipy")
            return
        test = st.selectbox("الاختبار", ["اختبار التوزيع الطبيعي (Shapiro-Wilk)", "مقارنة المجموعات (t-test / ANOVA)",
                                         "الاستقلال بين متغيرين تصنيفيين (Chi²)", "دلالة الارتباط (Pearson)"])
        alpha = 0.05
        if test.startswith("اختبار التوزيع"):
            if nc:
                c = st.selectbox("العمود", nc)
                s = df[c].dropna()
                s = s.sample(5000, random_state=0) if len(s) > 5000 else s
                if len(s) >= 3:
                    stat, p = sps.shapiro(s)
                    st.metric("p-value", f"{p:.4g}")
                    st.write("✅ لا يوجد دليل ضد الطبيعية" if p >
                             alpha else "❌ التوزيع يختلف معنوياً عن الطبيعي")
        elif test.startswith("مقارنة"):
            if nc and cat_cols(df):
                v = st.selectbox("المتغير الرقمي", nc)
                g = st.selectbox("متغير المجموعات", cat_cols(df))
                groups = [x.dropna().values for _, x in df.groupby(g)
                          [v] if x.notna().sum() > 1]
                if 2 <= len(groups) <= 30:
                    if len(groups) == 2:
                        _, p1 = sps.ttest_ind(
                            groups[0], groups[1], equal_var=False)
                        _, p2 = sps.mannwhitneyu(groups[0], groups[1])
                        st.write(
                            f"t-test (Welch): p = **{p1:.4g}** — Mann-Whitney: p = **{p2:.4g}**")
                        p = p1
                    else:
                        _, p1 = sps.f_oneway(*groups)
                        _, p2 = sps.kruskal(*groups)
                        st.write(
                            f"ANOVA: p = **{p1:.4g}** — Kruskal-Wallis: p = **{p2:.4g}**")
                        p = p1
                    st.write("✅ فروق معنوية بين المجموعات" if p <
                             alpha else "➖ لا توجد فروق معنوية")
                else:
                    st.info("تحتاج بين 2 و30 مجموعة صالحة.")
            else:
                st.info("تحتاج عموداً رقمياً وآخر تصنيفياً.")
        elif test.startswith("الاستقلال"):
            oc = cat_cols(df)
            if len(oc) >= 2:
                a = st.selectbox("المتغير الأول", oc)
                b = st.selectbox("المتغير الثاني", [x for x in oc if x != a])
                ct = pd.crosstab(df[a], df[b])
                chi, p, dof, _ = sps.chi2_contingency(ct)
                st.write(
                    f"χ² = **{chi:.3f}**, درجات الحرية = {dof}, p = **{p:.4g}**")
                st.write("✅ يوجد ارتباط معنوي" if p <
                         alpha else "➖ لا يوجد دليل على الارتباط")
                df_view(ct)
        else:
            if len(nc) >= 2:
                a = st.selectbox("المتغير الأول", nc, key="pa")
                b = st.selectbox("المتغير الثاني", [
                                 x for x in nc if x != a], key="pb")
                d = df[[a, b]].dropna()
                if len(d) > 2:
                    r, p = sps.pearsonr(d[a], d[b])
                    st.write(f"r = **{r:.3f}**, p = **{p:.4g}**")
                    st.write("✅ ارتباط معنوي" if p < alpha else "➖ غير معنوي")


# ───────────────────────── استوديو المخططات ─────────────────────────
def build_chart(df, s):
    t, x, y, c, sz = s["type"], s.get("x"), s.get(
        "y"), s.get("color"), s.get("size")
    d = df
    kw = dict(
        color_discrete_sequence=PALETTES[s["palette"]], template=s["template"])
    agg = s.get("agg", "none")
    horiz = s.get("horizontal", False)

    if t in ("bar", "pie", "line", "area") and x:
        grp = [x] + ([c] if c and c != x else [])
        if agg == "count" or (t in ("bar", "pie") and not y):
            d = d.groupby(grp, dropna=False, observed=True).size(
            ).reset_index(name="العدد")
            y = "العدد"
        elif agg != "none" and y:
            d = d.groupby(grp, dropna=False, observed=True)[
                y].agg(agg).reset_index()
        if t in ("line", "area"):
            d = d.sort_values(x)

    if t == "scatter":
        if sz:
            d = d.dropna(subset=[sz])
        try:
            fig = px.scatter(d, x=x, y=y, color=c, size=sz, opacity=s["opacity"],
                             trendline="ols" if s.get("trend") else None, **kw)
        except Exception:
            fig = px.scatter(d, x=x, y=y, color=c, size=sz,
                             opacity=s["opacity"], **kw)
    elif t == "line":
        fig = px.line(d, x=x, y=y, color=c,
                      markers=s.get("markers", False), **kw)
    elif t == "area":
        fig = px.area(d, x=x, y=y, color=c, **kw)
    elif t == "bar":
        fig = (px.bar(d, x=y, y=x, color=c, orientation="h", barmode=s["barmode"], **kw) if horiz
               else px.bar(d, x=x, y=y, color=c, barmode=s["barmode"], **kw))
    elif t == "histogram":
        fig = px.histogram(d, x=x, color=c, nbins=s["bins"], marginal=s["marginal"] or None,
                           histnorm=s["histnorm"] or None, barmode="overlay" if c else "relative",
                           opacity=s["opacity"], **kw)
    elif t == "box":
        fig = px.box(d, x=x, y=y, color=c, points="outliers", **kw)
    elif t == "violin":
        fig = px.violin(d, x=x, y=y, color=c, box=True, **kw)
    elif t == "pie":
        fig = px.pie(d, names=x, values=y, hole=s.get("hole", 0), **kw)
    elif t == "density":
        fig = px.density_heatmap(d, x=x, y=y, nbinsx=s["bins"], nbinsy=s["bins"], template=s["template"],
                                 color_continuous_scale="Viridis")
    else:  # corr
        cols = s.get("cols") or num_cols(d)
        fig = px.imshow(d[cols].corr(method=s.get("corr_method", "pearson")), text_auto=".2f",
                        color_continuous_scale="RdBu_r", zmin=-1, zmax=1, template=s["template"])

    fig.update_layout(title=s.get("title") or None, height=s.get("height", 500),
                      legend_title_text=c or "", font=dict(family="Tajawal, sans-serif"))
    if t not in ("pie", "corr", "density"):
        if s.get("xlabel"):
            fig.update_xaxes(title_text=s["xlabel"])
        if s.get("ylabel"):
            fig.update_yaxes(title_text=s["ylabel"])
        if s.get("logy"):
            fig.update_yaxes(type="log")
    if t in ("bar", "box", "violin", "area", "line") and s.get("opacity", 1) < 1:
        fig.update_traces(opacity=s["opacity"])
    if not s.get("legend", True):
        fig.update_layout(showlegend=False)
    return fig


def opt(label, options, key=None, index=0):
    v = st.selectbox(label, [NONE] + list(options), index=index, key=key)
    return None if v == NONE else v


def page_viz():
    df = require_data()
    st.header("🎨 استوديو المخططات")
    ctrl, view = st.columns([1, 2.2])
    allc, nc = list(df.columns), num_cols(df)

    with ctrl:
        tname = st.selectbox("نوع المخطط", list(CHART_TYPES))
        t = CHART_TYPES[tname]
        spec = dict(type=t, opacity=1.0, bins=30, marginal=None,
                    histnorm=None, barmode="group")
        with st.expander("المتغيرات والمحاور", expanded=True):
            if t == "corr":
                spec["cols"] = st.multiselect("الأعمدة", nc, default=nc[:10])
                spec["corr_method"] = st.selectbox(
                    "الطريقة", ["pearson", "spearman", "kendall"])
            elif t == "histogram":
                spec["x"] = st.selectbox("المتغير", allc)
                spec["color"] = opt("التلوين حسب", cat_cols(df))
                spec["bins"] = st.slider("عدد الفئات", 5, 150, 30)
                spec["marginal"] = {"بدون": None, "صندوق": "box", "كمان": "violin", "سجادة": "rug"}[
                    st.selectbox("رسم هامشي", ["بدون", "صندوق", "كمان", "سجادة"])]
                spec["histnorm"] = {"عدد": None, "نسبة مئوية": "percent", "كثافة": "density"}[
                    st.selectbox("التطبيع", ["عدد", "نسبة مئوية", "كثافة"])]
            elif t == "pie":
                spec["x"] = st.selectbox(
                    "الفئات (الأسماء)", cat_cols(df) or allc)
                spec["y"] = opt("القيم (اختياري = العدد)", nc)
                spec["agg"] = AGG[st.selectbox("التجميع", list(
                    AGG)[1:], index=1 if spec["y"] else 0)]
                spec["hole"] = st.slider(
                    "حجم الثقب (دونات)", 0.0, 0.8, 0.0, 0.05)
            elif t in ("box", "violin"):
                spec["y"] = st.selectbox("المتغير الرقمي (Y)", nc or allc)
                spec["x"] = opt("التجميع حسب (X)", cat_cols(df))
                spec["color"] = opt("التلوين حسب", cat_cols(df))
            elif t == "density":
                spec["x"] = st.selectbox("المحور X", nc or allc)
                spec["y"] = st.selectbox(
                    "المحور Y", nc or allc, index=min(1, max(len(nc) - 1, 0)))
                spec["bins"] = st.slider("دقة الشبكة", 5, 80, 25)
            else:
                spec["x"] = st.selectbox("المحور X", allc)
                spec["y"] = opt("المحور Y", allc, index=1 if t != "bar" else 0) if t == "bar" else st.selectbox(
                    "المحور Y", allc, index=min(1, len(allc) - 1))
                spec["color"] = opt("التلوين حسب", allc)
                if t == "scatter":
                    spec["size"] = opt("الحجم حسب", nc)
                    spec["trend"] = st.checkbox("خط اتجاه (OLS)")
                else:
                    spec["agg"] = AGG[st.selectbox("التجميع", list(
                        AGG), index=3 if t in ("bar", "line", "area") else 0)]
                if t == "bar":
                    spec["barmode"] = {"متجاورة": "group", "مكدّسة": "stack", "متراكبة": "overlay"}[
                        st.selectbox("نمط الأعمدة", ["متجاورة", "مكدّسة", "متراكبة"])]
                    spec["horizontal"] = st.checkbox("أفقي")
                if t == "line":
                    spec["markers"] = st.checkbox("إظهار النقاط")
        with st.expander("التخصيص"):
            spec["title"] = st.text_input("العنوان", "")
            if t not in ("pie", "corr", "density"):
                spec["xlabel"] = st.text_input("عنوان المحور X", "")
                spec["ylabel"] = st.text_input("عنوان المحور Y", "")
                spec["logy"] = st.checkbox("مقياس لوغاريتمي للمحور Y")
            spec["palette"] = st.selectbox("لوحة الألوان", list(PALETTES))
            spec["template"] = st.selectbox("القالب", TEMPLATES, index=1)
            spec["height"] = st.slider("الارتفاع", 300, 900, 500, 50)
            if t in ("scatter", "histogram", "bar", "box", "violin", "area", "line"):
                spec["opacity"] = st.slider("الشفافية", 0.1, 1.0, 1.0, 0.05)
            spec["legend"] = st.checkbox("إظهار وسيلة الإيضاح", True)

    with view:
        try:
            fig = build_chart(df, spec)
            plot(fig, "viz_main")
            st.session_state["last_fig"] = fig
            c1, c2 = st.columns([3, 1])
            dash_title = c1.text_input(
                "اسم المخطط في لوحة التحكم", spec.get("title") or tname)
            if c2.button("➕ إضافة للوحة", type="primary"):
                st.session_state.charts.append(
                    {"title": dash_title, "spec": dict(spec)})
                log(f"إضافة مخطط «{dash_title}» للوحة التحكم")
                flash(f"أُضيف «{dash_title}» إلى لوحة التحكم.")
                st.rerun()
        except Exception as e:
            st.error(f"تعذّر رسم المخطط بهذه الإعدادات: {e}")


# ───────────────────────── لوحة التحكم ─────────────────────────
def apply_filters(df, cols):
    out = df
    for c in cols:
        k = column_kind(out[c])
        if k in ("تصنيفي", "منطقي"):
            opts = sorted(out[c].dropna().astype(str).unique())
            sel = st.sidebar.multiselect(f"تصفية: {c}", opts, key=f"flt_{c}")
            if sel:
                out = out[out[c].astype(str).isin(sel)]
        elif k == "رقمي" and out[c].notna().any():
            lo, hi = float(out[c].min()), float(out[c].max())
            if lo < hi:
                r = st.sidebar.slider(
                    f"تصفية: {c}", lo, hi, (lo, hi), key=f"flt_{c}")
                out = out[out[c].between(*r) | out[c].isna()]
        elif k == "تاريخ/وقت" and out[c].notna().any():
            lo, hi = out[c].min().date(), out[c].max().date()
            r = st.sidebar.date_input(f"تصفية: {c}", (lo, hi), key=f"flt_{c}")
            if isinstance(r, tuple) and len(r) == 2:
                out = out[out[c].between(pd.Timestamp(r[0]), pd.Timestamp(
                    r[1]) + pd.Timedelta(days=1)) | out[c].isna()]
    return out


def kpi_value(s, metric):
    if metric == "missing":
        return f"{s.isna().mean() * 100:.1f}%"
    if metric == "nunique":
        return f"{s.nunique():,}"
    if metric == "count":
        return f"{s.count():,}"
    if not pd.api.types.is_numeric_dtype(s):
        return "—"
    v = getattr(s, metric)()
    return f"{v:,.2f}" if pd.notna(v) else "—"


def dashboard_figs(df):
    figs = []
    for ch in st.session_state.charts:
        try:
            figs.append((ch["title"], build_chart(df, ch["spec"])))
        except Exception:
            figs.append((ch["title"], None))
    return figs


def page_dashboard():
    full = require_data()
    st.header("🧭 لوحة التحكم")
    fcols = st.sidebar.multiselect(
        "🎛️ أعمدة التصفية للوحة", list(full.columns), max_selections=5)
    df = apply_filters(full, fcols)
    st.caption(
        f"البيانات المعروضة بعد التصفية: {len(df):,} من {len(full):,} صف")

    with st.expander("➕ إضافة مؤشر (KPI)"):
        c1, c2, c3 = st.columns(3)
        col = c1.selectbox("العمود", list(full.columns), key="kpi_col")
        met = c2.selectbox("المقياس", list(KPI_METRICS), key="kpi_met")
        lab = c3.text_input("التسمية", f"{met} {col}")
        if st.button("إضافة المؤشر"):
            st.session_state.kpis.append(
                {"col": col, "metric": KPI_METRICS[met], "label": lab})
            st.rerun()

    if st.session_state.kpis:
        cols = st.columns(min(len(st.session_state.kpis), 4))
        for i, k in enumerate(st.session_state.kpis):
            with cols[i % len(cols)]:
                try:
                    st.metric(k["label"], kpi_value(df[k["col"]], k["metric"]))
                except KeyError:
                    st.metric(k["label"], "—")
                if st.button("🗑️", key=f"kdel{i}"):
                    st.session_state.kpis.pop(i)
                    st.rerun()
    else:
        st.info("أضف مؤشرات إحصائية من الأعلى.")

    if not st.session_state.charts:
        st.info(
            "لا توجد مخططات بعد — أنشئ مخططاً من «استوديو المخططات» ثم اضغط «إضافة للوحة».")
        return
    ncol = st.radio("عدد الأعمدة", [1, 2, 3], index=1, horizontal=True)
    grid = st.columns(ncol)
    for i, (title, fig) in enumerate(dashboard_figs(df)):
        with grid[i % ncol]:
            with st.container(border=True):
                st.markdown(f"**{title}**")
                if fig is None:
                    st.warning("تعذّر بناء المخطط (ربما حُذف أحد أعمدته).")
                else:
                    fig.update_layout(title=None, height=380)
                    plot(fig, f"dash_{i}")
                if st.button("🗑️ إزالة", key=f"cdel{i}"):
                    st.session_state.charts.pop(i)
                    st.rerun()


# ───────────────────────── التصدير ─────────────────────────
def report_html(df, figs, embed_js):
    parts = [
        "<html dir='rtl' lang='ar'><head><meta charset='utf-8'><title>تقرير تحليل البيانات</title>",
        "<style>body{font-family:Tahoma,Arial,sans-serif;margin:30px;line-height:1.7}"
        "table{border-collapse:collapse;margin:10px 0;font-size:13px;direction:ltr}"
        "td,th{border:1px solid #ccc;padding:4px 8px}th{background:#f0f0f5}h2{border-bottom:2px solid #4c6ef5;padding-bottom:4px}</style></head><body>",
        f"<h1>تقرير تحليل البيانات — {escape(str(st.session_state.name or ''))}</h1>",
        f"<p>تاريخ الإنشاء: {datetime.now():%Y-%m-%d %H:%M} — الصفوف: {len(df):,} — الأعمدة: {df.shape[1]}</p>",
        "<h2>ملخص الأعمدة</h2>", profile_table(
            df).to_html(index=False, border=0),
    ]
    d = descriptive(df)
    if not d.empty:
        parts += ["<h2>الإحصاءات الوصفية</h2>",
                  d.round(3).to_html(index=False, border=0)]
    nc = num_cols(df)
    if len(nc) >= 2:
        parts += ["<h2>مصفوفة الارتباط</h2>",
                  df[nc].corr().round(3).to_html(border=0)]
    if st.session_state.log:
        parts += ["<h2>سجل التنظيف</h2><ul>"] + \
            [f"<li>{escape(x)}</li>" for x in st.session_state.log] + ["</ul>"]
    first = True
    if figs:
        parts.append("<h2>المخططات</h2>")
    for title, fig in figs:
        if fig is None:
            continue
        parts.append(f"<h3>{escape(title)}</h3>")
        parts.append(fig.to_html(full_html=False, include_plotlyjs=(
            True if embed_js else "cdn") if first else False))
        first = False
    parts.append("</body></html>")
    return "\n".join(parts)


def page_export():
    df = require_data()
    st.header("📤 التصدير")
    name = st.session_state.name or "data"
    t1, t2, t3 = st.tabs(["البيانات", "التقارير", "المخططات"])

    with t1:
        st.caption("تُصدَّر البيانات بعد التنظيف الحالي.")
        c1, c2, c3, c4 = st.columns(4)
        c1.download_button("⬇️ CSV", df.to_csv(index=False).encode(
            "utf-8-sig"), f"{name}_clean.csv", "text/csv")
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as xw:
            df.to_excel(xw, sheet_name="البيانات", index=False)
            descriptive(df).to_excel(xw, sheet_name="الإحصاءات", index=False)
            profile_table(df).to_excel(xw, sheet_name="الأعمدة", index=False)
            pd.DataFrame({"العمليات": st.session_state.log}).to_excel(
                xw, sheet_name="سجل التنظيف", index=False)
        c2.download_button("⬇️ Excel", buf.getvalue(), f"{name}_clean.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        c3.download_button("⬇️ JSON", df.to_json(orient="records", force_ascii=False, date_format="iso", indent=2).encode("utf-8"),
                           f"{name}_clean.json", "application/json")
        with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as f:
            path = f.name
        try:
            con = sqlite3.connect(path)
            df.to_sql("data", con, index=False, if_exists="replace")
            con.close()
            with open(path, "rb") as fh:
                c4.download_button("⬇️ SQLite", fh.read(),
                                   f"{name}_clean.db", "application/x-sqlite3")
        finally:
            os.unlink(path)

    with t2:
        embed = st.checkbox(
            "تضمين مكتبة Plotly داخل الملف (يعمل دون إنترنت، حجم أكبر)")
        figs = dashboard_figs(df)
        st.write(
            f"المخططات المضمّنة في التقرير: **{len([f for _, f in figs if f is not None])}** (من لوحة التحكم)")
        html = report_html(df, figs, embed)
        st.download_button("⬇️ تقرير HTML شامل", html.encode(
            "utf-8"), f"{name}_report.html", "text/html", type="primary")
        st.caption("يمكن طباعة التقرير كملف PDF من المتصفح (Ctrl+P).")

    with t3:
        figs = [(t, f) for t, f in dashboard_figs(df) if f is not None]
        if not figs:
            st.info("لا توجد مخططات في لوحة التحكم. أضف مخططات من الاستوديو.")
        for i, (title, fig) in enumerate(figs):
            c1, c2, c3 = st.columns([3, 1, 1])
            c1.write(f"**{title}**")
            c2.download_button("HTML", fig.to_html(include_plotlyjs="cdn").encode(
                "utf-8"), f"{title}.html", "text/html", key=f"eh{i}")
            try:
                png = fig.to_image(format="png", scale=2)
                c3.download_button(
                    "PNG", png, f"{title}.png", "image/png", key=f"ep{i}")
            except Exception:
                c3.caption("PNG يتطلب kaleido")


# ───────────────────────── التنقل وتسلسل العمليات ─────────────────────────
STEP_NAMES = [p.split(" ", 1)[1] for p in PAGES]


def goto(i):
    st.session_state.page = i


def is_locked(i):
    return i > 0 and st.session_state.df is None


def step_done(i):
    if i == 0:
        return st.session_state.df is not None
    return i in st.session_state.visited and not is_locked(i)


def nav_footer(i):
    """أزرار السابق / التالي أسفل كل صفحة."""
    st.divider()
    c_prev, c_mid, c_next = st.columns([1, 1, 1])
    if i > 0:
        c_prev.button(
            f"→ السابق: {STEP_NAMES[i - 1]}", key="nav_prev", on_click=goto, args=(i - 1,))
    if i < len(PAGES) - 1:
        locked = is_locked(i + 1)
        c_next.button(f"التالي: {STEP_NAMES[i + 1]} ←", key="nav_next", type="primary",
                      on_click=goto, args=(i + 1,), disabled=locked)
        if locked:
            c_mid.caption("🔒 ارفع البيانات أولاً لفتح الخطوة التالية")


def reset_project():
    for k in ("raw", "df", "name", "upload_key", "upload_bytes", "fmt"):
        st.session_state[k] = None
    st.session_state.log, st.session_state.charts, st.session_state.kpis = [], [], []
    st.session_state.visited, st.session_state.page = {0}, 0


def render_sidebar():
    with st.sidebar:
        st.title("📊 استوديو التحليل")
        done = sum(step_done(i) for i in range(len(PAGES)))
        st.progress(done / len(PAGES),
                    text=f"التقدّم: {done} من {len(PAGES)} خطوات")
        cur = st.session_state.page
        for i, name in enumerate(PAGES):
            icon = "🔒" if is_locked(
                i) else "▶️" if i == cur else "✅" if step_done(i) else "⚪"
            st.button(f"{icon}  {i + 1}. {name.split(' ', 1)[1]}", key=f"step_{i}", on_click=goto, args=(i,),
                      type="primary" if i == cur else "secondary", disabled=is_locked(i))
        st.divider()
        df = st.session_state.df
        if df is not None:
            st.caption(f"📄 **{st.session_state.name}**")
            c1, c2 = st.columns(2)
            c1.metric("الصفوف", f"{len(df):,}")
            c2.metric("الأعمدة", df.shape[1])
            st.caption(f"🧹 عمليات التنظيف: {max(len(st.session_state.log) - 1, 0)} · "
                       f"🎨 مخططات: {len(st.session_state.charts)} · 📌 مؤشرات: {len(st.session_state.kpis)}")
            st.button("🗑️ بدء مشروع جديد", key="reset_proj",
                      on_click=reset_project)


# ───────────────────────── التطبيق الرئيسي ─────────────────────────
def main():
    init_state()
    render_sidebar()

    if st.session_state.flash:
        kind, msg = st.session_state.flash
        getattr(st, kind)(msg)
        st.session_state.flash = None

    funcs = [page_upload, page_detect, page_clean, page_explore,
             page_stats, page_viz, page_dashboard, page_export]
    cur = st.session_state.page
    if is_locked(cur):
        cur = st.session_state.page = 0
    st.session_state.visited.add(cur)
    funcs[cur]()
    nav_footer(cur)


main()
