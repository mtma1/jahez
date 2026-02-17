"""
=============================================================================
  Saudi MoE Data Analysis Dashboard
  ----------------------------------
  A production-ready Flask application that accepts Excel/CSV uploads,
  intelligently parses the data, and renders interactive Plotly.js charts
  on a formal, archival-themed dashboard.

  Dependencies: Flask, pandas, openpyxl (all pre-installed on most systems)
  Charts are rendered client-side by Plotly.js via CDN -- no server plotly needed.

  Run:  pip install flask pandas openpyxl && python app.py
=============================================================================
"""

import os
import uuid
import json
import math
import traceback
from datetime import datetime

import pandas as pd
from flask import (
    Flask, render_template, request, redirect,
    url_for, flash,
)
from werkzeug.utils import secure_filename

# ---------------------------------------------------------------------------
# App Configuration
# ---------------------------------------------------------------------------
app = Flask(__name__)
app.secret_key = os.urandom(32)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB limit
UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

ALLOWED_EXTENSIONS = {"xlsx", "xls", "csv"}

# ---------------------------------------------------------------------------
# Saudi MoE Official Color Palette
# ---------------------------------------------------------------------------
MOE_COLORS = {
    "deep_green":   "#00573F",
    "mid_green":    "#007A53",
    "light_green":  "#4EA97B",
    "gold":         "#C5A24D",
    "dark_gold":    "#A6832E",
    "cream":        "#F5F0E6",
    "dark_text":    "#1A2A1A",
    "white":        "#FFFFFF",
}

MOE_PLOTLY_SEQUENCE = [
    "#00573F", "#C5A24D", "#007A53", "#A6832E",
    "#4EA97B", "#8B7355", "#2E8B6D", "#D4A843",
    "#3CB371", "#BDB76B", "#006B4F", "#CD950C",
]

# Arabic labels for chart types
CHART_TYPE_AR = {
    "time_series":  "سلسلة زمنية",
    "bar":          "أعمدة",
    "pie":          "دائري",
    "grouped_bar":  "أعمدة مجمّعة",
    "histogram":    "توزيع تكراري",
    "heatmap":      "خريطة حرارية",
    "box":          "صندوقي",
}


# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_temp_files():
    import time
    now = time.time()
    for f in os.listdir(UPLOAD_FOLDER):
        fp = os.path.join(UPLOAD_FOLDER, f)
        if os.path.isfile(fp) and now - os.path.getmtime(fp) > 3600:
            try:
                os.remove(fp)
            except OSError:
                pass


def safe_val(v):
    """Make a value JSON-safe (handle NaN, Inf, Timestamps)."""
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.isoformat()
    if isinstance(v, pd.Timedelta):
        return str(v)
    return v


def to_list(series):
    """Convert pandas Series to JSON-safe list."""
    return [safe_val(x) for x in series.tolist()]


def read_file(filepath):
    """Read uploaded file into a Pandas DataFrame."""
    ext = filepath.rsplit(".", 1)[1].lower()
    if ext == "csv":
        for enc in ("utf-8", "utf-8-sig", "cp1256", "latin-1", "iso-8859-1"):
            try:
                df = pd.read_csv(filepath, encoding=enc)
                if len(df.columns) > 0:
                    return df
            except (UnicodeDecodeError, pd.errors.ParserError):
                continue
        raise ValueError("Unable to decode CSV.")
    elif ext in ("xlsx", "xls"):
        return pd.read_excel(filepath, engine="openpyxl")
    raise ValueError(f"Unsupported format: .{ext}")


# ---------------------------------------------------------------------------
# AUTO-DISCOVERY ENGINE
# ---------------------------------------------------------------------------
# Classifies every column as: date | numeric | category
#
#   1. Already datetime dtype                        -> date
#   2. Object: try to_datetime, >=60% valid          -> date
#   3. Numeric dtype, <=10 unique integers            -> category
#   4. Numeric dtype, >10 unique                      -> numeric
#   5. Object: try to_numeric, >=60% valid            -> numeric / category
#   6. Everything else                                -> category
# ---------------------------------------------------------------------------

def _is_string_like(series):
    """Check if series is string/object type (works with pandas 2.x and 3.x)."""
    return pd.api.types.is_string_dtype(series) or series.dtype == "object"


def classify_columns(df):
    result = {"date": [], "numeric": [], "category": []}
    for col in df.columns:
        s = df[col].dropna()
        if s.empty:
            continue

        # 1 - datetime dtype
        if str(s.dtype).startswith("datetime"):
            result["date"].append(col)
            continue

        # 2 - string-like -> try datetime
        if _is_string_like(s):
            try:
                conv = pd.to_datetime(s, format="mixed", dayfirst=False, errors="coerce")
                if conv.notna().sum() / len(s) >= 0.6:
                    df[col] = pd.to_datetime(df[col], format="mixed", errors="coerce")
                    result["date"].append(col)
                    continue
            except Exception:
                pass

        # 3/4 - numeric dtype
        if pd.api.types.is_numeric_dtype(s):
            if pd.api.types.is_integer_dtype(s) and s.nunique() <= 10:
                result["category"].append(col)
            else:
                result["numeric"].append(col)
            continue

        # 5 - string-like -> try numeric
        if _is_string_like(s):
            try:
                coerced = pd.to_numeric(s, errors="coerce")
                if coerced.notna().sum() / len(s) >= 0.6:
                    df[col] = pd.to_numeric(df[col], errors="coerce")
                    if coerced.nunique() <= 10:
                        result["category"].append(col)
                    else:
                        result["numeric"].append(col)
                    continue
            except Exception:
                pass

        # 6 - fallback
        result["category"].append(col)
    return result


# ---------------------------------------------------------------------------
# CHART GENERATION  (raw Plotly.js JSON -- no plotly Python needed)
# ---------------------------------------------------------------------------
# Selection logic:
#   date + numeric     -> Line chart (historical trend)
#   category (<=15)    -> Horizontal bar chart
#   category (<=8)     -> Also donut pie
#   category + numeric -> Grouped bar (mean per group)
#   numeric alone      -> Histogram
#   2+ numeric         -> Correlation heatmap
#   any numeric        -> Box plot
# ---------------------------------------------------------------------------

def _layout(title):
    return {
        "title": {"text": title, "font": {"family": "'Libre Baskerville', serif", "size": 15, "color": MOE_COLORS["dark_text"]}},
        "font": {"family": "'Libre Baskerville', serif", "color": MOE_COLORS["dark_text"], "size": 12},
        "paper_bgcolor": "rgba(0,0,0,0)",
        "plot_bgcolor": "rgba(245,240,230,0.35)",
        "colorway": MOE_PLOTLY_SEQUENCE,
        "hoverlabel": {"bgcolor": MOE_COLORS["deep_green"], "font": {"color": "white"}},
        "margin": {"l": 50, "r": 30, "t": 55, "b": 45},
    }


def generate_charts(df, col_types):
    charts = []
    dates = col_types["date"]
    nums  = col_types["numeric"]
    cats  = col_types["category"]

    # 1 - TIME SERIES
    for dcol in dates:
        sdf = df.sort_values(dcol).dropna(subset=[dcol])
        targets = nums[:6]
        if not targets:
            continue
        traces = []
        for i, nc in enumerate(targets):
            traces.append({
                "type": "scatter", "mode": "lines+markers",
                "x": to_list(sdf[dcol]), "y": to_list(sdf[nc]),
                "name": str(nc),
                "line": {"width": 2, "color": MOE_PLOTLY_SEQUENCE[i % len(MOE_PLOTLY_SEQUENCE)]},
                "marker": {"size": 5},
            })
        t = f"Historical Trend by {dcol}"
        t_ar = f"الاتجاه التاريخي حسب {dcol}"
        lay = _layout(t)
        lay["xaxis"] = {"title": str(dcol)}
        lay["yaxis"] = {"title": "Value"}
        lay["legend"] = {"orientation": "h", "y": -0.2}
        charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": traces, "layout": lay}), "type": "time_series", "type_ar": CHART_TYPE_AR["time_series"]})

    # 2 - CATEGORY DISTRIBUTIONS
    for cc in cats[:6]:
        vc = df[cc].dropna().astype(str).value_counts().head(15)
        if vc.empty:
            continue
        t = f"Distribution \u2014 {cc}"
        t_ar = f"التوزيع — {cc}"
        lay = _layout(t)
        lay["xaxis"] = {"title": "Count"}
        lay["yaxis"] = {"autorange": "reversed"}
        trace = {
            "type": "bar", "orientation": "h",
            "x": vc.values.tolist(), "y": vc.index.tolist(),
            "marker": {"color": MOE_COLORS["deep_green"], "line": {"color": MOE_COLORS["gold"], "width": 1}},
        }
        charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": [trace], "layout": lay}), "type": "bar", "type_ar": CHART_TYPE_AR["bar"]})

        if len(vc) <= 8:
            pt = f"Proportion \u2014 {cc}"
            pt_ar = f"النسبة — {cc}"
            pl = _layout(pt)
            ptrace = {
                "type": "pie", "hole": 0.45,
                "labels": vc.index.tolist(), "values": vc.values.tolist(),
                "marker": {"colors": MOE_PLOTLY_SEQUENCE[:len(vc)], "line": {"color": "#fff", "width": 2}},
                "textinfo": "percent+label",
            }
            charts.append({"title": pt, "title_ar": pt_ar, "json": json.dumps({"data": [ptrace], "layout": pl}), "type": "pie", "type_ar": CHART_TYPE_AR["pie"]})

    # 3 - CATEGORY x NUMERIC
    if cats and nums:
        cc = cats[0]
        tops = df[cc].dropna().astype(str).value_counts().head(12).index.tolist()
        sub = df[df[cc].astype(str).isin(tops)]
        for nc in nums[:4]:
            agg = sub.groupby(df[cc].astype(str))[nc].mean().dropna().sort_values(ascending=False).head(12)
            if agg.empty:
                continue
            t = f"Average {nc} by {cc}"
            t_ar = f"متوسط {nc} حسب {cc}"
            lay = _layout(t)
            lay["xaxis"] = {"title": str(cc)}
            lay["yaxis"] = {"title": f"Mean {nc}"}
            trace = {
                "type": "bar",
                "x": agg.index.tolist(), "y": [safe_val(v) for v in agg.values.tolist()],
                "marker": {"color": [MOE_PLOTLY_SEQUENCE[i % len(MOE_PLOTLY_SEQUENCE)] for i in range(len(agg))],
                           "line": {"color": MOE_COLORS["deep_green"], "width": 1}},
            }
            charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": [trace], "layout": lay}), "type": "grouped_bar", "type_ar": CHART_TYPE_AR["grouped_bar"]})

    # 4 - HISTOGRAMS
    for nc in nums[:6]:
        cv = df[nc].dropna()
        if cv.empty:
            continue
        t = f"Distribution \u2014 {nc}"
        t_ar = f"التوزيع — {nc}"
        lay = _layout(t)
        lay["xaxis"] = {"title": str(nc)}
        lay["yaxis"] = {"title": "Frequency"}
        trace = {
            "type": "histogram", "x": to_list(cv), "nbinsx": 30,
            "marker": {"color": MOE_COLORS["mid_green"], "line": {"color": MOE_COLORS["deep_green"], "width": 1}},
        }
        charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": [trace], "layout": lay}), "type": "histogram", "type_ar": CHART_TYPE_AR["histogram"]})

    # 5 - CORRELATION HEATMAP
    if len(nums) >= 2:
        corr = df[nums].corr()
        z = [[safe_val(round(v, 2)) for v in row] for row in corr.values]
        t = "Correlation Heatmap"
        t_ar = "خريطة الارتباط الحرارية"
        lay = _layout(t)
        trace = {
            "type": "heatmap",
            "z": z, "x": [str(c) for c in corr.columns], "y": [str(c) for c in corr.index],
            "colorscale": [[0, "#F5F0E6"], [0.5, "#C5A24D"], [1, "#00573F"]],
            "zmin": -1, "zmax": 1,
            "text": z, "texttemplate": "%{text}",
            "hovertemplate": "%{x} vs %{y}: %{z}<extra></extra>",
        }
        charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": [trace], "layout": lay}), "type": "heatmap", "type_ar": CHART_TYPE_AR["heatmap"]})

    # 6 - BOX PLOTS
    if nums:
        traces = []
        for i, nc in enumerate(nums[:8]):
            cv = df[nc].dropna()
            if cv.empty:
                continue
            traces.append({
                "type": "box", "y": to_list(cv), "name": str(nc),
                "marker": {"color": MOE_PLOTLY_SEQUENCE[i % len(MOE_PLOTLY_SEQUENCE)]},
            })
        if traces:
            t = "Value Spread (Box Plot)"
            t_ar = "التوزيع الإحصائي (الصندوقي)"
            lay = _layout(t)
            lay["yaxis"] = {"title": "Value"}
            charts.append({"title": t, "title_ar": t_ar, "json": json.dumps({"data": traces, "layout": lay}), "type": "box", "type_ar": CHART_TYPE_AR["box"]})

    return charts


def compute_summary(df, col_types):
    total = df.shape[0] * df.shape[1]
    return {
        "rows": len(df),
        "columns": len(df.columns),
        "numeric_cols": len(col_types["numeric"]),
        "category_cols": len(col_types["category"]),
        "date_cols": len(col_types["date"]),
        "missing_pct": round(float(df.isna().sum().sum() / total * 100), 1) if total else 0,
    }


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/", methods=["GET"])
def index():
    clean_temp_files()
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        flash("لم يتم اختيار ملف. يرجى اختيار ملف للرفع.", "error")
        return redirect(url_for("index"))

    file = request.files["file"]
    if file.filename == "":
        flash("لم يتم اختيار ملف. يرجى اختيار ملف للرفع.", "error")
        return redirect(url_for("index"))

    if not allowed_file(file.filename):
        flash("صيغة غير مدعومة. يرجى رفع ملفات .xlsx أو .xls أو .csv فقط.", "error")
        return redirect(url_for("index"))

    filename = secure_filename(file.filename)
    unique_name = f"{uuid.uuid4().hex}_{filename}"
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], unique_name)

    try:
        file.save(filepath)
        df = read_file(filepath)

        if df.empty:
            flash("الملف المرفوع فارغ أو لا يمكن قراءته.", "error")
            return redirect(url_for("index"))

        df.dropna(how="all", axis=0, inplace=True)
        df.dropna(how="all", axis=1, inplace=True)

        if df.empty:
            flash("لا توجد بيانات قابلة للاستخدام بعد إزالة الصفوف والأعمدة الفارغة.", "error")
            return redirect(url_for("index"))

        col_types = classify_columns(df)
        charts = generate_charts(df, col_types)
        summary = compute_summary(df, col_types)

        preview = df.head(50).fillna("\u2014")
        preview_html = preview.to_html(classes="preview-table", index=False, border=0, escape=True)

    except Exception as exc:
        traceback.print_exc()
        flash(f"خطأ في معالجة الملف: {exc}", "error")
        return redirect(url_for("index"))
    finally:
        if os.path.exists(filepath):
            os.remove(filepath)

    return render_template(
        "dashboard.html",
        charts=charts,
        summary=summary,
        preview_html=preview_html,
        filename=filename,
        col_types=col_types,
        upload_time=datetime.now().strftime("%Y-%m-%d  %H:%M"),
    )


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)