#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
sqc_tools.py  —  الأدوات الإحصائية السبعة لمراقبة الجودة (SQC) على أي جدول بيانات
=====================================================================================

بتشتغل على أي ملف CSV / Excel / JSON، من غير ما تعدّل في الكود — بس تحدد أسماء الأعمدة.

الأدوات السبعة:
    1. checksheet  ورقة الفحص            check_sheet()
    2. histogram   المدرج التكراري        histogram()     (+ Pp / Ppk وفحص التوزيع الطبيعي)
    3. pareto      مخطط باريتو           pareto()
    4. fishbone    السبب والنتيجة        fishbone()      (رسم من قاموس أو جدول أو JSON)
    5. scatter     مخطط الانتشار         scatter()       (+ معامل الارتباط والانحدار)
    6. control     خرائط المراقبة        control_chart() (I-MR, Xbar-R, Xbar-S, p, c, u + قواعد Nelson)
    7. strat       التقسيم الطبقي        stratify()      (إحصاءات لكل مجموعة + ANOVA / Tukey / chi²)

الاستخدام من الطرفية:
    python sqc_tools.py demo                                   # بيانات تجريبية + تشغيل كل الأدوات
    python sqc_tools.py columns data.csv                       # عرض الأعمدة
    python sqc_tools.py pareto data.csv --category defect_type
    python sqc_tools.py checksheet data.csv --category defect_type --by shift
    python sqc_tools.py histogram data.csv --value weight_g --lsl 495 --usl 505
    python sqc_tools.py scatter data.csv --x temp_c --y log_cfu
    python sqc_tools.py control data.csv --value weight_g                      # I-MR
    python sqc_tools.py control data.csv --value weight_g --subgroup batch      # Xbar-R / Xbar-S
    python sqc_tools.py control data.csv --value x1 x2 x3 x4 x5                 # كل صف = مجموعة فرعية
    python sqc_tools.py control data.csv --chart p --defects bad --n inspected  # نسبة المعيب
    python sqc_tools.py control data.csv --chart c --defects n_defects          # عدد العيوب
    python sqc_tools.py strat data.csv --value weight_g --by machine shift
    python sqc_tools.py fishbone causes.json                                    # أو csv مع --category --cause

الاستخدام من بايثون:
    import sqc_tools as sqc
    df = sqc.load_table("data.csv")
    res = sqc.pareto(df, "defect_type")
    res.show(); print(res.stats["vital_few"])

المتطلبات: numpy, pandas, scipy, matplotlib  (openpyxl لو هتقرا Excel).
اختياري: arabic-reshaper + python-bidi  عشان النص العربي يظهر صح جوه الرسومات.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
import textwrap
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional, Sequence, Union

import numpy as np
import pandas as pd
from scipy import stats

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap  # noqa: E402
from matplotlib.patches import FancyBboxPatch  # noqa: E402
from matplotlib.ticker import FuncFormatter, PercentFormatter  # noqa: E402

DEFAULT_OUT = "sqc_output"

# --------------------------------------------------------------------------------------
# الألوان (لوحة مرجعية متحقق منها: أول 3 خانات آمنة لعمى الألوان في المخططات المتعددة الفئات)
# --------------------------------------------------------------------------------------
THEMES = {
    "light": dict(
        surface="#ffffff", ink="#191919", ink2="#666666", grid="#e7e7e7", axis="#c2c2c2",
        cat=["#257de0", "#f47230", "#00b894"], critical="#dc3c3d", muted="#c2c2c2",
        seq=["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"],
        box_fill="#cce3fd",
    ),
    "dark": dict(
        surface="#191919", ink="#efefef", ink2="#9c9c9c", grid="#303030", axis="#474747",
        cat=["#338ced", "#e76624", "#00a888"], critical="#dc3c3d", muted="#474747",
        seq=list(reversed(["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"])),
        box_fill="#1757ac",
    ),
}


def _theme(name: str) -> dict:
    if name not in THEMES:
        raise ValueError(f"theme لازم يكون واحد من: {list(THEMES)}")
    return THEMES[name]


def _rc(t: dict) -> dict:
    return {
        "figure.facecolor": t["surface"], "axes.facecolor": t["surface"], "savefig.facecolor": t["surface"],
        "axes.edgecolor": t["axis"], "axes.labelcolor": t["ink2"], "xtick.color": t["ink2"],
        "ytick.color": t["ink2"], "text.color": t["ink"], "axes.titlecolor": t["ink"],
        "grid.color": t["grid"], "grid.linewidth": 0.8, "grid.linestyle": "-",
        "axes.axisbelow": True, "axes.spines.top": False, "axes.spines.right": False,
        "font.family": "sans-serif", "font.sans-serif": ["DejaVu Sans"],
        "axes.titlesize": 12, "axes.titleweight": "bold", "axes.labelsize": 9.5,
        "xtick.labelsize": 8.5, "ytick.labelsize": 8.5, "legend.frameon": False, "legend.fontsize": 8.5,
        "savefig.dpi": 160,
    }


_WARNED_AR = False


def _t(s) -> str:
    """تشكيل النص العربي للرسم لو المكتبتين متاحين، وإلا يرجع النص زي ما هو مع تحذير مرة واحدة."""
    global _WARNED_AR
    s = str(s)
    if not re.search(r"[؀-ۿ]", s):
        return s
    try:
        import arabic_reshaper  # type: ignore
        from bidi.algorithm import get_display  # type: ignore
        return get_display(arabic_reshaper.reshape(s))
    except Exception:
        if not _WARNED_AR:
            warnings.warn("النص العربي في الرسومات محتاج: pip install arabic-reshaper python-bidi "
                          "(من غيرهم الحروف بتظهر مقطّعة).")
            _WARNED_AR = True
        return s


# --------------------------------------------------------------------------------------
# النتيجة الموحدة
# --------------------------------------------------------------------------------------
def _clean(obj):
    """تحويل أي نوع numpy/pandas لنوع يتحفظ في JSON (و NaN → None)."""
    if isinstance(obj, dict):
        return {str(k): _clean(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_clean(v) for v in obj]
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating, float)):
        f = float(obj)
        return None if (math.isnan(f) or math.isinf(f)) else f
    if isinstance(obj, (np.bool_,)):
        return bool(obj)
    if isinstance(obj, np.ndarray):
        return _clean(obj.tolist())
    if isinstance(obj, (pd.Timestamp,)):
        return str(obj)
    if obj is pd.NA:
        return None
    return obj


def _fmt(v):
    if isinstance(v, (float, np.floating)):
        return "nan" if math.isnan(v) else f"{v:.4g}"
    return v


@dataclass
class Result:
    tool: str
    stats: dict = field(default_factory=dict)
    table: Optional[pd.DataFrame] = None
    notes: list = field(default_factory=list)
    figure: Optional[str] = None

    def to_dict(self) -> dict:
        tbl = None
        if self.table is not None:
            tbl = self.table.reset_index().to_dict("records") if len(self.table) else []
        return _clean({"tool": self.tool, "stats": self.stats, "table": tbl,
                       "notes": self.notes, "figure": self.figure})

    def show(self) -> None:
        print(f"\n=== {self.tool} ===")
        for k, v in self.stats.items():
            print(f"  {k}: {_fmt(v)}")
        if self.table is not None and len(self.table):
            shown = self.table.round(3)
            print(shown.head(15).to_string())
            if len(shown) > 15:
                print(f"  ... ({len(shown) - 15} صف تانيين، كلهم في ملف JSON)")
        for n in self.notes:
            print("  •", n)
        if self.figure:
            print("  الرسم:", self.figure)


# --------------------------------------------------------------------------------------
# تحميل وتنظيف البيانات
# --------------------------------------------------------------------------------------
def load_table(path: Union[str, Path], sheet: Union[str, int, None] = None) -> pd.DataFrame:
    """CSV / TSV / TXT / XLSX / XLS / JSON → DataFrame."""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"الملف مش موجود: {p}")
    suf = p.suffix.lower()
    if suf in (".csv", ".tsv", ".txt"):
        df = pd.read_csv(p, sep=None, engine="python", encoding="utf-8-sig", encoding_errors="replace")
    elif suf in (".xlsx", ".xlsm", ".xls"):
        df = pd.read_excel(p, sheet_name=0 if sheet is None else sheet)
    elif suf == ".json":
        df = pd.read_json(p)
    else:
        raise ValueError(f"نوع الملف '{suf}' مش مدعوم (CSV / Excel / JSON).")
    df.columns = [str(c).strip() for c in df.columns]
    if df.empty:
        raise ValueError("الجدول فاضي.")
    return df


_AR_MAP = {ord(a): str(i) for i, a in enumerate("٠١٢٣٤٥٦٧٨٩")}
_AR_MAP.update({ord(a): str(i) for i, a in enumerate("۰۱۲۳۴۵۶۷۸۹")})
_AR_MAP[ord("٫")] = "."
_AR_MAP[ord("٬")] = ""


def _to_numeric(s: pd.Series) -> pd.Series:
    """تحويل لأرقام، ويدعم الأرقام العربية الهندية (٠١٢٣) والفاصلة العشرية العربية (٫)."""
    if not pd.api.types.is_numeric_dtype(s):
        s = s.astype("string").str.strip().str.translate(_AR_MAP)
    out = pd.to_numeric(s, errors="coerce")
    return out.astype("float64")


def _need(df: pd.DataFrame, *cols) -> None:
    for c in cols:
        if c is not None and c not in df.columns:
            raise KeyError(f"العمود '{c}' مش موجود. الأعمدة المتاحة: {list(df.columns)}")


def _num(df: pd.DataFrame, col: str, notes: list) -> pd.Series:
    """عمود رقمي (القيم غير الرقمية و inf تتحول NaN، مع تنبيه)."""
    _need(df, col)
    raw = df[col]
    s = _to_numeric(raw)
    bad = int((s.isna() & raw.notna()).sum())
    if bad:
        notes.append(f"تحذير: {bad} قيمة في العمود '{col}' مش رقمية واتجاهلت.")
    return s.replace([np.inf, -np.inf], np.nan)


def _cat(s: pd.Series) -> pd.Series:
    out = s.astype("string").str.strip()
    return out.mask(out == "", pd.NA)


def _dropped_note(notes: list, col: str, before: int, after: int) -> None:
    if after < before:
        notes.append(f"تم تجاهل {before - after} صف فيه قيمة ناقصة في '{col}'.")


def _outdir(out) -> Path:
    p = Path(out or DEFAULT_OUT)
    p.mkdir(parents=True, exist_ok=True)
    return p


def _slug(s) -> str:
    return re.sub(r"[^\w\-]+", "_", str(s), flags=re.UNICODE).strip("_")[:40] or "x"


def _save(fig, outdir: Path, name: str) -> str:
    p = outdir / f"{name}.png"
    fig.savefig(p, bbox_inches="tight")
    plt.close(fig)
    return str(p)


def _titles(ax, t: dict, title: str, sub: Optional[str] = None) -> None:
    ax.set_title(_t(title), loc="left", pad=24 if sub else 10)
    if sub:
        ax.text(0, 1.015, _t(sub), transform=ax.transAxes, ha="left", va="bottom",
                fontsize=8.5, color=t["ink2"])


def _grid(ax, axis="y") -> None:
    ax.grid(True, axis=axis)


# ======================================================================================
# 1) ورقة الفحص  Check Sheet
# ======================================================================================
def check_sheet(df: pd.DataFrame, category: str, by: Optional[str] = None, count: Optional[str] = None,
                out=None, theme: str = "light", plot: bool = True) -> Result:
    """جدول تكرارات: كل صف = نوع عيب/حدث، وكل عمود = (وردية/ماكينة/يوم...). لو `count` متحدد بيجمّع القيم."""
    notes: list = []
    _need(df, category, by, count)
    d = pd.DataFrame({"c": _cat(df[category])})
    d["b"] = _cat(df[by]) if by else "Count"
    d["v"] = _num(df, count, notes).fillna(0) if count else 1.0
    before = len(d)
    d = d.dropna(subset=["c", "b"])
    _dropped_note(notes, f"{category}/{by}" if by else category, before, len(d))
    if d.empty:
        raise ValueError("مفيش بيانات صالحة بعد التنظيف.")
    tab = d.pivot_table(index="c", columns="b", values="v", aggfunc="sum", fill_value=0)
    tab = tab.loc[tab.sum(axis=1).sort_values(ascending=False, kind="stable").index]
    tab.index.name = category
    tab.columns.name = by
    body = tab.copy()
    if by:
        tab["Total"] = tab.sum(axis=1)
        tab.loc["Total"] = tab.sum(axis=0)
    grand = float(body.to_numpy().sum())
    res = Result("ورقة الفحص (Check Sheet)", table=tab, notes=notes)
    res.stats = {"total": grand, "categories": int(body.shape[0]),
                 "top_category": str(body.index[0]), "top_share_pct": float(body.iloc[0].sum() / grand * 100)}
    if by:
        col_tot = body.sum(axis=0)
        res.stats["busiest_" + by] = str(col_tot.idxmax())
        res.notes.append(f"أكتر '{by}' فيه تكرارات: {col_tot.idxmax()} ({col_tot.max():g} من {grand:g}).")
    if plot and by:
        t = _theme(theme)
        with plt.rc_context(_rc(t)):
            fig, ax = plt.subplots(figsize=(max(5.5, 1.1 * body.shape[1] + 3), max(3.2, 0.5 * body.shape[0] + 1.6)))
            cmap = LinearSegmentedColormap.from_list("seq", t["seq"])
            arr = body.to_numpy(float)
            vmax = arr.max() if arr.max() > 0 else 1
            ax.imshow(arr, cmap=cmap, aspect="auto", vmin=0, vmax=vmax)
            ax.set_xticks(range(body.shape[1]))
            ax.set_xticklabels([_t(c) for c in body.columns])
            ax.set_yticks(range(body.shape[0]))
            ax.set_yticklabels([_t(i) for i in body.index])
            ax.grid(False)
            for s in ax.spines.values():
                s.set_visible(False)
            for i in range(arr.shape[0]):
                for j in range(arr.shape[1]):
                    light_bg = (arr[i, j] / vmax) < 0.5
                    ink_on_light = "#191919"
                    col = ink_on_light if (light_bg if theme == "light" else not light_bg) else "#ffffff"
                    ax.text(j, i, f"{arr[i, j]:g}", ha="center", va="center", fontsize=9, color=col)
            _titles(ax, t, f"Check sheet: {category} by {by}", f"total = {grand:g}")
            res.figure = _save(fig, _outdir(out), f"checksheet_{_slug(category)}_by_{_slug(by)}")
    return res


# ======================================================================================
# 2) المدرج التكراري  Histogram  (+ قدرة العملية)
# ======================================================================================
def histogram(df: pd.DataFrame, value: str, lsl: Optional[float] = None, usl: Optional[float] = None,
              target: Optional[float] = None, bins: Union[int, str] = "auto", out=None,
              theme: str = "light", plot: bool = True) -> Result:
    """توزيع قياس رقمي + فحص التوزيع الطبيعي + (لو فيه حدود مواصفات) Pp/Ppk ونسبة خارج المواصفات."""
    notes: list = []
    x = _num(df, value, notes).dropna().to_numpy()
    if len(x) < 3:
        raise ValueError(f"محتاج 3 قراءات على الأقل في '{value}' (المتاح {len(x)}).")
    if lsl is not None and usl is not None and lsl >= usl:
        raise ValueError("LSL لازم يكون أصغر من USL.")
    n = len(x)
    mean, sd = float(x.mean()), float(x.std(ddof=1))
    s = {"n": n, "mean": mean, "std": sd, "min": float(x.min()), "median": float(np.median(x)),
         "max": float(x.max())}
    res = Result("المدرج التكراري (Histogram)", notes=notes)

    if sd == 0:
        notes.append("كل القراءات متطابقة (الانحراف المعياري = 0) — مفيش توزيع يتحلل ولا قدرة تتحسب.")
    else:
        s["skewness"] = float(stats.skew(x, bias=False)) if n > 2 else float("nan")
        s["excess_kurtosis"] = float(stats.kurtosis(x, bias=False)) if n > 3 else float("nan")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            if n <= 5000:
                _, pn = stats.shapiro(x)
                s["normality_test"] = "Shapiro-Wilk"
            elif n >= 8:
                _, pn = stats.normaltest(x)
                s["normality_test"] = "D'Agostino"
            else:
                pn = float("nan")
        s["normality_p"] = float(pn)
        if pn >= 0.05:
            notes.append(f"التوزيع قريب من الطبيعي ({s.get('normality_test')} p={pn:.3f}) — مؤشرات القدرة موثوقة.")
        else:
            notes.append(f"التوزيع مش طبيعي ({s.get('normality_test')} p={pn:.3g}) — اعتبر Pp/Ppk تقريبية "
                         "(جرّب تقسيم البيانات حسب الماكينة/الوردية، فغالباً بيطلع توزيعين مخلوطين).")
        if n < 30:
            notes.append(f"العينة صغيرة (n={n}) — مؤشرات القدرة محتاجة 30+ قراءة عشان تتعوّل عليها.")

        if lsl is not None or usl is not None:
            up = (usl - mean) / (3 * sd) if usl is not None else None
            lo = (mean - lsl) / (3 * sd) if lsl is not None else None
            ppk = min(v for v in (up, lo) if v is not None)
            s.update({"LSL": lsl, "USL": usl, "Ppk": float(ppk)})
            if lsl is not None and usl is not None:
                s["Pp"] = float((usl - lsl) / (6 * sd))
            out_lo = int((x < lsl).sum()) if lsl is not None else 0
            out_hi = int((x > usl).sum()) if usl is not None else 0
            s["observed_out_of_spec"] = out_lo + out_hi
            s["observed_out_of_spec_pct"] = float((out_lo + out_hi) / n * 100)
            exp = 0.0
            if lsl is not None:
                exp += stats.norm.cdf((lsl - mean) / sd)
            if usl is not None:
                exp += stats.norm.sf((usl - mean) / sd)
            s["expected_ppm_if_normal"] = float(exp * 1e6)
            verdict = ("قادرة (≥1.33)" if ppk >= 1.33 else "هامشية (1.00–1.33)" if ppk >= 1.0
                       else "غير قادرة (<1.00)")
            notes.append(f"Ppk = {ppk:.2f} → العملية {verdict}؛ {out_lo + out_hi} قراءة "
                         f"({s['observed_out_of_spec_pct']:.1f}%) خارج المواصفات.")
            if "Pp" in s and s["Pp"] - ppk > 0.25:
                notes.append("الفرق الكبير بين Pp و Ppk معناه إن متوسط العملية مش متمركز "
                             "في نص المواصفات — اضبط المتوسط.")
            notes.append("Pp/Ppk محسوبة بالانحراف المعياري الكلي. لو البيانات متسلسلة زمنياً والعملية مستقرة "
                         "(خريطة المراقبة نظيفة) هتقارب Cp/Cpk.")
    if target is not None:
        s["target"] = target
        s["mean_minus_target"] = mean - target
    res.stats = s

    if plot:
        t = _theme(theme)
        with plt.rc_context(_rc(t)):
            fig, ax = plt.subplots(figsize=(9, 5))
            edges = np.histogram_bin_edges(x, bins=bins)
            ax.hist(x, bins=edges, color=t["cat"][0], edgecolor=t["surface"], linewidth=1.2,
                    label="Observed", zorder=2)
            lo_x, hi_x = x.min(), x.max()
            for v in (lsl, usl, target):
                if v is not None:
                    lo_x, hi_x = min(lo_x, v), max(hi_x, v)
            pad = 0.06 * (hi_x - lo_x if hi_x > lo_x else 1.0)
            ax.set_xlim(lo_x - pad, hi_x + pad)
            ax.set_ylim(0, max(1.0, np.histogram(x, bins=edges)[0].max()) * 1.32)  # مساحة فوق للتسميات
            if sd > 0:
                xs = np.linspace(*ax.get_xlim(), 400)
                ax.plot(xs, stats.norm.pdf(xs, mean, sd) * n * (edges[1] - edges[0]), color=t["cat"][1],
                        lw=1.8, label="Normal fit", zorder=3)
            ax.axvline(mean, color=t["ink"], lw=1.2, zorder=4)
            tr = ax.get_xaxis_transform()
            # التسميات في المساحة الفاضية فوق الأعمدة؛ المواصفات جوه نافذة المواصفات، والمتوسط/الهدف على جنبين
            mean_left = target is not None and target > mean
            ax.text(mean, 0.90, "mean " if mean_left else " mean", transform=tr,
                    ha="right" if mean_left else "left", va="top", fontsize=8.5, color=t["ink"])
            for v, lab, ha in ((lsl, "LSL", "left"), (usl, "USL", "right")):
                if v is not None:
                    ax.axvline(v, color=t["critical"], lw=1.4, zorder=4)
                    ax.text(v, 0.97, f" {lab} {v:g}" if ha == "left" else f"{lab} {v:g} ", transform=tr,
                            ha=ha, va="top", fontsize=8.5, color=t["ink"])
            if target is not None:
                ax.axvline(target, color=t["ink2"], lw=1.2, ls=(0, (4, 3)), zorder=4)
                ax.text(target, 0.90, f"target {target:g} " if not mean_left else f" target {target:g}",
                        transform=tr, ha="right" if not mean_left else "left", va="top", fontsize=8.5,
                        color=t["ink"])
            ax.set_xlabel(_t(value))
            ax.set_ylabel("Count")
            _grid(ax, "y")
            ax.legend(loc="upper right", bbox_to_anchor=(1, 1.1), ncol=2)
            sub = f"n={n}  mean={mean:.4g}  sd={sd:.4g}"
            if "Ppk" in s:
                sub += f"  Ppk={s['Ppk']:.2f}"
            _titles(ax, t, f"Histogram: {value}", sub)
            res.figure = _save(fig, _outdir(out), f"histogram_{_slug(value)}")
    return res


# ======================================================================================
# 3) باريتو  Pareto
# ======================================================================================
def pareto(df: pd.DataFrame, category: str, count: Optional[str] = None, top: Optional[int] = None,
           out=None, theme: str = "light", plot: bool = True) -> Result:
    """ترتيب الفئات من الأكبر للأصغر + النسبة التراكمية + تحديد 'القلة الحيوية' (اللي بتوصل 80%)."""
    notes: list = []
    _need(df, category, count)
    cat = _cat(df[category])
    if count:
        v = _num(df, count, notes).fillna(0)
        if (v < 0).any():
            raise ValueError(f"العمود '{count}' فيه قيم سالبة — باريتو محتاج أعداد/تكاليف موجبة.")
        s = v.groupby(cat).sum()
    else:
        s = cat.dropna().value_counts()
    s = s[s > 0].sort_values(ascending=False, kind="stable")
    if s.empty or s.sum() <= 0:
        raise ValueError("مفيش بيانات موجبة تتحلل.")
    total = float(s.sum())
    if (s % 1 == 0).all():
        s = s.astype("int64")
    tab = pd.DataFrame({"count": s, "percent": s / total * 100})
    tab["running_pct"] = tab["percent"].expanding().sum()
    tab.index = tab.index.astype(str)
    tab.index.name = category
    is_vital = (tab["running_pct"] - tab["percent"]) < 80.0 - 1e-9
    vital = list(tab.index[is_vital])
    res = Result("باريتو (Pareto)", table=tab, notes=notes)
    res.stats = {"total": total, "n_categories": len(tab), "top_category": tab.index[0],
                 "vital_few": vital, "vital_few_share_pct": float(tab.loc[vital[-1], "running_pct"])}
    if len(tab) == 1:
        notes.append("فيه فئة واحدة بس — باريتو ملوش لازمة هنا.")
    elif len(vital) == len(tab):
        notes.append(f"كل الفئات ({len(tab)}) لازمة عشان توصل 80% — مفيش تركّز واضح (قاعدة 80/20 مش متحققة). "
                     "جرّب تقسّم البيانات (strat) أو تفصّل أنواع العيوب أكتر.")
    else:
        notes.append(f"القلة الحيوية: {len(vital)} من {len(tab)} فئات ({', '.join(vital)}) بتمثل "
                     f"{res.stats['vital_few_share_pct']:.1f}% من الإجمالي — ركّز عليهم الأول.")

    if plot:
        t = _theme(theme)
        view, vflag = tab, is_vital.to_numpy()
        if top and len(tab) > top:
            rest = tab.iloc[top:]
            other = pd.DataFrame({"count": [rest["count"].sum()], "percent": [rest["percent"].sum()],
                                  "running_pct": [100.0]}, index=[f"Other ({len(rest)})"])
            view = pd.concat([tab.iloc[:top], other])
            vflag = np.r_[is_vital.to_numpy()[:top], False]
        with plt.rc_context(_rc(t)):
            fig, ax = plt.subplots(figsize=(max(7.5, 0.9 * len(view) + 3), 5))
            xs = np.arange(len(view))
            cols = [t["cat"][0] if f else t["muted"] for f in vflag]
            ax.bar(xs, view["count"], color=cols, width=0.72, zorder=2)
            running = view["count"].expanding().sum().to_numpy()
            ax.plot(xs, running, color=t["ink"], lw=1.8, marker="o", ms=6, mec=t["surface"], mew=1.2, zorder=3)
            ax.axhline(0.8 * total, color=t["ink2"], lw=1.0, zorder=1)
            ax.text(len(view) - 0.45, 0.8 * total, "80%  ", ha="right", va="bottom", fontsize=8.5, color=t["ink2"])
            ax.set_ylim(0, total * 1.04)
            ax.set_xlim(-0.6, len(view) - 0.4)
            # محور أيمن = نفس المقياس بس بالنسبة المئوية (مش مقياس تاني مستقل)
            sec = ax.secondary_yaxis("right", functions=(lambda c: c / total * 100, lambda p: p * total / 100))
            sec.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}%"))
            sec.set_ylabel("Running %")
            ax.set_xticks(xs)
            wrapped = [textwrap.fill(_t(i), 14) for i in view.index]
            ax.set_xticklabels(wrapped, rotation=0 if len(view) <= 6 else 30,
                               ha="center" if len(view) <= 6 else "right")
            ax.set_ylabel("Count" if not count else _t(count))
            _grid(ax, "y")
            k = min(len(vital) - 1, len(view) - 1)
            ax.annotate(f"{view['running_pct'].iloc[k]:.0f}%", (k, running[k]), textcoords="offset points",
                        xytext=(0, -16), ha="center", fontsize=8.5, color=t["ink"])
            _titles(ax, t, f"Pareto: {category}",
                    f"n={total:g}  |  vital few = {len(vital)} of {len(tab)} categories "
                    f"({res.stats['vital_few_share_pct']:.0f}%)")
            res.figure = _save(fig, _outdir(out), f"pareto_{_slug(category)}")
    return res


# ======================================================================================
# 4) السبب والنتيجة  Fishbone / Ishikawa
# ======================================================================================
def fishbone(causes: dict, effect: str = "Problem", out=None, theme: str = "light", plot: bool = True,
             name: Optional[str] = None) -> Result:
    """رسم عظمة السمكة من قاموس {الفئة: [الأسباب]}. الفئات الشائعة للأغذية: 6M (Man, Machine, Material,
    Method, Measurement, Mother-nature/Environment)."""
    if not isinstance(causes, dict) or not causes:
        raise ValueError("causes لازم يكون قاموس {فئة: [أسباب]} مش فاضي.")
    clean = {}
    for k, v in causes.items():
        items = [str(i).strip() for i in (v if isinstance(v, (list, tuple)) else [v]) if str(i).strip()]
        if items:
            clean[str(k).strip()] = list(dict.fromkeys(items))
    if not clean:
        raise ValueError("مفيش أسباب صالحة.")
    if len(clean) > 10:
        raise ValueError("أكتر من 10 فئات — قسّمهم على أكتر من رسمة.")
    tab = pd.DataFrame({"n_causes": {k: len(v) for k, v in clean.items()},
                        "causes": {k: " ; ".join(v) for k, v in clean.items()}})
    tab.index.name = "category"
    res = Result("السبب والنتيجة (Fishbone)", table=tab)
    res.stats = {"effect": effect, "n_categories": len(clean), "n_causes": int(tab["n_causes"].sum())}
    res.notes.append("ده رسم تنظيمي للعصف الذهني — الأسباب لازم تتأكد ببيانات (باريتو/انتشار/تقسيم طبقي) "
                     "قبل ما تتحول لإجراء تصحيحي.")
    if plot:
        t = _theme(theme)
        with plt.rc_context(_rc(t)):
            fig, ax = plt.subplots(figsize=(13.5, 7.8))
            ax.set_xlim(0, 100)
            ax.set_ylim(-52, 52)
            ax.axis("off")
            ax.plot([3, 80], [0, 0], color=t["ink"], lw=2.4, solid_capstyle="round")
            ax.add_patch(FancyBboxPatch((80.5, -8), 18, 16, boxstyle="round,pad=0.3,rounding_size=1.6",
                                        fc=t["cat"][0], ec="none"))
            ax.text(89.5, 0, textwrap.fill(_t(effect), 15), ha="center", va="center", color="#ffffff",
                    fontsize=10.5, fontweight="bold")
            cats = list(clean.items())
            groups = ((cats[0::2], +1), (cats[1::2], -1))
            for group, sign in groups:
                k = len(group)
                for i, (cat, items) in enumerate(group):
                    xk = 77 - i * (70 / max(k, 1))
                    x_end, y_end = xk - 12, sign * 40
                    ax.plot([x_end, xk], [y_end, 0], color=t["ink"], lw=1.8, solid_capstyle="round")
                    ax.text(x_end, sign * 44.5, textwrap.fill(_t(cat), 18), ha="center", va="center",
                            fontsize=10, fontweight="bold", color=t["ink"],
                            bbox=dict(boxstyle="round,pad=0.45", fc=t["surface"], ec=t["axis"], lw=1.2))
                    m = len(items)
                    fs = 9.5 if m <= 4 else 8.5 if m <= 6 else 7.5
                    for j, item in enumerate(items):
                        tt = 0.22 + 0.68 * (j / (m - 1)) if m > 1 else 0.55
                        px, py = xk - 12 * tt, sign * 40 * tt
                        ax.plot([px - 13, px], [py, py], color=t["ink2"], lw=1.0)
                        # النص يتزاح شمال شوية عشان العظمة المائلة ما تلمسوش
                        ax.text(px - 2.6, py + (0.6 if sign > 0 else -0.6), textwrap.fill(_t(item), 22),
                                ha="right", va="bottom" if sign > 0 else "top", fontsize=fs, color=t["ink"],
                                linespacing=1.05)
            fig.suptitle(_t(f"Cause & effect: {effect}"), x=0.125, y=0.95, ha="left", fontsize=12,
                         fontweight="bold", color=t["ink"])
            res.figure = _save(fig, _outdir(out), f"fishbone_{_slug(name or effect)}")
    return res


def fishbone_from_table(df: pd.DataFrame, category: str, cause: str, effect: str = "Problem", **kw) -> Result:
    """نفس الرسم بس من جدول فيه عمود فئة وعمود سبب."""
    _need(df, category, cause)
    d = pd.DataFrame({"c": _cat(df[category]), "s": _cat(df[cause])}).dropna()
    if d.empty:
        raise ValueError("مفيش صفوف فيها فئة وسبب معاً.")
    causes = {k: list(g["s"]) for k, g in d.groupby("c", sort=False)}
    return fishbone(causes, effect=effect, **kw)


# ======================================================================================
# 5) مخطط الانتشار  Scatter
# ======================================================================================
def scatter(df: pd.DataFrame, x: str, y: str, group: Optional[str] = None, out=None,
            theme: str = "light", plot: bool = True) -> Result:
    """علاقة بين متغيرين: Pearson و Spearman وخط الانحدار و R²."""
    notes: list = []
    _need(df, x, y, group)
    d = pd.DataFrame({"x": _num(df, x, notes), "y": _num(df, y, notes)})
    if group:
        d["g"] = _cat(df[group])
    before = len(d)
    d = d.dropna(subset=["x", "y"])
    _dropped_note(notes, f"{x}/{y}", before, len(d))
    n = len(d)
    if n < 3:
        raise ValueError(f"محتاج 3 أزواج قراءات على الأقل (المتاح {n}).")
    res = Result("مخطط الانتشار (Scatter)", notes=notes)
    s = {"n": n}
    if d["x"].nunique() < 2 or d["y"].nunique() < 2:
        notes.append("أحد المتغيرين ثابت القيمة — مفيش ارتباط يتحسب.")
        res.stats = s
        slope = intercept = None
    else:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            pr, pp = stats.pearsonr(d["x"], d["y"])
            sr, sp = stats.spearmanr(d["x"], d["y"])
            lr = stats.linregress(d["x"], d["y"])
        slope, intercept = float(lr.slope), float(lr.intercept)
        s.update({"pearson_r": float(pr), "pearson_p": float(pp), "spearman_rho": float(sr),
                  "spearman_p": float(sp), "slope": slope, "intercept": intercept,
                  "r_squared": float(lr.rvalue ** 2), "slope_stderr": float(lr.stderr)})
        a = abs(pr)
        strength = "قوية" if a >= 0.7 else "متوسطة" if a >= 0.3 else "ضعيفة"
        direction = "طردية" if pr > 0 else "عكسية"
        sig = "معنوية إحصائياً" if pp < 0.05 else "مش معنوية إحصائياً"
        notes.append(f"علاقة {direction} {strength} (r={pr:.2f}, R²={lr.rvalue ** 2:.2f}) و{sig} (p={pp:.3g}).")
        if abs(pr - sr) > 0.2:
            notes.append("فرق واضح بين Pearson و Spearman → ممكن العلاقة مش خطية أو فيه قيم شاذة؛ بُص على الرسم.")
        if n < 10:
            notes.append(f"عدد القراءات قليل (n={n}) — النتيجة غير مستقرة.")
        notes.append("الارتباط مش معناه سببية: اتأكد بالمنطق التقني أو بتجربة مضبوطة.")
        res.stats = s

    if plot:
        t = _theme(theme)
        with plt.rc_context(_rc(t)):
            fig, ax = plt.subplots(figsize=(8, 5.4))
            alpha = 0.85 if n <= 300 else 0.5
            markers = ["o", "s", "^"]
            if group:
                counts = d["g"].value_counts()
                keep = list(counts.index[:3])
                if len(counts) > 3:
                    notes.append(f"الرسم بيلوّن أكبر 3 مجموعات بس؛ باقي {len(counts) - 3} مجموعة اتجمعت في 'Other' "
                                 "(للحفاظ على وضوح الألوان).")
                for gi, g in enumerate(keep):
                    sub = d[d["g"] == g]
                    ax.scatter(sub["x"], sub["y"], s=40, color=t["cat"][gi], marker=markers[gi],
                               edgecolors=t["surface"], linewidths=0.9, alpha=alpha, label=_t(g), zorder=3)
                rest = d[~d["g"].isin(keep)]
                if len(rest):
                    ax.scatter(rest["x"], rest["y"], s=40, color=t["muted"], marker="D", edgecolors=t["surface"],
                               linewidths=0.9, alpha=alpha, label="Other", zorder=2)
                ax.legend(loc="upper right", bbox_to_anchor=(1, 1.12), ncol=4, title=None)
            else:
                ax.scatter(d["x"], d["y"], s=40, color=t["cat"][0], edgecolors=t["surface"], linewidths=0.9,
                           alpha=alpha, zorder=3)
            if slope is not None:
                xs = np.array([d["x"].min(), d["x"].max()])
                ax.plot(xs, intercept + slope * xs, color=t["ink"], lw=1.6, zorder=4)
            ax.set_xlabel(_t(x))
            ax.set_ylabel(_t(y))
            _grid(ax, "both")
            sub = f"n={n}"
            if "pearson_r" in s:
                sub += f"  r={s['pearson_r']:.2f}  R²={s['r_squared']:.2f}  y = {intercept:.4g} + {slope:.4g}·x"
            _titles(ax, t, f"Scatter: {y} vs {x}", sub)
            res.figure = _save(fig, _outdir(out), f"scatter_{_slug(y)}_vs_{_slug(x)}")
    return res


# ======================================================================================
# 6) خرائط المراقبة  Control Charts
# ======================================================================================
# ثوابت الخرائط (d2, d3) لحجم المجموعة 2..10 — بتتفحص في الاختبارات بالتكامل العددي.
_D2 = {2: 1.128, 3: 1.693, 4: 2.059, 5: 2.326, 6: 2.534, 7: 2.704, 8: 2.847, 9: 2.970, 10: 3.078}
_D3 = {2: 0.853, 3: 0.888, 4: 0.880, 5: 0.864, 6: 0.848, 7: 0.833, 8: 0.820, 9: 0.808, 10: 0.797}

RULES = {
    "R1": "نقطة خارج حدود الـ 3σ",
    "R2": "9 نقاط متتالية في نفس جهة الخط المركزي (انزياح في المتوسط)",
    "R3": "6 نقاط متتالية صاعدة أو هابطة (اتجاه)",
    "R5": "2 من 3 نقاط متتالية خارج 2σ في نفس الجهة",
    "R6": "4 من 5 نقاط متتالية خارج 1σ في نفس الجهة",
}


def _c4(n: int) -> float:
    return math.sqrt(2.0 / (n - 1)) * math.gamma(n / 2.0) / math.gamma((n - 1) / 2.0)


def _signals(y, cl, ucl, lcl, sigma, full: bool) -> dict:
    """قواعد Nelson / Western Electric. full=False → قاعدة الحدود بس (لخرائط المدى / MR / S)."""
    y = np.asarray(y, float)
    cl, ucl, lcl, sigma = (np.broadcast_to(np.asarray(a, float), y.shape) for a in (cl, ucl, lcl, sigma))
    out: dict = {}
    with np.errstate(invalid="ignore", divide="ignore"):
        r1 = np.where((y > ucl) | (y < lcl))[0]
        if len(r1):
            out["R1"] = r1.tolist()
        if not full:
            return out
        z = (y - cl) / np.where(sigma > 0, sigma, np.nan)
    n = len(y)
    r2, r3, r5, r6 = [], [], [], []
    for i in range(n):
        if i >= 8:
            w = z[i - 8:i + 1]
            if np.all(w > 0) or np.all(w < 0):
                r2.append(i)
        if i >= 5:
            dd = np.diff(z[i - 5:i + 1])
            if np.all(dd > 0) or np.all(dd < 0):
                r3.append(i)
        if i >= 2:
            w = z[i - 2:i + 1]
            if (z[i] > 2 and np.sum(w > 2) >= 2) or (z[i] < -2 and np.sum(w < -2) >= 2):
                r5.append(i)
        if i >= 4:
            w = z[i - 4:i + 1]
            if (z[i] > 1 and np.sum(w > 1) >= 4) or (z[i] < -1 and np.sum(w < -1) >= 4):
                r6.append(i)
    for k, v in (("R2", r2), ("R3", r3), ("R5", r5), ("R6", r6)):
        if v:
            out[k] = v
    return out


def _panel(name, y, cl, ucl, lcl, sigma, full) -> dict:
    y = np.asarray(y, float)
    m = len(y)
    b = lambda a: np.broadcast_to(np.asarray(a, float), (m,)).copy()  # noqa: E731
    p = dict(name=name, y=y, cl=b(cl), ucl=b(ucl), lcl=b(lcl), sigma=b(sigma), full=full)
    p["signals"] = _signals(y, p["cl"], p["ucl"], p["lcl"], p["sigma"], full)
    return p


def _subgroup_matrix(d: pd.DataFrame, vals: list, subgroup: Optional[str], notes: list):
    """يرجّع (مصفوفة m×n، تسميات المجموعات). صيغتين: عمود قيم + عمود مجموعة، أو عدة أعمدة (كل صف مجموعة)."""
    if len(vals) > 1:
        sub = pd.concat([_num(d, v, notes) for v in vals], axis=1)
        keep = sub.notna().all(axis=1)
        if (~keep).any():
            notes.append(f"تم تجاهل {int((~keep).sum())} صف فيه قراءة ناقصة في أعمدة المجموعة.")
        return sub[keep].to_numpy(float), [str(i) for i in sub.index[keep]]
    s = _num(d, vals[0], notes)
    _need(d, subgroup)
    tmp = pd.DataFrame({"g": d[subgroup], "v": s}).dropna()
    groups = {k: v.to_numpy() for k, v in tmp.groupby("g", sort=False)["v"]}
    sizes = pd.Series({k: len(v) for k, v in groups.items()})
    n_mode = int(sizes.mode().iloc[0])
    bad = sizes[sizes != n_mode]
    if len(bad):
        notes.append(f"حجم المجموعة المعتاد = {n_mode}؛ اتجاهلت {len(bad)} مجموعة حجمها مختلف: "
                     f"{', '.join(map(str, list(bad.index)[:8]))}{'…' if len(bad) > 8 else ''}.")
    keys = [k for k in groups if len(groups[k]) == n_mode]
    return np.vstack([groups[k] for k in keys]), [str(k) for k in keys]


def _build_variable(vals, subgroup, d, chart, k_base, notes):
    """يبني خريطة المتغيرات (I-MR أو Xbar-R أو Xbar-S) ويرجّع (panels, labels, params)."""
    if chart == "imr":
        if len(vals) != 1 or subgroup:
            raise ValueError("I-MR بتاخد عمود قيم واحد من غير مجموعات فرعية.")
        s = _num(d, vals[0], notes)
        keep = s.notna()
        _dropped_note(notes, vals[0], len(s), int(keep.sum()))
        x = s[keep].to_numpy(float)
        labels = [str(i + 1) for i in range(len(x))]
        arr = x.reshape(-1, 1)
    else:
        arr, labels = _subgroup_matrix(d, vals, subgroup, notes)
        if arr.shape[1] == 1:
            notes.append("حجم المجموعة = 1 → اتحولت لخريطة I-MR.")
            chart, x = "imr", arr[:, 0]
        else:
            x = None
    m = arr.shape[0]
    if m < 2:
        raise ValueError(f"محتاج نقطتين/مجموعتين على الأقل (المتاح {m}).")
    k = int(k_base) if k_base else m
    if not (2 <= k <= m):
        raise ValueError(f"baseline لازم بين 2 و {m}.")
    if k < 20:
        notes.append(f"تحذير: الحدود محسوبة من {k} نقطة/مجموعة بس — المرجع 20–25 على الأقل عشان تبقى موثوقة.")
    params = {"chart": chart, "baseline_points": k}

    if chart == "imr":
        base = x[:k]
        mean = float(base.mean())
        mrbar = float(np.abs(np.diff(base)).mean())
        sigma = mrbar / 1.128
        mr = np.r_[np.nan, np.abs(np.diff(x))]
        panels = [
            _panel("Individuals (I)", x, mean, mean + 3 * sigma, mean - 3 * sigma, sigma, True),
            _panel("Moving range (MR)", mr, mrbar, 3.267 * mrbar, 0.0, np.nan, False),
        ]
        params.update(center=mean, sigma_est=sigma, mr_bar=mrbar)
        return panels, [str(i + 1) for i in range(len(x))], params

    n = arr.shape[1]
    xb = arr.mean(axis=1)
    grand = float(xb[:k].mean())
    params["subgroup_size"] = n
    if n <= 10:
        R = arr.max(axis=1) - arr.min(axis=1)
        rbar = float(R[:k].mean())
        d2, d3 = _D2[n], _D3[n]
        sig_x = rbar / (d2 * math.sqrt(n))
        d4v, d3v = 1 + 3 * d3 / d2, max(0.0, 1 - 3 * d3 / d2)
        panels = [
            _panel("Subgroup mean (X̄)", xb, grand, grand + 3 * sig_x, grand - 3 * sig_x, sig_x, True),
            _panel("Subgroup range (R)", R, rbar, d4v * rbar, d3v * rbar, np.nan, False),
        ]
        params.update(center=grand, sigma_est=rbar / d2, r_bar=rbar)
    else:
        sv = arr.std(axis=1, ddof=1)
        sbar = float(sv[:k].mean())
        c4 = _c4(n)
        sig_x = sbar / (c4 * math.sqrt(n))
        k3 = 3 * math.sqrt(1 - c4 ** 2) / c4
        panels = [
            _panel("Subgroup mean (X̄)", xb, grand, grand + 3 * sig_x, grand - 3 * sig_x, sig_x, True),
            _panel("Subgroup std dev (S)", sv, sbar, (1 + k3) * sbar, max(0.0, 1 - k3) * sbar, np.nan, False),
        ]
        params.update(center=grand, sigma_est=sbar / c4, s_bar=sbar, chart="xbar-s")
    return panels, labels, params


def _build_attribute(chart, d, defects, n_col, k_base, notes):
    _need(d, defects, n_col)
    dd = _num(d, defects, notes)
    if chart in ("p", "u") and not n_col:
        raise ValueError(f"خريطة {chart} محتاجة --n (عمود حجم العينة/وحدات الفحص).")
    nn = _num(d, n_col, notes) if n_col else pd.Series(1.0, index=d.index)
    tmp = pd.DataFrame({"d": dd, "n": nn}).dropna()
    _dropped_note(notes, defects, len(d), len(tmp))
    m = len(tmp)
    if m < 2:
        raise ValueError(f"محتاج نقطتين على الأقل (المتاح {m}).")
    if (tmp["d"] < 0).any():
        raise ValueError("عدد العيوب لازم يكون ≥ 0.")
    if (tmp["n"] <= 0).any():
        raise ValueError("حجم العينة لازم يكون > 0.")
    if chart == "p" and (tmp["d"] > tmp["n"]).any():
        raise ValueError("في صفوف فيها عدد معيب أكبر من حجم العينة — راجع الأعمدة.")
    k = int(k_base) if k_base else m
    if not (2 <= k <= m):
        raise ValueError(f"baseline لازم بين 2 و {m}.")
    if k < 20:
        notes.append(f"تحذير: الحدود محسوبة من {k} نقطة بس — المرجع 20–25 على الأقل.")
    dv, nv = tmp["d"].to_numpy(float), tmp["n"].to_numpy(float)
    params = {"chart": chart, "baseline_points": k}
    if chart == "p":
        pbar = dv[:k].sum() / nv[:k].sum()
        y, sig = dv / nv, np.sqrt(pbar * (1 - pbar) / nv)
        panel = _panel("Proportion defective (p)", y, pbar, np.minimum(1, pbar + 3 * sig),
                       np.maximum(0, pbar - 3 * sig), sig, True)
        params["center"] = float(pbar)
    elif chart == "u":
        ubar = dv[:k].sum() / nv[:k].sum()
        y, sig = dv / nv, np.sqrt(ubar / nv)
        panel = _panel("Defects per unit (u)", y, ubar, ubar + 3 * sig, np.maximum(0, ubar - 3 * sig), sig, True)
        params["center"] = float(ubar)
    else:  # c
        cbar = dv[:k].mean()
        sig = math.sqrt(cbar)
        panel = _panel("Defect count (c)", dv, cbar, cbar + 3 * sig, max(0.0, cbar - 3 * sig), sig, True)
        params["center"] = float(cbar)
    if params["center"] == 0:
        notes.append("متوسط العيوب = 0 → مفيش تباين تتحسب منه حدود.")
    return [panel], [str(i + 1) for i in range(m)], params


def control_chart(df: pd.DataFrame, value: Union[str, Sequence[str], None] = None, chart: str = "auto",
                  subgroup: Optional[str] = None, defects: Optional[str] = None, n: Optional[str] = None,
                  order: Optional[str] = None, baseline: Optional[int] = None, out=None,
                  theme: str = "light", plot: bool = True) -> Result:
    """
    خرائط المراقبة. نوع الخريطة (chart):
      auto  : imr لو عمود قيم واحد، xbar لو فيه subgroup أو أكتر من عمود قيم
      imr   : قياسات فردية (I + MR)
      xbar  : مجموعات فرعية (X̄-R لو الحجم ≤ 10، X̄-S لو أكبر)
      p     : نسبة المعيب   (defects = عدد المعيب، n = حجم العينة)
      np/c  : c = عدد العيوب (مساحة ثابتة)
      u     : عيوب لكل وحدة (defects = عدد العيوب، n = وحدات الفحص)
    order    : عمود لترتيب البيانات زمنياً (لو الملف مش مرتب).
    baseline : احسب الحدود من أول N نقطة/مجموعة بس (Phase II) — مفيد لو العملية اتغيرت في النص.
    subgroup : لازم يكون رقم/كود فريد لكل مجموعة (مثلاً رقم الدفعة)، مش اسم الماكينة.
    """
    notes: list = []
    d = df.copy()
    if order:
        _need(d, order)
        d = d.sort_values(order, kind="stable")
    vals = [value] if isinstance(value, str) else (list(value) if value else [])
    chart = chart.lower()
    if chart == "np":
        raise ValueError("np غير مدعومة — استخدم p أو c.")
    if chart == "auto":
        if defects:
            raise ValueError("بيانات عدّ: حدد نوع الخريطة صراحة --chart p أو c أو u.")
        if not vals:
            raise ValueError("لازم تحدد --value (أو --defects مع --chart).")
        chart = "xbar" if (len(vals) > 1 or subgroup) else "imr"
    if chart not in ("imr", "xbar", "p", "c", "u"):
        raise ValueError("chart لازم يكون: auto / imr / xbar / p / c / u")
    if chart in ("imr", "xbar"):
        if not vals:
            raise ValueError("لازم تحدد --value.")
        if chart == "xbar" and len(vals) == 1 and not subgroup:
            raise ValueError("xbar محتاجة --subgroup (عمود رقم المجموعة) أو أكتر من عمود في --value.")
        panels, labels, params = _build_variable(vals, subgroup, d, chart, baseline, notes)
    else:
        if not defects:
            raise ValueError(f"خريطة {chart} محتاجة --defects.")
        panels, labels, params = _build_attribute(chart, d, defects, n, baseline, notes)

    m = len(panels[0]["y"])
    rows = []
    for p in panels:
        for rule, idxs in p["signals"].items():
            for i in idxs:
                rows.append({"chart": p["name"], "point": labels[i], "index": i + 1, "value": p["y"][i],
                             "rule": rule, "meaning": RULES[rule]})
    tab = pd.DataFrame(rows, columns=["chart", "point", "index", "value", "rule", "meaning"])
    res = Result(f"خريطة المراقبة ({params['chart'].upper()})", table=tab, notes=notes)
    main = panels[0]
    res.stats = {**params, "points": m,
                 "CL": float(np.nanmean(main["cl"])), "UCL": float(np.nanmean(main["ucl"])),
                 "LCL": float(np.nanmean(main["lcl"])),
                 "signal_points": int(tab["index"].nunique()) if len(tab) else 0}
    if len(tab):
        first = tab.sort_values("index").iloc[0]
        by_rule = tab.groupby("rule")["index"].nunique().to_dict()
        notes.append(f"العملية خارج السيطرة الإحصائية: {res.stats['signal_points']} نقطة بإشارات "
                     f"{by_rule}؛ أول إشارة عند النقطة {first['point']} ({first['rule']}: {first['meaning']}).")
        notes.append("راجع الأحداث (تغيير مورد، تشغيل، صيانة، وردية) عند النقاط دي قبل ما تعدّل الحدود.")
        if not baseline:
            notes.append("الحدود محسوبة من كل البيانات؛ لو عارف إن العملية اتغيرت في وقت معين جرّب --baseline N "
                         "عشان الحدود تتحسب من الفترة المستقرة بس.")
    else:
        notes.append("العملية تحت السيطرة الإحصائية (مفيش إشارات).")
    notes.append("حدود التحكم مش حدود المواصفات: الأولى صوت العملية، والتانية صوت العميل — "
                 "لقياس القدرة استخدم histogram مع --lsl/--usl.")

    if plot:
        res.figure = _plot_control(panels, labels, params, res, _theme(theme), _outdir(out), baseline,
                                   value if isinstance(value, str) else (defects or "multi"))
    return res


def _plot_control(panels, labels, params, res, t, outdir, baseline, label) -> str:
    k = len(panels)
    m = len(panels[0]["y"])
    heights = [3, 2] if k == 2 else [1]
    with plt.rc_context(_rc(t)):
        fig, axes = plt.subplots(k, 1, figsize=(11, 3.4 * k + 0.9), sharex=True,
                                 gridspec_kw={"height_ratios": heights, "hspace": 0.28})
        axes = np.atleast_1d(axes)
        x = np.arange(m)
        for ai, (ax, p) in enumerate(zip(axes, panels)):
            ms = 6 if m <= 60 else 0
            ax.plot(x, p["y"], color=t["cat"][0], lw=1.6, marker="o" if ms else None, ms=ms,
                    mec=t["surface"], mew=1.0, zorder=3, label="Measurement")
            for arr, ls, lw in ((p["cl"], "-", 1.2), (p["ucl"], (0, (5, 3)), 1.2), (p["lcl"], (0, (5, 3)), 1.2)):
                ax.plot(x, arr, color=t["ink2"], lw=lw, ls=ls, drawstyle="steps-mid", zorder=2)
            sig_idx = sorted({i for v in p["signals"].values() for i in v})
            if sig_idx:
                ax.plot(x[sig_idx], p["y"][sig_idx], ls="none", marker="D", ms=8, color=t["critical"],
                        mec=t["surface"], mew=1.2, zorder=5, label="Signal (rule violated)")
            ends = [("UCL", p["ucl"][-1]), ("CL", p["cl"][-1]), ("LCL", p["lcl"][-1])]
            if np.allclose(p["lcl"], 0) and p["name"].startswith(("Subgroup range", "Moving", "Subgroup std")):
                ends = ends[:2] + [("LCL", p["lcl"][-1])]
            for lab, yv in ends:
                ax.annotate(f"{lab} {yv:.4g}", xy=(1, yv), xycoords=("axes fraction", "data"),
                            xytext=(5, 0), textcoords="offset points", va="center", fontsize=8.5,
                            color=t["ink"], annotation_clip=False)
            if baseline and baseline < m:
                ax.axvspan(-0.5, baseline - 0.5, color=t["grid"], alpha=0.6, zorder=0, lw=0)
                if ai == 0:
                    ax.text(-0.3, 1.0, " limits from this baseline", transform=ax.get_xaxis_transform(),
                            va="top", fontsize=8, color=t["ink2"])
            ax.set_ylabel(p["name"], fontsize=8.5)
            if params["chart"] == "p":
                ax.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=1))
            _grid(ax, "y")
            ax.margins(x=0.02)
            if ai == 0:
                ax.legend(loc="lower right", bbox_to_anchor=(1, 1.0), ncol=2)
        ax = axes[-1]
        step = max(1, int(math.ceil(m / 25)))
        ax.set_xticks(x[::step])
        lab_txt = [_t(labels[i]) for i in range(0, m, step)]
        long = max(len(s) for s in lab_txt) > 4
        ax.set_xticklabels(lab_txt, rotation=45 if long else 0, ha="right" if long else "center")
        ax.set_xlabel("Subgroup / point")
        status = "IN CONTROL" if not res.stats["signal_points"] else f"{res.stats['signal_points']} signal point(s)"
        p0 = panels[0]
        if np.ptp(p0["ucl"]) > 1e-12 or np.ptp(p0["lcl"]) > 1e-12:  # حدود متغيرة مع حجم العينة (p / u)
            lim = f"CL={res.stats['CL']:.4g}  (limits vary with sample size)"
        else:
            lim = f"CL={res.stats['CL']:.4g}  UCL={res.stats['UCL']:.4g}  LCL={res.stats['LCL']:.4g}"
        _titles(axes[0], t, f"Control chart ({params['chart'].upper()}): {label}",
                f"{m} points  |  {lim}  |  {status}")
        return _save(fig, outdir, f"control_{params['chart']}_{_slug(label)}")


# ======================================================================================
# 7) التقسيم الطبقي  Stratification
# ======================================================================================
def stratify(df: pd.DataFrame, value: str, by: Union[str, Sequence[str]], out=None,
             theme: str = "light", plot: bool = True) -> Result:
    """
    قسّم قياس (أو عمود 0/1 للمعيب) حسب مجموعة أو أكتر (ماكينة، وردية، مورد...) وشوف المصدر الحقيقي للمشكلة.
    قياس رقمي  → n/mean/sd + Levene + ANOVA + Kruskal + Tukey + حجم التأثير η².
    عمود 0/1   → نسبة المعيب لكل مجموعة + اختبار chi².
    """
    notes: list = []
    by = [by] if isinstance(by, str) else list(by)
    if not by:
        raise ValueError("حدد عمود تقسيم واحد على الأقل (--by).")
    _need(df, value, *by)
    x = _num(df, value, notes)
    g = pd.DataFrame({b: _cat(df[b]) for b in by})
    mask = x.notna() & g.notna().all(axis=1)
    _dropped_note(notes, f"{value}/{'+'.join(by)}", len(df), int(mask.sum()))
    lab = g.loc[mask, by[0]]
    for b in by[1:]:
        lab = lab + " | " + g.loc[mask, b]
    xv = x[mask]
    if len(xv) < 3:
        raise ValueError("بيانات قليلة جداً بعد التنظيف.")
    groups = {k: v.to_numpy(float) for k, v in xv.groupby(lab, sort=True)}
    if len(groups) < 2:
        raise ValueError("المجموعات أقل من 2 — مفيش تقسيم يتعمل.")
    key = " | ".join(by)
    binary = set(np.unique(xv.to_numpy())) <= {0.0, 1.0}
    res = Result("التقسيم الطبقي (Stratification)", notes=notes)
    names = list(groups)

    if binary:
        tab = pd.DataFrame({"n": {k: len(v) for k, v in groups.items()},
                            "defects": {k: float(v.sum()) for k, v in groups.items()}})
        tab["rate_pct"] = tab["defects"] / tab["n"] * 100
        tab.index.name = key
        overall = tab["defects"].sum() / tab["n"].sum() * 100
        cont = np.vstack([tab["defects"], tab["n"] - tab["defects"]])
        s = {"mode": "defect-rate", "groups": len(tab), "overall_rate_pct": float(overall)}
        if (cont.sum(axis=1) > 0).all():
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                chi2, pc, _, exp = stats.chi2_contingency(cont)
            s.update({"chi2": float(chi2), "chi2_p": float(pc)})
            if (exp < 5).any():
                notes.append("تحذير: توقعات خلايا أقل من 5 → اختبار chi² تقريبي، قلّل التقسيم أو اجمع مجموعات.")
            worst = tab["rate_pct"].idxmax()
            if pc < 0.05:
                notes.append(f"نسبة المعيب مختلفة معنوياً بين المجموعات (chi² p={pc:.3g}) — الأعلى: "
                             f"{worst} ({tab.loc[worst, 'rate_pct']:.2f}% مقابل {overall:.2f}% إجمالي).")
            else:
                notes.append(f"مفيش فرق معنوي في نسبة المعيب بين المجموعات (p={pc:.3g}) — الاختلافات ممكن تكون صدفة.")
        else:
            notes.append("مفيش معيب (أو كله معيب) — مفيش اختبار يتعمل.")
        res.stats, res.table = s, tab
    else:
        rows = {}
        for k, v in groups.items():
            rows[k] = {"n": len(v), "mean": v.mean(), "std": v.std(ddof=1) if len(v) > 1 else np.nan,
                       "min": v.min(), "median": np.median(v), "max": v.max()}
        tab = pd.DataFrame(rows).T
        tab.index.name = key
        allv = xv.to_numpy(float)
        grand = allv.mean()
        sst = ((allv - grand) ** 2).sum()
        ssb = sum(len(v) * (v.mean() - grand) ** 2 for v in groups.values())
        eta2 = float(ssb / sst) if sst > 0 else float("nan")
        s = {"mode": "measurement", "groups": len(tab), "overall_mean": float(grand),
             "overall_std": float(allv.std(ddof=1)), "eta_squared": eta2}
        testable = [v for v in groups.values() if len(v) >= 2]
        if len(testable) >= 2 and sst > 0:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                _, pa = stats.f_oneway(*testable)
                _, pk = stats.kruskal(*testable)
                _, pl = stats.levene(*testable, center="median")
            s.update({"anova_p": float(pa), "kruskal_p": float(pk), "levene_p": float(pl)})
            hi, lo = tab["mean"].idxmax(), tab["mean"].idxmin()
            size = "كبير" if eta2 >= 0.14 else "متوسط" if eta2 >= 0.06 else "صغير" if eta2 >= 0.01 else "ضئيل"
            if pa < 0.05:
                notes.append(f"فرق معنوي في المتوسطات بين المجموعات (ANOVA p={pa:.3g})، حجم التأثير {size} "
                             f"(η²={eta2:.2f}): أعلى متوسط {hi} ({tab.loc[hi, 'mean']:.4g}) وأقل متوسط {lo} "
                             f"({tab.loc[lo, 'mean']:.4g}).")
            else:
                notes.append(f"مفيش فرق معنوي في المتوسطات (ANOVA p={pa:.3g}, η²={eta2:.2f}).")
            if pl < 0.05:
                sd_hi = tab["std"].idxmax()
                notes.append(f"التشتت مختلف بين المجموعات (Levene p={pl:.3g}) — الأعلى تشتتاً: {sd_hi} "
                             f"(sd={tab.loc[sd_hi, 'std']:.4g}).")
            else:
                notes.append(f"التشتت متقارب بين المجموعات (Levene p={pl:.3g}).")
            if (pa < 0.05) != (pk < 0.05):
                notes.append("ANOVA و Kruskal مختلفين في النتيجة → التوزيع مش طبيعي أو فيه شواذ؛ "
                             "اعتمد على Kruskal وبُص على الرسم.")
            if len(testable) >= 3 and pa < 0.05:
                try:
                    names_t = [k for k in names if len(groups[k]) >= 2]
                    tk = stats.tukey_hsd(*[groups[k] for k in names_t])
                    pairs = [f"{names_t[i]} ≠ {names_t[j]}" for i in range(len(names_t))
                             for j in range(i + 1, len(names_t)) if tk.pvalue[i, j] < 0.05]
                    s["tukey_different_pairs"] = pairs
                    if pairs:
                        notes.append("أزواج مختلفة معنوياً (Tukey): " + "؛ ".join(pairs) + ".")
                except Exception:  # noqa: BLE001
                    pass
            if len(allv) > 2000:
                notes.append("العينة كبيرة: حتى الفروق الصغيرة هتطلع معنوية — "
                             "الحكم الفعلي بحجم التأثير η² والمعنى العملي.")
        else:
            notes.append("مفيش مجموعتين فيهم قراءتين على الأقل — اختبارات الفروق اتعطلت.")
        if any(len(v) < 5 for v in groups.values()):
            notes.append("بعض المجموعات فيها أقل من 5 قراءات — قارن بحذر.")
        res.stats, res.table = s, tab

    if plot:
        t = _theme(theme)
        with plt.rc_context(_rc(t)):
            k = len(names)
            fig, ax = plt.subplots(figsize=(max(6.5, 0.95 * k + 3), 5.2))
            xs = np.arange(k)
            tick = [f"{_t(n)}\n(n={len(groups[n])})" for n in names]
            if binary:
                rates = res.table["rate_pct"].to_numpy()
                ax.bar(xs, rates, width=0.6, color=t["cat"][0], zorder=2)
                ax.axhline(res.stats["overall_rate_pct"], color=t["ink2"], lw=1.2, zorder=3)
                ax.annotate(f"overall {res.stats['overall_rate_pct']:.2f}%",
                            xy=(1, res.stats["overall_rate_pct"]), xycoords=("axes fraction", "data"),
                            xytext=(5, 0), textcoords="offset points", va="center", fontsize=8.5,
                            color=t["ink"], annotation_clip=False)
                top_i = int(np.argmax(rates))
                ax.annotate(f"{rates[top_i]:.2f}%", (top_i, rates[top_i]), xytext=(0, 4),
                            textcoords="offset points", ha="center", fontsize=8.5, color=t["ink"])
                ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:g}%"))
                ax.set_ylabel("Defect rate")
            else:
                data = [groups[n] for n in names]
                bp = ax.boxplot(data, positions=xs, widths=0.5, patch_artist=True, showfliers=False,
                                medianprops=dict(color=t["ink"], lw=1.6),
                                boxprops=dict(facecolor=t["box_fill"], edgecolor=t["cat"][0], lw=1.2),
                                whiskerprops=dict(color=t["cat"][0], lw=1.2),
                                capprops=dict(color=t["cat"][0], lw=1.2), zorder=2)
                rng = np.random.default_rng(0)
                for i, v in enumerate(data):
                    vv = v if len(v) <= 400 else rng.choice(v, 400, replace=False)
                    ax.scatter(i + rng.uniform(-0.14, 0.14, len(vv)), vv, s=14, color=t["cat"][0], alpha=0.55,
                               edgecolors="none", zorder=3)
                ax.axhline(res.stats["overall_mean"], color=t["ink2"], lw=1.2, zorder=1)
                ax.annotate(f"overall mean\n{res.stats['overall_mean']:.4g}",
                            xy=(1, res.stats["overall_mean"]), xycoords=("axes fraction", "data"),
                            xytext=(5, 0), textcoords="offset points", va="center", fontsize=8.5,
                            color=t["ink"], annotation_clip=False)
                ax.set_ylabel(_t(value))
                _ = bp
            ax.set_xticks(xs)
            ax.set_xticklabels(tick, rotation=0 if k <= 8 else 35, ha="center" if k <= 8 else "right")
            ax.set_xlim(-0.6, k - 0.4)
            _grid(ax, "y")
            if binary:
                sub = f"n={len(xv)}" + (f"  chi² p={res.stats['chi2_p']:.3g}" if "chi2_p" in res.stats else "")
            else:
                sub = f"n={len(xv)}" + (f"  ANOVA p={res.stats['anova_p']:.3g}  η²={res.stats['eta_squared']:.2f}"
                                        if "anova_p" in res.stats else "")
            _titles(ax, t, f"Stratification: {value} by {key}", sub)
            res.figure = _save(fig, _outdir(out), f"strat_{_slug(value)}_by_{_slug(key)}")
    return res


# ======================================================================================
# توزيع عام + واجهة الطرفية + بيانات تجريبية
# ======================================================================================
TOOLS = {
    "checksheet": check_sheet, "histogram": histogram, "pareto": pareto, "fishbone": fishbone,
    "scatter": scatter, "control": control_chart, "strat": stratify,
}


def analyze(df: pd.DataFrame, tool: str, **kwargs) -> Result:
    """نقطة دخول عامة: analyze(df, 'pareto', category='defect_type')."""
    if tool not in TOOLS or tool == "fishbone":
        raise ValueError(f"الأداة '{tool}' مش معروفة. المتاح: {[k for k in TOOLS if k != 'fishbone']} "
                         "(الـ fishbone بتاخد قاموس مش جدول: استخدم fishbone() أو fishbone_from_table()).")
    return TOOLS[tool](df, **kwargs)


def make_demo_data(seed: int = 7) -> dict:
    """بيانات تجريبية لمصنع عصير معبأ (وزن العبوة المستهدف 500 جم) بمشاكل معروفة ومزروعة عمداً."""
    rng = np.random.default_rng(seed)
    # (أ) الوزن: 40 دفعة × 5 عبوات؛ ماكينة B متحيزة +1.2 جم، ماكينة C أكتر تشتتاً، وانزياح +2.5 جم بعد الدفعة 28
    rows = []
    shifts = ["Morning", "Afternoon", "Night"]
    bias = {"A": 0.0, "B": 1.2, "C": 0.0}
    sd = {"A": 1.5, "B": 1.5, "C": 2.6}
    for b in range(1, 41):
        mach = "ABC"[(b - 1) % 3]
        sh = shifts[(b - 1) * 3 // 40]
        mu = 500 + bias[mach] + (2.5 if b > 28 else 0.0)
        for w in rng.normal(mu, sd[mach], 5):
            rows.append({"batch": b, "machine": mach, "shift": sh, "weight_g": round(float(w), 2)})
    fills = pd.DataFrame(rows)
    # (ب) سجل عيوب
    types = ["Underfill", "Seal leak", "Label misaligned", "Foreign particle", "Cap defect", "Dented", "Other"]
    base_p = np.array([0.30, 0.20, 0.12, 0.06, 0.05, 0.03, 0.02])
    recs = []
    for sh, extra in (("Morning", 0), ("Afternoon", 0), ("Night", 1)):
        p = base_p.copy()
        if extra:
            p[1] *= 2.5
        p = p / p.sum()
        for ty in rng.choice(types, 130, p=p):
            recs.append({"defect_type": ty, "shift": sh})
    defects = pd.DataFrame(recs).sample(frac=1, random_state=1).reset_index(drop=True)
    # (ج) درجة حرارة التخزين مقابل لوغاريتم عدد البكتيريا
    temp = rng.uniform(2, 12, 60)
    storage = pd.DataFrame({"temp_c": temp.round(1), "log_cfu": (1.0 + 0.22 * temp + rng.normal(0, 0.35, 60)).round(2)})
    # (د) فحص يومي لنسبة المعيب، يوم 22 فيه مشكلة
    n_ins = rng.integers(180, 261, 30)
    p_day = np.where(np.arange(1, 31) == 22, 0.11, 0.04)
    daily = pd.DataFrame({"day": np.arange(1, 31), "inspected": n_ins, "defective": rng.binomial(n_ins, p_day)})
    causes = {
        "effect": "Underfill",
        "causes": {
            "Man": ["Untrained operator on night shift", "Skipped start-up check"],
            "Machine": ["Filler valve wear", "Nozzle partially blocked", "Worn pump seals"],
            "Material": ["Syrup viscosity varies by supplier lot", "Foam from over-carbonated product"],
            "Method": ["No fill-weight check frequency defined", "Changeover not standardised"],
            "Measurement": ["Check-weigher not calibrated", "Bottle tare weight not updated"],
            "Environment": ["High line-side temperature", "Vibration from nearby press"],
        },
    }
    return {"fills": fills, "defects": defects, "storage": storage, "daily": daily, "causes": causes}


def run_demo(out=None, theme: str = "light") -> list:
    outdir = _outdir(out)
    data = make_demo_data()
    ddir = outdir / "demo_data"
    ddir.mkdir(exist_ok=True)
    for k in ("fills", "defects", "storage", "daily"):
        data[k].to_csv(ddir / f"{k}.csv", index=False)
    (ddir / "causes.json").write_text(json.dumps(data["causes"], ensure_ascii=False, indent=2), encoding="utf-8")
    kw = dict(out=outdir, theme=theme)
    results = [
        pareto(data["defects"], "defect_type", **kw),
        check_sheet(data["defects"], "defect_type", by="shift", **kw),
        histogram(data["fills"], "weight_g", lsl=494, usl=506, target=500, **kw),
        fishbone(data["causes"]["causes"], effect=data["causes"]["effect"], **kw),
        scatter(data["storage"], "temp_c", "log_cfu", **kw),
        control_chart(data["fills"], value="weight_g", chart="imr", **kw),
        control_chart(data["fills"], value="weight_g", subgroup="batch", **kw),
        control_chart(data["daily"], chart="p", defects="defective", n="inspected", **kw),
        stratify(data["fills"], "weight_g", by="machine", **kw),
    ]
    return results


def _save_json(res: Result, out, name: str) -> None:
    p = _outdir(out) / f"{name}.json"
    p.write_text(json.dumps(res.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")


def _build_parser() -> argparse.ArgumentParser:
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--sheet", help="اسم/رقم الشيت (Excel)")
    common.add_argument("--out", default=DEFAULT_OUT, help=f"فولدر النتائج (الافتراضي {DEFAULT_OUT})")
    common.add_argument("--theme", default="light", choices=list(THEMES))
    common.add_argument("--no-plot", action="store_true", help="من غير رسم")
    ap = argparse.ArgumentParser(prog="sqc_tools", description="الأدوات الإحصائية السبعة لمراقبة الجودة")
    sp = ap.add_subparsers(dest="cmd", required=True)

    s = sp.add_parser("demo", parents=[common], help="بيانات تجريبية وتشغيل كل الأدوات")
    s.set_defaults(file=None)
    s = sp.add_parser("columns", parents=[common], help="عرض الأعمدة وأول صفوف")
    s.add_argument("file")
    s = sp.add_parser("pareto", parents=[common])
    s.add_argument("file")
    s.add_argument("--category", required=True)
    s.add_argument("--count")
    s.add_argument("--top", type=int)
    s = sp.add_parser("checksheet", parents=[common])
    s.add_argument("file")
    s.add_argument("--category", required=True)
    s.add_argument("--by")
    s.add_argument("--count")
    s = sp.add_parser("histogram", parents=[common])
    s.add_argument("file")
    s.add_argument("--value", required=True)
    s.add_argument("--lsl", type=float)
    s.add_argument("--usl", type=float)
    s.add_argument("--target", type=float)
    s.add_argument("--bins", default="auto")
    s = sp.add_parser("scatter", parents=[common])
    s.add_argument("file")
    s.add_argument("--x", required=True)
    s.add_argument("--y", required=True)
    s.add_argument("--group")
    s = sp.add_parser("control", parents=[common])
    s.add_argument("file")
    s.add_argument("--value", nargs="+")
    s.add_argument("--chart", default="auto", choices=["auto", "imr", "xbar", "p", "c", "u"])
    s.add_argument("--subgroup")
    s.add_argument("--defects")
    s.add_argument("--n")
    s.add_argument("--order")
    s.add_argument("--baseline", type=int)
    s = sp.add_parser("strat", parents=[common])
    s.add_argument("file")
    s.add_argument("--value", required=True)
    s.add_argument("--by", nargs="+", required=True)
    s = sp.add_parser("fishbone", parents=[common])
    s.add_argument("file", help="JSON {effect, causes:{فئة:[أسباب]}} أو جدول مع --category --cause")
    s.add_argument("--category")
    s.add_argument("--cause")
    s.add_argument("--effect", default=None)
    return ap


def main(argv: Optional[Sequence[str]] = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
    except Exception:  # noqa: BLE001
        pass
    args = _build_parser().parse_args(argv)
    plot = not args.no_plot
    try:
        if args.cmd == "demo":
            for r in run_demo(args.out, args.theme):
                r.show()
            print(f"\nالملفات (رسومات + JSON + بيانات تجريبية) في: {Path(args.out).resolve()}")
            return 0
        if args.cmd == "fishbone" and Path(args.file).suffix.lower() == ".json":
            spec = json.loads(Path(args.file).read_text(encoding="utf-8"))
            if "causes" not in spec:
                spec = {"causes": spec}
            res = fishbone(spec["causes"], effect=args.effect or spec.get("effect", "Problem"), out=args.out,
                           theme=args.theme, plot=plot, name=Path(args.file).stem)
        else:
            df = load_table(args.file, args.sheet)
            kw = dict(out=args.out, theme=args.theme, plot=plot)
            if args.cmd == "columns":
                print(df.dtypes.to_string())
                print(f"\nالصفوف: {len(df)}\n")
                print(df.head(8).to_string())
                return 0
            if args.cmd == "pareto":
                res = pareto(df, args.category, args.count, args.top, **kw)
            elif args.cmd == "checksheet":
                res = check_sheet(df, args.category, args.by, args.count, **kw)
            elif args.cmd == "histogram":
                bins = int(args.bins) if str(args.bins).isdigit() else args.bins
                res = histogram(df, args.value, args.lsl, args.usl, args.target, bins, **kw)
            elif args.cmd == "scatter":
                res = scatter(df, args.x, args.y, args.group, **kw)
            elif args.cmd == "control":
                res = control_chart(df, args.value, args.chart, args.subgroup, args.defects, args.n,
                                    args.order, args.baseline, **kw)
            elif args.cmd == "strat":
                res = stratify(df, args.value, args.by, **kw)
            else:  # fishbone من جدول
                if not (args.category and args.cause):
                    raise ValueError("fishbone من جدول محتاج --category و --cause.")
                res = fishbone_from_table(df, args.category, args.cause, args.effect or "Problem", **kw)
        res.show()
        _save_json(res, args.out, f"{args.cmd}_result")
        return 0
    except (KeyError, ValueError, FileNotFoundError) as e:
        print(f"خطأ: {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
