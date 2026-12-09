#!/usr/bin/env python3
"""
parse_excel.py — Phase 1 engine for the `operations-html-report` Agent Skill.

Reads an Excel (.xlsx/.xlsm/.xls) or CSV file, cleans it, infers column roles,
detects the Department column + departmental context, detects language/direction
(Arabic RTL vs English LTR), performs deep profiling (totals, averages, trends,
anomalies, distributions, top/bottom performers) and emits ONE JSON payload that
can be embedded directly into the single-file report.html.

Usage:
    python scripts/parse_excel.py <input.xlsx|.csv> [--sheet NAME] [-o profile.json]
                                  [--max-rows 20000] [--summary]

Exit codes: 0 = ok, 1 = bad input / read failure, 2 = missing dependency.

Dependencies: pandas, openpyxl (xlsx). Install with:
    pip install pandas openpyxl
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import sys
from datetime import date, datetime
from pathlib import Path

try:
    import pandas as pd
    import numpy as np
except ImportError:  # pragma: no cover
    sys.stderr.write("ERROR: pandas is required. Run: pip install pandas openpyxl\n")
    sys.exit(2)

SCRIPT_VERSION = "1.0.0"
__author__ = "a36zz"
__copyright__ = "Copyright (c) 2026 a36zz. All Rights Reserved."
__license__ = "Proprietary - All Rights Reserved"
__repo__ = "https://github.com/a36zz/operations-html-report-skill"

# ---------------------------------------------------------------------------
# Keyword dictionaries (English + Arabic). Lower-cased, matched as substrings.
# ---------------------------------------------------------------------------
ROLE_KEYWORDS = {
    "department": ["department", "dept", "division", "business unit", "bu", "section",
                   "function", "unit", "team", "cost center", "costcenter",
                   "قسم", "القسم", "الإدارة", "الادارة", "إدارة", "ادارة", "الوحدة",
                   "وحدة", "الفريق", "القطاع", "قطاع", "مركز التكلفة"],
    "date": ["date", "time", "day", "month", "period", "created", "updated", "timestamp",
             "joining", "hire", "deadline", "due", "تاريخ", "التاريخ", "الشهر", "شهر",
             "الفترة", "يوم", "وقت", "موعد"],
    "status": ["status", "state", "stage", "result", "outcome", "priority", "flag",
               "الحالة", "حالة", "المرحلة", "النتيجة", "الأولوية", "الاولوية"],
    "entity": ["employee", "name", "staff", "agent", "driver", "customer", "client",
               "vendor", "supplier", "product", "item", "sku", "project", "branch",
               "store", "site", "warehouse", "region", "manager", "owner", "rep",
               "الموظف", "اسم", "الاسم", "العميل", "المورد", "المنتج", "الصنف",
               "المشروع", "الفرع", "الموقع", "المستودع", "المنطقة", "المدير", "السائق"],
    "id": ["id", "code", "number", "no.", "no", "#", "ref", "serial", "رقم", "الرقم",
           "كود", "الكود", "المعرف", "مرجع"],
    "category": ["category", "type", "class", "group", "segment", "channel", "gender",
                 "nationality", "grade", "level", "position", "title", "role", "job",
                 "الفئة", "النوع", "التصنيف", "المجموعة", "القناة", "الجنس", "الجنسية",
                 "الدرجة", "المستوى", "المسمى", "الوظيفة"],
    "money": ["salary", "amount", "cost", "revenue", "sales", "price", "budget", "spend",
              "profit", "expense", "value", "total", "payment", "invoice", "wage",
              "الراتب", "المبلغ", "التكلفة", "الإيرادات", "الايرادات", "المبيعات",
              "السعر", "الميزانية", "الربح", "المصروف", "القيمة", "الإجمالي", "الاجمالي"],
    "percent": ["%", "percent", "rate", "ratio", "score", "sla", "utilization",
                "efficiency", "attendance", "نسبة", "معدل", "النسبة", "التقييم", "الكفاءة"],
}

# Department → profile key. Values (and file/sheet names) are matched against these.
DEPARTMENT_LEXICON = {
    "operations": ["operation", "ops", "production", "plant", "manufactur", "maintenance",
                   "quality", "qa", "facility", "facilities", "العمليات", "التشغيل",
                   "الإنتاج", "الانتاج", "الصيانة", "الجودة", "المرافق"],
    "hr": ["hr", "human resource", "people", "culture", "talent", "recruit", "payroll",
           "personnel", "الموارد البشرية", "شؤون الموظفين", "الموظفين", "التوظيف",
           "الرواتب", "الموارد"],
    "finance": ["finance", "financial", "accounting", "account", "treasury", "audit",
                "tax", "billing", "المالية", "الحسابات", "المحاسبة", "الخزينة",
                "التدقيق", "المراجعة"],
    "sales": ["sales", "commercial", "business development", "bd", "marketing",
              "retail", "account management", "المبيعات", "التسويق", "تطوير الأعمال",
              "التجاري", "التجزئة"],
    "logistics": ["logistic", "supply chain", "warehouse", "transport", "fleet",
                  "shipping", "delivery", "procurement", "purchasing", "inventory",
                  "الخدمات اللوجستية", "اللوجستية", "اللوجستيات", "سلسلة الإمداد",
                  "المستودعات", "النقل", "الأسطول", "الشحن", "التوصيل", "المشتريات",
                  "المخزون"],
    "it": ["it", "information technology", "tech", "engineering", "software",
           "digital", "data", "تقنية المعلومات", "التقنية", "الهندسة", "الرقمي"],
    "customer_service": ["customer service", "support", "call center", "contact center",
                         "customer care", "helpdesk", "خدمة العملاء", "الدعم",
                         "مركز الاتصال"],
}

DEPARTMENT_PROFILES = {
    "operations": {
        "label_en": "Operations", "label_ar": "العمليات",
        "kpis": ["Throughput / Output volume", "On-time completion %", "SLA compliance %",
                 "Downtime / Backlog", "Cost per unit", "Utilization %", "Defect / incident rate"],
        "narrative_focus": "efficiency, throughput, SLA adherence, bottlenecks and cost-to-serve",
    },
    "hr": {
        "label_en": "People & Culture", "label_ar": "الموارد البشرية",
        "kpis": ["Headcount", "Attrition / turnover %", "Average tenure", "Absence / attendance %",
                 "Payroll cost & avg salary", "Gender / nationality mix", "Performance rating distribution"],
        "narrative_focus": "workforce health, retention risk, cost of people, diversity and performance",
    },
    "finance": {
        "label_en": "Finance", "label_ar": "المالية",
        "kpis": ["Revenue / spend totals", "Budget vs actual variance", "Gross margin %",
                 "Opex by cost center", "DSO / overdue receivables", "Cash position trend"],
        "narrative_focus": "variance to budget, margin pressure, cost leakage and cash risk",
    },
    "sales": {
        "label_en": "Sales", "label_ar": "المبيعات",
        "kpis": ["Total revenue", "Deals won / win rate %", "Average deal size", "Quota attainment %",
                 "Pipeline value by stage", "Top reps / regions / products"],
        "narrative_focus": "growth, quota attainment, pipeline quality and rep/region performance",
    },
    "logistics": {
        "label_en": "Logistics & Supply Chain", "label_ar": "الخدمات اللوجستية",
        "kpis": ["Shipments / orders volume", "On-time delivery %", "Lead time (avg days)",
                 "Cost per shipment", "Inventory turnover / stock-outs", "Fleet / warehouse utilization"],
        "narrative_focus": "delivery reliability, lead times, freight cost and inventory risk",
    },
    "it": {
        "label_en": "Information Technology", "label_ar": "تقنية المعلومات",
        "kpis": ["Tickets opened / closed", "MTTR", "SLA compliance %", "Uptime %",
                 "Backlog age", "Project delivery status"],
        "narrative_focus": "service reliability, ticket backlog, resolution speed and delivery",
    },
    "customer_service": {
        "label_en": "Customer Service", "label_ar": "خدمة العملاء",
        "kpis": ["Cases handled", "First response time", "Resolution rate %", "CSAT / NPS",
                 "Escalation rate %", "Agent productivity"],
        "narrative_focus": "customer experience, response speed, resolution quality and agent load",
    },
    "general": {
        "label_en": "Operations (General)", "label_ar": "العمليات (عام)",
        "kpis": ["Total records", "Primary metric total & average", "Trend over time",
                 "Distribution by category", "Top / bottom performers", "Anomalies"],
        "narrative_focus": "overall performance, trends, concentration and outliers",
    },
}

ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
LATIN_RE = re.compile(r"[A-Za-z]")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def is_texty(s: pd.Series) -> bool:
    """True for object/str columns on pandas 1.x, 2.x and 3.x (new default 'str' dtype)."""
    return pd.api.types.is_object_dtype(s) or pd.api.types.is_string_dtype(s)


def norm(s) -> str:
    return re.sub(r"\s+", " ", str(s)).strip().lower()


def keyword_score(header: str, role: str) -> int:
    h = norm(header)
    tokens = set(re.split(r"[\s_\-/().:]+", h))
    score = 0
    for kw in ROLE_KEYWORDS[role]:
        if len(kw) <= 3 and kw.isascii():
            if kw in tokens:
                score += 2
        elif kw in h:
            score += 3 if h == kw else 2
    return score


def to_json_safe(v):
    if v is None:
        return None
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating, float)):
        f = float(v)
        return None if (math.isnan(f) or math.isinf(f)) else round(f, 4)
    if isinstance(v, (np.bool_,)):
        return bool(v)
    if isinstance(v, (pd.Timestamp, datetime, date)):
        if pd.isna(v):
            return None
        return pd.Timestamp(v).isoformat()[:19] if pd.Timestamp(v).time() != datetime.min.time() \
            else pd.Timestamp(v).date().isoformat()
    if v is pd.NaT:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v


def dedupe_headers(cols) -> list[str]:
    out, seen = [], {}
    for i, c in enumerate(cols):
        name = str(c).strip() if c is not None and not (isinstance(c, float) and math.isnan(c)) else ""
        if not name or name.lower().startswith("unnamed:"):
            name = f"Column_{i + 1}"
        base = name
        if base in seen:
            seen[base] += 1
            name = f"{base}_{seen[base]}"
        else:
            seen[base] = 1
        out.append(name)
    return out


# ---------------------------------------------------------------------------
# Loading
# ---------------------------------------------------------------------------
def load_frame(path: Path, sheet: str | None) -> tuple[pd.DataFrame, str, list[str]]:
    ext = path.suffix.lower()
    if ext in (".csv", ".txt", ".tsv"):
        sep = "\t" if ext == ".tsv" else None
        for enc in ("utf-8-sig", "utf-8", "cp1256", "latin-1"):
            try:
                df = pd.read_csv(path, sep=sep, engine="python", encoding=enc)
                return df, path.stem, [path.stem]
            except UnicodeDecodeError:
                continue
        raise ValueError("Could not decode CSV with utf-8 / cp1256 / latin-1.")
    if ext in (".xlsx", ".xlsm", ".xls"):
        sheets = pd.read_excel(path, sheet_name=None)
        names = list(sheets.keys())
        if not names:
            raise ValueError("Workbook contains no sheets.")
        if sheet:
            if sheet not in sheets:
                raise ValueError(f"Sheet '{sheet}' not found. Available: {names}")
            return sheets[sheet], sheet, names
        # Pick the sheet with the most non-empty cells (the "main" data sheet).
        best = max(names, key=lambda n: int(sheets[n].notna().sum().sum()))
        return sheets[best], best, names
    raise ValueError(f"Unsupported file type '{ext}'. Use .xlsx, .xls, .xlsm or .csv")


def fix_header_row(df: pd.DataFrame) -> pd.DataFrame:
    """If the real header is not on row 0 (title rows above the table), find it."""
    unnamed = sum(str(c).startswith("Unnamed") for c in df.columns)
    if unnamed < max(1, len(df.columns) // 2):
        return df
    for i in range(min(15, len(df))):
        row = df.iloc[i]
        filled = row.notna().sum()
        if filled >= max(2, int(0.6 * len(df.columns))) and \
                sum(isinstance(x, str) for x in row if pd.notna(x)) >= filled * 0.6:
            new = df.iloc[i + 1:].copy()
            new.columns = row.values
            return new.reset_index(drop=True)
    return df


def clean_frame(df: pd.DataFrame) -> pd.DataFrame:
    df = fix_header_row(df)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df.columns = dedupe_headers(df.columns)
    for c in df.columns:
        if is_texty(df[c]):
            df[c] = df[c].apply(lambda x: x.strip() if isinstance(x, str) else x)
            df[c] = df[c].replace({"": None, "-": None, "N/A": None, "n/a": None, "NA": None})
    # Drop trailing "Total" rows that would double-count.
    if len(df):
        first = df.columns[0]
        mask = df[first].astype(str).str.strip().str.lower().isin(
            ["total", "grand total", "الإجمالي", "الاجمالي", "المجموع"])
        df = df[~mask]
    return df.reset_index(drop=True)


# ---------------------------------------------------------------------------
# Type & role inference
# ---------------------------------------------------------------------------
def coerce_numeric(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return s
    cleaned = s.astype(str).str.replace(r"[,\s%$€£]|SAR|AED|USD|ر\.س|ريال", "", regex=True)
    # Arabic-Indic digits → Latin
    cleaned = cleaned.str.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789."))
    return pd.to_numeric(cleaned.where(s.notna()), errors="coerce")


def infer_type(name: str, s: pd.Series) -> tuple[str, pd.Series]:
    non_null = s.dropna()
    n = len(non_null)
    if n == 0:
        return "empty", s
    if pd.api.types.is_bool_dtype(s):
        return "boolean", s
    if pd.api.types.is_datetime64_any_dtype(s):
        return "datetime", s
    if pd.api.types.is_numeric_dtype(s):
        # Excel serial dates in a date-named column
        if keyword_score(name, "date") and non_null.between(20000, 60000).mean() > 0.9:
            return "datetime", pd.to_datetime(s, unit="D", origin="1899-12-30", errors="coerce")
        return "numeric", s
    num = coerce_numeric(s)
    if num.notna().sum() >= 0.9 * n:
        return "numeric", num
    if keyword_score(name, "date") or non_null.astype(str).str.match(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}").mean() > 0.8:
        dt = pd.to_datetime(s, errors="coerce", dayfirst=False)
        if dt.notna().sum() >= 0.8 * n:
            return "datetime", dt
    lower = non_null.astype(str).str.lower().unique()
    if len(lower) <= 2 and set(lower) <= {"yes", "no", "true", "false", "y", "n", "1", "0",
                                           "نعم", "لا", "active", "inactive"}:
        return "boolean", s
    uniq = non_null.nunique()
    if uniq <= max(30, int(0.05 * n)) or uniq / n < 0.5:
        return "categorical", s
    return "text", s


def assign_roles(df: pd.DataFrame, types: dict) -> dict:
    cols = list(df.columns)
    n = max(1, len(df))

    def best(role, allowed, extra=lambda c: 0):
        scored = [(keyword_score(c, role) + extra(c), c) for c in cols if types[c] in allowed]
        scored = [x for x in scored if x[0] > 0]
        return max(scored)[1] if scored else None

    roles: dict = {}
    roles["department"] = best("department", {"categorical", "text"})
    if not roles["department"]:
        # Value-based fallback: a categorical column whose values look like departments.
        cands = []
        for c in cols:
            if types[c] != "categorical":
                continue
            vals = [norm(v) for v in df[c].dropna().unique()[:60]]
            hits = sum(any(k in v for ks in DEPARTMENT_LEXICON.values() for k in ks if len(k) > 3)
                       for v in vals)
            if vals and hits / len(vals) >= 0.5:
                cands.append((hits, c))
        roles["department"] = max(cands)[1] if cands else None

    roles["date"] = best("date", {"datetime"}) or next((c for c in cols if types[c] == "datetime"), None)
    roles["status"] = best("status", {"categorical", "boolean"})
    roles["id"] = best("id", {"text", "numeric", "categorical"},
                       lambda c: 2 if df[c].nunique() >= 0.95 * n else -5)
    roles["entity"] = best("entity", {"text", "categorical"},
                           lambda c: -10 if c in (roles["department"], roles["status"], roles["id"]) else 0)

    numeric = [c for c in cols if types[c] == "numeric" and c != roles["id"]]
    # Rank metrics: money/percent keywords first, then by variance & completeness.
    def metric_rank(c):
        s = df[c]
        return (keyword_score(c, "money") * 2 + keyword_score(c, "percent"),
                s.notna().mean(), float(s.std() or 0) > 0)
    roles["metrics"] = sorted(numeric, key=metric_rank, reverse=True)
    roles["primary_metric"] = roles["metrics"][0] if roles["metrics"] else None
    used = {roles["department"], roles["status"], roles["entity"], roles["id"]}
    roles["categories"] = [c for c in cols if types[c] in ("categorical", "boolean") and c not in used]
    roles["filter_dimensions"] = [c for c in [roles["department"], roles["status"], *roles["categories"]]
                                  if c][:6]
    return roles


def metric_format(name: str, s: pd.Series) -> str:
    if keyword_score(name, "percent"):
        return "percent"
    if keyword_score(name, "money"):
        return "currency"
    if s.dropna().apply(lambda x: float(x).is_integer()).all():
        return "integer"
    return "decimal"


# ---------------------------------------------------------------------------
# Department & language intelligence
# ---------------------------------------------------------------------------
def classify_department(text: str) -> str | None:
    t = norm(text)
    tokens = set(re.split(r"[\s_\-/&,().]+", t))
    best, best_score = None, 0
    for key, kws in DEPARTMENT_LEXICON.items():
        score = 0
        for k in kws:
            if len(k) <= 3 and k.isascii():
                score += 2 if k in tokens else 0
            elif k in t:
                score += 3
        if score > best_score:
            best, best_score = key, score
    return best


def department_intelligence(df, roles, file_name, sheet_name) -> dict:
    col = roles["department"]
    result = {"column": col, "values": [], "mode": "none", "profile_key": "general"}
    if col:
        vc = df[col].value_counts(dropna=True)
        result["values"] = [{"name": str(k), "count": int(v),
                             "share": round(float(v) / max(1, vc.sum()), 4),
                             "profile_key": classify_department(str(k)) or "general"}
                            for k, v in vc.items()]
        if len(vc) == 1:
            result["mode"] = "single-department"
            result["profile_key"] = result["values"][0]["profile_key"]
        else:
            result["mode"] = "multi-department"
            # A context hint from file/sheet name wins (e.g. "HR_staff.xlsx"); else a dominant
            # department (>=50% of rows); else it is a cross-functional Operations view.
            hint = classify_department(f"{file_name} {sheet_name}")
            top = result["values"][0]
            if hint:
                result["profile_key"] = hint
            elif top["share"] >= 0.5:
                result["profile_key"] = top["profile_key"]
            else:
                result["mode"] = "multi-department (cross-functional)"
                result["profile_key"] = "operations"
            result["per_department_profiles"] = {
                v["name"]: DEPARTMENT_PROFILES[v["profile_key"]]["label_en"] for v in result["values"][:30]}
    else:
        hint = classify_department(f"{file_name} {sheet_name} {' '.join(df.columns)}")
        result["mode"] = "inferred-from-context" if hint else "none"
        result["profile_key"] = hint or "general"
    # Strong HR signal: employee-level data with salary/hire/gender columns.
    hr_signal = sum(any(k in norm(c) for k in ("salary", "hire", "joining", "gender", "nationality",
                                                "الراتب", "التعيين", "الجنس", "الجنسية"))
                    for c in df.columns)
    if result["profile_key"] == "general" and hr_signal >= 2:
        result["profile_key"] = "hr"
    result["profile"] = DEPARTMENT_PROFILES[result["profile_key"]]
    return result


def detect_language(df: pd.DataFrame) -> dict:
    sample = " ".join(map(str, df.columns)) + " " + " ".join(
        df[[c for c in df.columns if is_texty(df[c])]].head(200).astype(str).values.ravel().tolist())
    ar, lat = len(ARABIC_RE.findall(sample)), len(LATIN_RE.findall(sample))
    ratio = ar / max(1, ar + lat)
    lang = "ar" if ratio >= 0.35 else "en"
    return {"lang": lang, "dir": "rtl" if lang == "ar" else "ltr",
            "arabic_ratio": round(ratio, 3), "bilingual": 0.1 <= ratio <= 0.9}


# ---------------------------------------------------------------------------
# Profiling
# ---------------------------------------------------------------------------
def numeric_profile(df, metrics, roles) -> dict:
    out = {}
    for c in metrics:
        s = df[c].dropna().astype(float)
        if s.empty:
            continue
        q1, q3 = s.quantile(0.25), s.quantile(0.75)
        iqr = q3 - q1
        lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
        outlier_idx = s[(s < lo) | (s > hi)].index if iqr > 0 else []
        std = float(s.std(ddof=0)) if len(s) > 1 else 0.0
        out[c] = {
            "format": metric_format(c, s),
            "count": int(s.count()), "missing": int(df[c].isna().sum()),
            "sum": to_json_safe(s.sum()), "mean": to_json_safe(s.mean()),
            "median": to_json_safe(s.median()), "std": to_json_safe(std),
            "min": to_json_safe(s.min()), "max": to_json_safe(s.max()),
            "p25": to_json_safe(q1), "p75": to_json_safe(q3),
            "cv": to_json_safe(std / s.mean()) if s.mean() else None,
            "outliers": {
                "method": "IQR 1.5x", "count": int(len(outlier_idx)),
                "low_threshold": to_json_safe(lo), "high_threshold": to_json_safe(hi),
                "rows": [{"row": int(i), "value": to_json_safe(df.at[i, c]),
                          "label": to_json_safe(df.at[i, roles["entity"]]) if roles["entity"] else None}
                         for i in list(outlier_idx)[:10]],
            },
            "histogram": histogram(s),
        }
    return out


def histogram(s: pd.Series, bins: int = 10) -> list:
    if s.nunique() <= 1:
        return [{"from": to_json_safe(s.min()), "to": to_json_safe(s.max()), "count": int(len(s))}]
    counts, edges = np.histogram(s, bins=min(bins, s.nunique()))
    return [{"from": to_json_safe(edges[i]), "to": to_json_safe(edges[i + 1]), "count": int(counts[i])}
            for i in range(len(counts))]


def categorical_profile(df, cols, primary) -> dict:
    out = {}
    for c in cols:
        if not c:
            continue
        vc = df[c].astype(str).where(df[c].notna(), None).value_counts(dropna=True)
        entry = {"unique": int(vc.size), "missing": int(df[c].isna().sum()),
                 "top": [{"value": str(k), "count": int(v), "share": round(float(v) / max(1, vc.sum()), 4)}
                         for k, v in vc.head(15).items()]}
        if primary:
            g = df.groupby(df[c].astype(str), dropna=True)[primary].agg(["sum", "mean", "count"])
            g = g.sort_values("sum", ascending=False).head(15)
            entry["by_primary_metric"] = [{"value": str(k), "sum": to_json_safe(r["sum"]),
                                           "mean": to_json_safe(r["mean"]), "count": int(r["count"])}
                                          for k, r in g.iterrows()]
        out[c] = entry
    return out


def trend_profile(df, date_col, metrics) -> dict | None:
    if not date_col:
        return None
    d = df.dropna(subset=[date_col]).copy()
    if d.empty:
        return None
    span_days = (d[date_col].max() - d[date_col].min()).days
    freq = "D" if span_days <= 62 else ("W" if span_days <= 200 else ("M" if span_days <= 1100 else "Q"))
    period = d[date_col].dt.to_period(freq)
    agg = {"records": (date_col, "count")}
    for m in metrics[:4]:
        agg[m] = (m, "sum")
    g = d.groupby(period).agg(**agg)
    series = [{"period": str(p), **{k: to_json_safe(v) for k, v in row.items()}} for p, row in g.iterrows()]
    trend = {"date_column": date_col, "granularity": {"D": "day", "W": "week", "M": "month", "Q": "quarter"}[freq],
             "start": to_json_safe(d[date_col].min()), "end": to_json_safe(d[date_col].max()),
             "series": series}
    key = metrics[0] if metrics else "records"
    vals = [s[key] for s in series if s.get(key) is not None]
    if len(vals) >= 2:
        first, last = vals[0], vals[-1]
        trend["change_first_to_last_pct"] = to_json_safe((last - first) / first * 100) if first else None
        slope = np.polyfit(range(len(vals)), vals, 1)[0]
        trend["direction"] = "up" if slope > 0 else ("down" if slope < 0 else "flat")
        trend["peak_period"] = series[int(np.argmax(vals))]["period"]
        trend["low_period"] = series[int(np.argmin(vals))]["period"]
    return trend


def performers(df, entity, metric, n=5) -> dict | None:
    if not entity or not metric:
        return None
    g = df.groupby(df[entity].astype(str))[metric].sum(min_count=1).dropna().sort_values(ascending=False)
    if g.empty:
        return None
    fmt = lambda s: [{"name": k, "value": to_json_safe(v)} for k, v in s.items()]
    return {"entity": entity, "metric": metric, "top": fmt(g.head(n)), "bottom": fmt(g.tail(n)[::-1]),
            "concentration_top20_pct": to_json_safe(g.head(max(1, len(g) // 5)).sum() / g.sum() * 100)
            if g.sum() else None}


def data_quality(df, types) -> dict:
    return {
        "rows": int(len(df)), "columns": int(df.shape[1]),
        "duplicate_rows": int(df.duplicated().sum()),
        "completeness_pct": round(float(df.notna().mean().mean() * 100), 2),
        "columns_with_missing": {c: int(df[c].isna().sum()) for c in df.columns if df[c].isna().any()},
        "empty_columns": [c for c, t in types.items() if t == "empty"],
    }


def build_insights(dept, roles, num, cat, trend, perf, quality, lang) -> list[dict]:
    """Seed insights (EN + AR). The agent MUST rewrite/extend these in departmental language."""
    ins = []
    f2 = lambda v: f"{v:,.2f}".rstrip("0").rstrip(".") if isinstance(v, (int, float)) else str(v)
    p = roles["primary_metric"]
    if p and p in num:
        m = num[p]
        ins.append({"type": "kpi", "severity": "info",
                    "en": f"Total {p}: {f2(m['sum'])} across {f2(m['count'])} records (avg {f2(m['mean'])}).",
                    "ar": f"إجمالي {p}: {f2(m['sum'])} عبر {f2(m['count'])} سجل (المتوسط {f2(m['mean'])})."})
        if m["outliers"]["count"]:
            ins.append({"type": "anomaly", "severity": "warning",
                        "en": f"{m['outliers']['count']} outlier(s) detected in {p} (outside {f2(m['outliers']['low_threshold'])} – {f2(m['outliers']['high_threshold'])}).",
                        "ar": f"تم رصد {m['outliers']['count']} قيمة شاذة في {p} (خارج النطاق {f2(m['outliers']['low_threshold'])} – {f2(m['outliers']['high_threshold'])})."})
    if trend and trend.get("direction"):
        ch = trend.get("change_first_to_last_pct")
        ch_txt = f"{ch:+.1f}%" if ch is not None else "n/a"
        ins.append({"type": "trend", "severity": "positive" if trend["direction"] == "up" else "warning",
                    "en": f"Trend is {trend['direction']} per {trend['granularity']} ({ch_txt} first→last); peak in {trend.get('peak_period')}.",
                    "ar": f"الاتجاه {'تصاعدي' if trend['direction'] == 'up' else 'تنازلي' if trend['direction'] == 'down' else 'مستقر'} ({ch_txt} من أول فترة لآخر فترة)؛ الذروة في {trend.get('peak_period')}."})
    if perf:
        t, b = perf["top"][0], perf["bottom"][0]
        ins.append({"type": "performers", "severity": "info",
                    "en": f"Top {perf['entity']}: {t['name']} ({f2(t['value'])}); lowest: {b['name']} ({f2(b['value'])}).",
                    "ar": f"الأعلى أداءً ({perf['entity']}): {t['name']} ({f2(t['value'])})؛ الأدنى: {b['name']} ({f2(b['value'])})."})
        if perf.get("concentration_top20_pct") and perf["concentration_top20_pct"] > 60:
            ins.append({"type": "concentration", "severity": "warning",
                        "en": f"High concentration: top 20% of {perf['entity']} drive {perf['concentration_top20_pct']:.0f}% of {perf['metric']}.",
                        "ar": f"تركّز مرتفع: أعلى 20% من {perf['entity']} يمثلون {perf['concentration_top20_pct']:.0f}% من {perf['metric']}."})
    if dept["column"] and dept["values"]:
        d0 = dept["values"][0]
        ins.append({"type": "department", "severity": "info",
                    "en": f"{len(dept['values'])} department(s) in '{dept['column']}'; largest: {d0['name']} ({d0['share'] * 100:.0f}%).",
                    "ar": f"عدد الأقسام {len(dept['values'])} في عمود '{dept['column']}'؛ الأكبر: {d0['name']} ({d0['share'] * 100:.0f}%)."})
    st = roles["status"]
    if st and st in cat and cat[st]["top"]:
        s0 = cat[st]["top"][0]
        ins.append({"type": "status", "severity": "info",
                    "en": f"Most common {st}: '{s0['value']}' ({s0['share'] * 100:.0f}%).",
                    "ar": f"الحالة الأكثر شيوعاً في {st}: '{s0['value']}' ({s0['share'] * 100:.0f}%)."})
    if quality["completeness_pct"] < 95 or quality["duplicate_rows"]:
        ins.append({"type": "quality", "severity": "warning",
                    "en": f"Data quality: {quality['completeness_pct']}% complete, {quality['duplicate_rows']} duplicate row(s).",
                    "ar": f"جودة البيانات: الاكتمال {quality['completeness_pct']}%، وعدد الصفوف المكررة {quality['duplicate_rows']}."})
    return ins


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def profile_file(path: Path, sheet: str | None, max_rows: int) -> dict:
    raw, sheet_name, sheet_names = load_frame(path, sheet)
    df = clean_frame(raw)
    if df.empty:
        raise ValueError("No data rows found after cleaning.")
    types = {}
    for c in df.columns:
        t, converted = infer_type(c, df[c])
        types[c] = t
        df[c] = converted
    roles = assign_roles(df, types)
    dept = department_intelligence(df, roles, path.stem, sheet_name)
    lang = detect_language(df)
    num = numeric_profile(df, roles["metrics"], roles)
    cat = categorical_profile(df, roles["filter_dimensions"], roles["primary_metric"])
    trend = trend_profile(df, roles["date"], roles["metrics"])
    perf = performers(df, roles["entity"], roles["primary_metric"])
    quality = data_quality(df, types)
    insights = build_insights(dept, roles, num, cat, trend, perf, quality, lang)

    records = [{c: to_json_safe(v) for c, v in row.items()} for row in df.head(max_rows).to_dict("records")]
    return {
        "meta": {"source_file": path.name, "sheet": sheet_name, "all_sheets": sheet_names,
                 "generated_at": datetime.now().isoformat(timespec="seconds"),
                 "parser_version": SCRIPT_VERSION, "rows_total": int(len(df)),
                 "rows_embedded": len(records), "truncated": len(df) > max_rows},
        "language": lang,
        "department": dept,
        "columns": [{"name": c, "type": types[c], "non_null": int(df[c].notna().sum()),
                     "unique": int(df[c].nunique(dropna=True)),
                     "sample": [to_json_safe(v) for v in df[c].dropna().unique()[:5]]} for c in df.columns],
        "roles": roles,
        "suggested_kpis": dept["profile"]["kpis"],
        "profile": {"numeric": num, "categorical": cat, "trend": trend, "performers": perf,
                    "quality": quality},
        "insights_seed": insights,
        "data": records,
    }


def print_summary(p: dict) -> None:
    d, r, q = p["department"], p["roles"], p["profile"]["quality"]
    print("=" * 64)
    print(f"File: {p['meta']['source_file']}  | Sheet: {p['meta']['sheet']}  | Rows: {q['rows']}  Cols: {q['columns']}")
    print(f"Language: {p['language']['lang']} ({p['language']['dir']})  | Completeness: {q['completeness_pct']}%")
    print(f"Department column: {d['column']}  | Mode: {d['mode']}  | Profile: {d['profile']['label_en']} / {d['profile']['label_ar']}")
    print(f"Roles → date={r['date']} status={r['status']} entity={r['entity']} id={r['id']}")
    print(f"Primary metric: {r['primary_metric']}  | Metrics: {r['metrics'][:6]}")
    print(f"Filter dimensions: {r['filter_dimensions']}")
    print("Suggested KPIs: " + "; ".join(p["suggested_kpis"]))
    print("Seed insights:")
    for i in p["insights_seed"]:
        print(f"  [{i['severity']}] {i['en']}")
    print("=" * 64)


# ---------------------------------------------------------------------------
# Phase 3 — report builder (template + CSS live in ../references/*.md)
# ---------------------------------------------------------------------------
SKILL_DIR = Path(__file__).resolve().parent.parent
POS_STATUS = re.compile(r"(complete|done|closed|deliver|won|active|approv|on.?time|success|paid|resolved|pass|"
                        r"مكتمل|منجز|مغلق|نشط|معتمد|ناجح|مدفوع)", re.I)
NEG_STATUS = re.compile(r"(delay|overdue|late|lost|cancel|reject|fail|unpaid|متأخر|ملغ|مرفوض|فشل|غير مدفوع)", re.I)


def extract_block(md_path: Path, marker: str, lang: str) -> str:
    text = md_path.read_text(encoding="utf-8")
    m = re.search(rf"<!-- BEGIN:{marker} -->\s*```{lang}\n(.*?)\n```\s*<!-- END:{marker} -->", text, re.S)
    if not m:
        raise ValueError(f"Block '{marker}' not found in {md_path}")
    return m.group(1)


def safe_json(obj) -> str:
    """JSON that is safe inside <script>: '<' escaped so '</script>' / '<!--' can never break out."""
    return json.dumps(obj, ensure_ascii=False, default=str).replace("<", "\\u003c")


def default_config(p: dict) -> dict:
    dept, roles, numeric = p["department"], p["roles"], p["profile"]["numeric"]
    prof, key = dept["profile"], dept["profile_key"]
    pm = roles.get("primary_metric")
    kpis = []
    count_label = {"hr": ("Headcount", "عدد الموظفين"), "sales": ("Deals / Records", "الصفقات / السجلات"),
                   "logistics": ("Shipments / Orders", "الشحنات / الطلبات"),
                   "customer_service": ("Cases handled", "الحالات المعالجة"),
                   "it": ("Tickets", "التذاكر")}.get(key, ("Total Records", "إجمالي السجلات"))
    kpis.append({"id": "records", "label": {"en": count_label[0], "ar": count_label[1]}, "agg": "count", "format": "integer"})
    metrics = [m for m in roles.get("metrics", []) if m in numeric]
    for m in metrics[:3]:
        f = numeric[m]["format"]
        if f == "percent":
            kpis.append({"id": f"avg_{len(kpis)}", "label": {"en": f"Average {m}", "ar": f"متوسط {m}"},
                         "agg": "avg", "field": m, "format": "percent"})
        elif m == pm:
            kpis.append({"id": "primary_total", "label": {"en": f"Total {m}", "ar": f"إجمالي {m}"},
                         "agg": "sum", "field": m, "format": f})
            kpis.append({"id": "primary_avg", "label": {"en": f"Average {m}", "ar": f"متوسط {m}"},
                         "agg": "avg", "field": m, "format": f})
        else:
            kpis.append({"id": f"avg_{len(kpis)}", "label": {"en": f"Average {m}", "ar": f"متوسط {m}"},
                         "agg": "avg", "field": m, "format": f})
    st = roles.get("status")
    if st:
        vals = [v["value"] for v in p["profile"]["categorical"].get(st, {}).get("top", [])]
        pos = [v for v in vals if POS_STATUS.search(v) and not NEG_STATUS.search(v)]
        if pos:
            kpis.insert(1, {"id": "status_rate", "label": {"en": f"{pos[0]} rate", "ar": f"نسبة {pos[0]}"},
                            "agg": "share", "field": st, "match": "^(" + "|".join(re.escape(v) for v in pos) + ")$",
                            "format": "percent", "better": "higher"})
    if len(kpis) < 4 and dept.get("column"):
        kpis.append({"id": "departments", "label": {"en": "Departments", "ar": "عدد الأقسام"},
                     "agg": "distinct", "field": dept["column"], "format": "integer"})
    headers = " ".join(c["name"] for c in p["columns"])
    currency = next((c for c, pat in [("SAR", r"SAR|ر\.س|ريال"), ("AED", r"AED|درهم"), ("USD", r"USD|\$"),
                                      ("EUR", r"EUR|€"), ("GBP", r"GBP|£")] if re.search(pat, headers)), "")
    src = p["meta"]["source_file"]
    rid = re.sub(r"[^a-z0-9]+", "-", Path(src).stem.lower()).strip("-") or "report"
    rid = f"{rid}-{hashlib.md5((src + '|'.join(c['name'] for c in p['columns'])).encode()).hexdigest()[:6]}"
    n = p["meta"]["rows_total"]
    return {
        "reportId": rid,
        "title": {"en": f"{prof['label_en']} Executive Dashboard", "ar": f"لوحة {prof['label_ar']} التنفيذية"},
        "subtitle": {"en": f"{src} · {n:,} records · {dept['mode'].replace('-', ' ')}",
                     "ar": f"{src} · {n:,} سجل"},
        "departmentProfile": key,
        "currency": currency,
        "costLike": [m for m in metrics if keyword_score(m, "money") and re.search(
            r"cost|expense|spend|تكلفة|مصروف", m, re.I)],
        "kpis": kpis[:4],
        "narrative": {"en": [i["en"] for i in p["insights_seed"]], "ar": [i["ar"] for i in p["insights_seed"]]},
    }


def build_report(payload: dict, out: Path) -> Path:
    css = extract_block(SKILL_DIR / "references" / "design-system.md", "css-foundation", "css")
    html = extract_block(SKILL_DIR / "references" / "workflow-phases.md", "report-template", "html")
    cfg = default_config(payload)
    lang = payload["language"]["lang"]
    title = cfg["title"]["ar" if lang == "ar" else "en"]
    html = (html.replace("/*__CSS_FOUNDATION__*/", css)
                .replace("__LANG__", lang).replace("__DIR__", payload["language"]["dir"])
                .replace("__TITLE__", title.replace("&", "&amp;").replace("<", "&lt;"))
                .replace("__CONFIG_JSON__", safe_json(cfg))
                .replace("__PAYLOAD_JSON__", safe_json(payload)))
    out.write_text(html, encoding="utf-8")
    return out


# ---------------------------------------------------------------------------
# Phase 4 — automated verification (Playwright, headless Chromium)
# ---------------------------------------------------------------------------
LAYOUT_JS = r"""() => {
  const issues = [], vw = document.documentElement.clientWidth;
  if (document.documentElement.scrollWidth > vw + 1) issues.push('page horizontal overflow ' + document.documentElement.scrollWidth + '>' + vw);
  const cards = [...document.querySelectorAll('.view:not([hidden]) .card')].filter(c => !c.hidden && c.offsetParent !== null);
  for (const card of cards) {
    const cr = card.getBoundingClientRect();
    const els = [...card.querySelectorAll('*')].filter(e => !e.closest('.table-wrap') && !e.closest('.chart') &&
      e.children.length === 0 && e.textContent.trim() && e.offsetParent !== null);
    for (const e of els) {
      const r = e.getBoundingClientRect(); if (!r.width) continue;
      if (r.right > cr.right + 1 || r.left < cr.left - 1) { issues.push('text escapes card #' + (card.id || card.dataset.kpi || '?') + ': "' + e.textContent.trim().slice(0, 40) + '"'); break; }
      const cs = getComputedStyle(e);
      if (e.scrollWidth > e.clientWidth + 1 && cs.overflow !== 'visible' && !['INPUT','SELECT','TEXTAREA','OPTION'].includes(e.tagName)) { issues.push('clipped text: "' + e.textContent.trim().slice(0, 40) + '"'); break; }
    }
  }
  for (let i = 0; i < cards.length; i++) for (let j = i + 1; j < cards.length; j++) {
    const a = cards[i].getBoundingClientRect(), b = cards[j].getBoundingClientRect();
    const ox = Math.min(a.right, b.right) - Math.max(a.left, b.left), oy = Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top);
    if (ox > 4 && oy > 4) issues.push('overlapping cards: ' + (cards[i].id || cards[i].dataset.kpi || i) + ' & ' + (cards[j].id || cards[j].dataset.kpi || j));
  }
  return issues;
}"""


def _launch(pw):
    import shutil
    args = ["--enable-unsafe-swiftshader", "--use-angle=swiftshader", "--ignore-gpu-blocklist"]
    attempts = [dict(), dict(channel="chrome")]
    for exe in ("google-chrome", "chromium", "chromium-browser", "chrome"):
        if shutil.which(exe):
            attempts.append(dict(executable_path=shutil.which(exe)))
    last = None
    for kw in attempts:
        try:
            return pw.chromium.launch(headless=True, args=args, **kw)
        except Exception as e:  # noqa: BLE001
            last = e
    raise RuntimeError(f"Could not launch Chromium ({last}). Run: python -m playwright install chromium")


def _make_test_upload(report: Path, tmpdir: Path) -> tuple[Path, int]:
    """Build a test .xlsx from the report's own embedded data (first ~60 % of rows)."""
    html = report.read_text(encoding="utf-8")
    m = re.search(r'<script type="application/json" id="payload">(.*?)</script>', html, re.S)
    data = json.loads(m.group(1))["data"] if m else []
    rows = data[: max(5, int(len(data) * 0.6))]
    df = pd.DataFrame(rows)
    out = tmpdir / "qa_upload_test.xlsx"
    df.to_excel(out, index=False)
    return out, len(df)


def verify_report(report: Path, upload: Path | None, shots: Path | None, timeout: int = 45000) -> int:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.stderr.write("Playwright not installed. Run: pip install playwright && python -m playwright install chromium\n"
                         "Or verify manually with your agent's browser preview (see references/workflow-phases.md §4.2).\n")
        return 3
    import tempfile
    report = report.resolve()
    tmp = Path(tempfile.mkdtemp(prefix="opsreport_qa_"))
    if shots:
        shots.mkdir(parents=True, exist_ok=True)
    checks, errors, failed = [], [], []

    def check(name, ok, detail=""):
        checks.append({"check": name, "pass": bool(ok), "detail": detail})

    with sync_playwright() as pw:
        browser = _launch(pw)
        ctx = browser.new_context(viewport={"width": 1440, "height": 1000})
        page = ctx.new_page()
        page.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
        page.on("pageerror", lambda e: errors.append(f"pageerror: {e}"))
        page.on("requestfailed", lambda r: failed.append(r.url))

        def ready():
            page.wait_for_function("window.__REPORT_READY__ === true", timeout=timeout)
            page.wait_for_timeout(1800)

        page.goto(report.as_uri(), wait_until="load", timeout=timeout)
        ready()
        info = page.evaluate("""() => ({libs:{echarts:!!window.echarts, echartsGL:!!window['echarts-gl'], xlsx:!!window.XLSX},
          rows: __REPORT__.state.rows.length, kpis: document.querySelectorAll('.kpi').length, webgl: __REPORT__.state.webgl,
          charts: [...document.querySelectorAll('#view-dashboard .card:not([hidden]) .chart')].map(el => ({id: el.id, canvas: !!el.querySelector('canvas')}))})""")
        check("CDN libraries loaded (ECharts, ECharts-GL, SheetJS)", all(info["libs"].values()), json.dumps(info["libs"]))
        check("Embedded JSON parsed (rows > 0)", info["rows"] > 0, f"{info['rows']} rows")
        check("KPI cards rendered", info["kpis"] > 0, f"{info['kpis']} KPI cards")
        bad = [c["id"] for c in info["charts"] if not c["canvas"]]
        check("Every visible chart rendered a canvas", info["charts"] and not bad,
              f"{len(info['charts'])} charts; missing: {bad}; webgl={info['webgl']}")

        # Layout audit: both directions × desktop/mobile
        start_dir = page.evaluate("document.documentElement.dir")
        for pass_no in range(2):
            d = page.evaluate("document.documentElement.dir")
            for name, vp in (("desktop", {"width": 1440, "height": 1000}), ("mobile", {"width": 390, "height": 844})):
                page.set_viewport_size(vp)
                page.wait_for_timeout(900)
                issues = page.evaluate(LAYOUT_JS)
                check(f"Layout safe [{d.upper()} {name}] — no overflow/clipping/overlap", not issues, "; ".join(issues[:6]))
                if shots:
                    page.screenshot(path=str(shots / f"{d}-{name}.png"), full_page=True)
            if pass_no == 0:
                page.set_viewport_size({"width": 1440, "height": 1000})
                page.click("#langBtn")
                page.wait_for_timeout(3600)
                new_dir = page.evaluate("document.documentElement.dir")
                check("AR/EN toggle switches direction", new_dir != d and new_dir in ("rtl", "ltr"), f"{d} → {new_dir}")
        if page.evaluate("document.documentElement.dir") != start_dir:
            page.click("#langBtn")
            page.wait_for_timeout(1500)
        page.set_viewport_size({"width": 1440, "height": 1000})
        page.wait_for_timeout(600)

        # Cross-filtering via chip
        s0 = page.evaluate("__REPORT__.snapshot()")
        idx = page.evaluate("""() => { const chips = [...document.querySelectorAll('.chip[data-dim]')];
            const total = __REPORT__.state.rows.length;
            return chips.findIndex(c => { const n = +(c.querySelector('.badge')||{}).textContent?.replace(/[^0-9]/g,''); return n > 0 && n < total; }); }""")
        if idx is None or idx < 0:
            check("Cross-filter (chip) updates KPIs + charts + table", False, "no usable filter chip found")
        else:
            page.locator(".chip[data-dim]").nth(idx).click()
            page.wait_for_timeout(1200)
            s1 = page.evaluate("__REPORT__.snapshot()")
            unchanged = [k for k in s1["charts"] if s0["charts"].get(k) == s1["charts"][k]]
            check("Cross-filter (chip) updates KPIs + charts + table",
                  s1["kpis"] != s0["kpis"] and s1["table"] != s0["table"] and not unchanged,
                  f"filtered {s0['filtered']}→{s1['filtered']}; charts unchanged: {unchanged}")
            page.click("#resetBtn")
            page.wait_for_timeout(1000)
            s2 = page.evaluate("__REPORT__.snapshot()")
            check("Reset Filters restores original state", s2["kpis"] == s0["kpis"] and s2["table"] == s0["table"],
                  f"{s2['filtered']} rows after reset")
        # Cross-filtering via chart click (donut slice)
        if page.locator("#cardDonut:not([hidden]) #cDonut canvas").count():
            box = page.locator("#cDonut").bounding_box()
            import math as _m
            r = 0.69 * min(box["width"], box["height"]) / 2
            page.mouse.click(box["x"] + box["width"] / 2 + r * _m.sin(_m.radians(12)),
                             box["y"] + box["height"] * 0.45 - r * _m.cos(_m.radians(12)))
            page.wait_for_timeout(1000)
            nd = page.evaluate("Object.keys(__REPORT__.state.filters.dims).length")
            check("Chart click (donut slice) applies a cross-filter", nd > 0, f"{nd} active dimension(s)")
            page.click("#resetBtn")
            page.wait_for_timeout(800)

        # Refresh / upload
        if upload is None:
            upload, expected = _make_test_upload(report, tmp)
        else:
            expected = None
        page.click('.tab[data-tab="refresh"]')
        page.set_input_files("#fileInput", str(upload))
        try:
            page.wait_for_function("!!__REPORT__.state.source.uploadedAt", timeout=timeout)
            st = page.evaluate("({rows: __REPORT__.state.rows.length, status: document.getElementById('refreshStatus').textContent})")
            ok = st["rows"] > 0 and (expected is None or st["rows"] == expected)
            check("Refresh upload parses file & recalculates", ok, f"{st['rows']} rows (expected {expected or 'any'}) · {st['status']}")
        except Exception as e:  # noqa: BLE001
            check("Refresh upload parses file & recalculates", False, f"upload not processed: {e}")
        page.click('.tab[data-tab="dashboard"]')
        page.wait_for_timeout(1500)
        info2 = page.evaluate("""() => [...document.querySelectorAll('#view-dashboard .card:not([hidden]) .chart')].filter(el => !el.querySelector('canvas')).map(el => el.id)""")
        check("Charts re-rendered after upload", not info2, f"missing: {info2}")
        if shots:
            page.screenshot(path=str(shots / "after-upload.png"), full_page=True)

        # Memory persistence
        page.evaluate("""() => { const s = __REPORT__.state, m = s.roles.primary_metric; if (!m) return;
            const vals = s.rows.map(r => +r[m]).filter(v => !isNaN(v)).sort((a,b)=>a-b);
            s.memory.rules.push({id:'qa', label:'QA rule', field:m, agg:'row', op:'>', value: vals[Math.floor(vals.length/2)], severity:'warning', enabled:true});
            s.memory.prefs.pageSize = 10; __REPORT__.saveMemory(true); }""")
        page.reload(wait_until="load")
        ready()
        mem = page.evaluate("""() => ({rules: __REPORT__.state.memory.rules.length, alerts: !document.getElementById('alertsCard').hidden,
            flagged: document.querySelectorAll('tr.flag').length, rows: document.querySelectorAll('#tbody tr').length,
            hasMetric: !!__REPORT__.state.roles.primary_metric})""")
        if mem["hasMetric"]:
            check("Memory: rules & prefs persist after reload and auto-apply",
                  mem["rules"] >= 1 and mem["alerts"] and mem["flagged"] > 0 and mem["rows"] <= 10, json.dumps(mem))
        else:
            check("Memory: prefs persist after reload", mem["rows"] <= 10, json.dumps(mem))
        page.evaluate("localStorage.clear()")

        check("Zero console errors", not errors, " | ".join(errors[:5]))
        check("No failed network requests", not failed, " | ".join(failed[:5]))
        browser.close()

    passed = all(c["pass"] for c in checks)
    print(json.dumps({"report": str(report), "passed": passed, "checks": checks,
                      "screenshots": str(shots) if shots else None}, ensure_ascii=False, indent=2))
    return 0 if passed else 1


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="operations-html-report: profile Excel/CSV (Phase 1), build report.html (Phase 3), verify it (Phase 4).")
    ap.add_argument("input", nargs="?", help="Path to .xlsx / .xls / .xlsm / .csv")
    ap.add_argument("--sheet", help="Sheet name (default: the sheet with the most data)")
    ap.add_argument("-o", "--output", help="Write JSON payload to this path (default: stdout)")
    ap.add_argument("--max-rows", type=int, default=20000, help="Max data rows to embed (default 20000)")
    ap.add_argument("--summary", action="store_true", help="Print a human-readable summary")
    ap.add_argument("--build-report", metavar="HTML", help="Phase 3: assemble a single-file report.html from the template")
    ap.add_argument("--verify", metavar="HTML", help="Phase 4: run the headless audit on an existing report.html")
    ap.add_argument("--upload", metavar="FILE", help="With --verify: Excel/CSV to test the Refresh upload (default: auto-generated)")
    ap.add_argument("--shots", metavar="DIR", help="With --verify: directory for QA screenshots")
    args = ap.parse_args(argv)

    if args.verify:
        rp = Path(args.verify).expanduser()
        if not rp.exists():
            sys.stderr.write(f"ERROR: report not found: {rp}\n")
            return 1
        return verify_report(rp, Path(args.upload).expanduser() if args.upload else None,
                             Path(args.shots).expanduser() if args.shots else None)

    if not args.input:
        ap.error("input file is required (unless using --verify)")
    path = Path(args.input).expanduser()
    if not path.exists():
        sys.stderr.write(f"ERROR: file not found: {path}\n")
        return 1
    try:
        payload = profile_file(path, args.sheet, args.max_rows)
    except ImportError as e:
        sys.stderr.write(f"ERROR: missing dependency ({e}). Run: pip install pandas openpyxl\n")
        return 2
    except Exception as e:  # noqa: BLE001
        sys.stderr.write(f"ERROR: could not process file: {e}\n")
        return 1

    if args.summary:
        print_summary(payload)
    if args.output:
        Path(args.output).write_text(json.dumps(payload, ensure_ascii=False, default=str), encoding="utf-8")
        print(f"OK → {args.output} ({payload['meta']['rows_embedded']} rows embedded)")
    if args.build_report:
        out = build_report(payload, Path(args.build_report).expanduser())
        print(f"OK → {out} (report scaffold built; now customize REPORT_CONFIG per Phase 3)")
    if not args.output and not args.build_report and not args.summary:
        print(json.dumps(payload, ensure_ascii=False, default=str, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
