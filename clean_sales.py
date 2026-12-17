#!/usr/bin/env python3
"""Clean a sales Excel/CSV for a dashboard: dedupe Order ID, trim text,
normalise dates to YYYY-MM-DD, fix numeric types, flag outliers (never
delete them silently), add Total Revenue when qty & price columns exist.
Writes <name>_clean.xlsx, <name>_clean.csv and a short Arabic report.
Usage: clean_sales.py INPUT [OUTPUT_DIR]
"""
import re, sys
from pathlib import Path
import pandas as pd

ALIASES = {
    "order_id": ["order id", "order_id", "orderid", "رقم الطلب", "كود الطلب"],
    "date": ["date", "order date", "التاريخ", "تاريخ الطلب"],
    "qty": ["qty", "quantity", "units", "الكمية", "عدد"],
    "price": ["price", "unit price", "السعر", "سعر الوحدة"],
    "revenue": ["total revenue", "revenue", "total", "الإيراد", "الإجمالي"],
}

def find_col(df, key):
    norm = {re.sub(r"\s+", " ", str(c).strip().lower()): c for c in df.columns}
    for a in ALIASES[key]:
        if a in norm:
            return norm[a]
    return None

def clean(path, outdir):
    path, outdir = Path(path), Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    df = pd.read_excel(path) if path.suffix.lower() in (".xlsx", ".xls") else pd.read_csv(path)
    rows_in = len(df)
    df.columns = [re.sub(r"\s+", " ", str(c).strip()) for c in df.columns]
    for c in df.select_dtypes(include="object"):
        df[c] = df[c].apply(lambda v: v.strip() if isinstance(v, str) else v)
        df[c] = df[c].replace({"": None, "null": None, "NULL": None, "nan": None, "-": None})
    notes = []
    oid = find_col(df, "order_id")
    if oid:
        before = len(df)
        df = df.drop_duplicates(subset=[oid], keep="first")
        notes.append(f"مكررات Order ID المحذوفة: {before - len(df)}")
    dcol = find_col(df, "date")
    if dcol:
        parsed = pd.to_datetime(df[dcol], errors="coerce", format="mixed", dayfirst=True)
        bad = int(parsed.isna().sum() - df[dcol].isna().sum())
        df[dcol] = parsed.dt.strftime("%Y-%m-%d")
        notes.append(f"تواريخ اتوحّدت لـ YYYY-MM-DD، وغير القابلة للقراءة: {max(bad,0)}")
    qty, price, rev = find_col(df, "qty"), find_col(df, "price"), find_col(df, "revenue")
    for c in [qty, price, rev]:
        if c:
            df[c] = pd.to_numeric(df[c].astype(str).str.replace(",", "", regex=False), errors="coerce")
    if qty and price and not rev:
        df["Total Revenue"] = (df[qty] * df[price]).round(2)
        notes.append("اتضاف عمود Total Revenue = الكمية × السعر")
    target = rev or ("Total Revenue" if qty and price else None)
    if target:
        s = df[target].dropna()
        if len(s) > 4:
            q1, q3 = s.quantile(0.25), s.quantile(0.75)
            iqr = q3 - q1
            flag = (df[target] < q1 - 1.5 * iqr) | (df[target] > q3 + 1.5 * iqr)
            df["Outlier_Flag"] = flag.fillna(False)
            notes.append(f"قيم شاذة اتعلّمت في Outlier_Flag (ما اتحذفت): {int(flag.sum())}")
    nulls = df.isna().sum()
    notes.append("فراغات متبقية: " + (", ".join(f"{c}={int(n)}" for c, n in nulls.items() if n) or "لا شيء"))
    stem = path.stem + "_clean"
    df.to_excel(outdir / f"{stem}.xlsx", index=False)
    df.to_csv(outdir / f"{stem}.csv", index=False, encoding="utf-8-sig")
    report = "\n".join([f"الصفوف قبل: {rows_in}", f"الصفوف بعد: {len(df)}"] + notes)
    (outdir / f"{stem}_report.txt").write_text(report, encoding="utf-8")
    print(report)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("usage: clean_sales.py INPUT [OUTPUT_DIR]")
    clean(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else ".")
