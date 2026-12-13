"""Core analysis engine for Universal Excel Automation."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

def detect_column_types(df):
    types = {}
    n = len(df)
    for col in df.columns:
        ser = df[col]

        # Native dtypes are authoritative (ints must never be parsed as epoch dates)
        if pd.api.types.is_datetime64_any_dtype(ser):
            types[col] = "date"
            continue
        if pd.api.types.is_numeric_dtype(ser) and not pd.api.types.is_bool_dtype(ser):
            types[col] = "numeric"
            continue

        # Numeric detection
        num = pd.to_numeric(ser, errors='coerce')
        num_ratio = num.notna().sum() / max(1,n)

        # Date detection
        dt = pd.to_datetime(ser, errors='coerce', format='mixed')
        dt_ratio = dt.notna().sum() / max(1,n)

        # Possible ID detection
        unique_ratio = ser.nunique(dropna=True) / max(1,n)

        if dt_ratio >= 0.6:
            types[col] = "date"
        elif num_ratio >= 0.6:
            types[col] = "numeric"
        elif unique_ratio > 0.85 and n > 20:
            types[col] = "id"
        else:
            types[col] = "categorical"
    return types

def clean_df(df):
    for c in df.select_dtypes(include=["object", "string"]).columns:
        df[c] = df[c].astype(str).str.strip().replace({"nan": None, "None": None})
    return df

def numeric_summary(df, numeric_cols):
    out=[]
    for c in numeric_cols:
        ser = pd.to_numeric(df[c], errors='coerce')
        out.append({
            "Column":c,
            "Count":int(ser.count()),
            "Missing":int(ser.isna().sum()),
            "Sum":float(ser.sum(skipna=True)),
            "Mean":float(ser.mean(skipna=True)) if ser.count()>0 else None,
            "Median":float(ser.median(skipna=True)) if ser.count()>0 else None,
            "Std":float(ser.std(skipna=True)) if ser.count()>1 else None,
            "Min":float(ser.min(skipna=True)) if ser.count()>0 else None,
            "Max":float(ser.max(skipna=True)) if ser.count()>0 else None
        })
    return pd.DataFrame(out)

def categorical_summary(df, cat_cols):
    result={}
    for c in cat_cols:
        vc=df[c].fillna("Missing").astype(str).value_counts().head(10)
        result[c]=vc.reset_index().set_axis(["Value", "Count"], axis=1)
    return result

def date_summary(df, date_cols, numeric_cols):
    """Monthly summaries per date column (sum of numeric columns, else row counts)."""
    frames = {}
    for d in date_cols:
        dt = pd.to_datetime(df[d], errors="coerce", format="mixed")
        if dt.isna().all():
            continue
        month = dt.dt.to_period("M").astype(str).rename("YearMonth")
        if numeric_cols:
            nums = df[numeric_cols].apply(pd.to_numeric, errors="coerce")
            monthly = nums.groupby(month).sum().reset_index()
        else:
            monthly = df.groupby(month).size().reset_index(name="Rows")
        frames[d] = monthly
    return frames


def find_outliers(df,numeric_cols):
    out={}
    for c in numeric_cols:
        ser=pd.to_numeric(df[c],errors="coerce").dropna()
        if ser.empty: continue
        q1,q3=ser.quantile(0.25),ser.quantile(0.75)
        iqr=q3-q1
        lower,upper=q1-1.5*iqr,q3+1.5*iqr
        outs=ser[(ser<lower)|(ser>upper)]
        out[c]={"count":outs.count(),"examples":outs.head(5).tolist()}
    return out

def candidate_ids(df):
    out=[]
    n=len(df)
    for c in df.columns:
        unique=df[c].nunique(dropna=True)/max(1,n)
        non_null=df[c].notna().sum()
        if unique>0.85 and non_null>max(10,n*0.5):
            out.append(c)
    return out

def generate_report(input_path, output_path):
    """Analyse the first sheet of ``input_path`` and write a multi-sheet report."""
    df=pd.read_excel(input_path, sheet_name=0)
    df_clean=df.copy()

    df_clean=clean_df(df_clean)
    types=detect_column_types(df_clean)

    numeric_cols=[c for c,t in types.items() if t=="numeric"]
    cat_cols=[c for c,t in types.items() if t=="categorical"]
    date_cols=[c for c,t in types.items() if t=="date"]
    id_cols=list(dict.fromkeys([c for c,t in types.items() if t=="id"] + candidate_ids(df_clean)))

    num_sum=numeric_summary(df_clean,numeric_cols) if numeric_cols else pd.DataFrame()
    cat_sum=categorical_summary(df_clean,cat_cols)
    date_sum=date_summary(df_clean,date_cols,numeric_cols)
    outliers=find_outliers(df_clean,numeric_cols)

    missing=df_clean.isna().sum().reset_index().set_axis(["Column", "MissingCount"], axis=1)

    with pd.ExcelWriter(output_path,engine="openpyxl") as writer:
        df.to_excel(writer,sheet_name="RawData",index=False)
        num_sum.to_excel(writer,sheet_name="NumericSummary",index=False)
        missing.to_excel(writer,sheet_name="MissingValues",index=False)

        for c,table in cat_sum.items():
            sheet=c[:28]+"_Top"
            table.to_excel(writer,sheet_name=sheet,index=False)

        for c,table in date_sum.items():
            sheet=c[:28]+"_Monthly"
            table.to_excel(writer,sheet_name=sheet,index=False)

        pd.DataFrame([{"Column":k,"Outliers":v["count"],"Examples":str(v["examples"])} for k,v in outliers.items()]).to_excel(writer,sheet_name="Outliers",index=False)
        pd.DataFrame({"CandidateID":id_cols}).to_excel(writer,sheet_name="ID_Candidates",index=False)

    return Path(output_path)
