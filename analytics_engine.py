import re
import numpy as np
import pandas as pd

METRIC_TERMS = {
    "revenue": ["revenue", "sales", "turnover", "gmv", "amount"],
    "profit": ["profit", "gross profit", "net profit", "margin"],
    "cost": ["cost", "expense", "spend", "expenditure"],
    "quantity": ["quantity", "qty", "units", "volume"],
    "orders": ["order", "orders", "transactions", "invoice"],
    "customers": ["customer", "customers", "client", "clients"],
}

def _date_columns(df):
    out=[]
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            out.append(c); continue
        if any(k in str(c).lower() for k in ["date","time","month","year"]):
            p=pd.to_datetime(df[c],errors="coerce")
            if p.notna().mean() >= .6: out.append(c)
    return out

def _numeric_columns(df):
    return [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and df[c].nunique(dropna=True)>1]

def detect_kpis(df, numeric):
    found=[]
    for kind, terms in METRIC_TERMS.items():
        matches=[c for c in numeric if any(t in str(c).lower() for t in terms)]
        for c in matches[:2]:
            s=pd.to_numeric(df[c],errors="coerce").dropna()
            if len(s):
                found.append({"type":kind,"field":c,"total":float(s.sum()),"average":float(s.mean()),"median":float(s.median()),"min":float(s.min()),"max":float(s.max())})
    if not found and numeric:
        c=numeric[0]; s=pd.to_numeric(df[c],errors="coerce").dropna()
        found.append({"type":"measure","field":c,"total":float(s.sum()),"average":float(s.mean()),"median":float(s.median()),"min":float(s.min()),"max":float(s.max())})
    return found

def detect_anomalies(df, numeric):
    results=[]
    for c in numeric:
        s=pd.to_numeric(df[c],errors="coerce")
        clean=s.dropna()
        if len(clean)<8: continue
        q1,q3=clean.quantile([.25,.75]); iqr=q3-q1
        if iqr<=0: continue
        mask=(s < q1-1.5*iqr) | (s > q3+1.5*iqr)
        idx=list(df.index[mask.fillna(False)][:8])
        count=int(mask.sum())
        if count:
            results.append({"field":c,"count":count,"share":count/len(df),"lower":float(q1-1.5*iqr),"upper":float(q3+1.5*iqr),"sample_rows":[str(x) for x in idx]})
    results.sort(key=lambda x:x["share"],reverse=True)
    return results[:8]

def build_forecast(df, date_col, metric, periods=3):
    """Simple transparent linear-trend forecast with chronological holdout comparison to a naive baseline."""
    if date_col == metric:
        return {"available":False,"reason":"Choose a date field and a different numeric measure for forecasting."}
    if date_col not in df.columns or metric not in df.columns:
        return {"available":False,"reason":"The selected date or measure field is not present in the dataset."}
    # Use fresh internal labels so duplicate source headers cannot confuse pandas.
    temp=pd.DataFrame({"_forecast_date":df[date_col].copy(),"_forecast_value":df[metric].copy()})
    temp["_forecast_date"]=pd.to_datetime(temp["_forecast_date"],errors="coerce")
    temp["_forecast_value"]=pd.to_numeric(temp["_forecast_value"],errors="coerce")
    temp=temp.dropna().sort_values("_forecast_date")
    if len(temp)<12: return {"available":False,"reason":"At least 12 dated observations are needed for a basic holdout-tested forecast."}
    freq="MS" if temp["_forecast_date"].dt.day.nunique()==1 else "D"
    series=temp.set_index("_forecast_date")["_forecast_value"].resample(freq).sum().dropna()
    if len(series)<12: return {"available":False,"reason":"At least 12 non-empty time periods are needed after aggregation."}
    values=series.astype(float).values
    split=max(8,int(len(values)*.8))
    train,test=values[:split],values[split:]
    if len(test)<2: return {"available":False,"reason":"Not enough holdout periods to evaluate forecast error."}
    x=np.arange(len(train))
    slope,intercept=np.polyfit(x,train,1)
    pred=intercept+slope*np.arange(len(train),len(train)+len(test))
    naive=np.repeat(train[-1],len(test))
    mae=float(np.mean(np.abs(test-pred)))
    naive_mae=float(np.mean(np.abs(test-naive)))
    full_x=np.arange(len(values))
    fslope,fintercept=np.polyfit(full_x,values,1)
    future_x=np.arange(len(values),len(values)+periods)
    forecast=(fintercept+fslope*future_x).tolist()
    last=series.index[-1]
    future_dates=pd.date_range(last,periods=periods+1,freq=freq)[1:]
    return {"available":True,"metric":metric,"date":date_col,"frequency":freq,"history_periods":len(values),
            "holdout_periods":len(test),"mae":mae,"naive_mae":naive_mae,
            "beats_naive":mae<naive_mae,"future":[{"period":d.strftime("%Y-%m-%d"),"forecast":float(v)} for d,v in zip(future_dates,forecast)],
            "warning":"Exploratory linear trend only. It does not model seasonality, causal drivers or external events."}

def answer_data_question(df, question, numeric, categories, dates):
    q=question.lower()
    metric=next((c for c in numeric if str(c).lower() in q),None)
    if metric is None:
        metric=next((c for c in numeric if any(t in q for t in str(c).lower().replace("_"," ").split())),None)
    if metric is None and numeric:
        metric=next((c for c in numeric if any(t in q for t in ["revenue","sales","profit","cost","quantity","amount"])),numeric[0])
    cat=next((c for c in categories if str(c).lower() in q),None)
    if metric is None: return "I couldn't identify a numeric measure. Try asking about a field shown in the dataset."
    s=pd.to_numeric(df[metric],errors="coerce").dropna()
    if not len(s): return f"There are no usable numeric values in {metric}."
    if any(w in q for w in ["average","mean"]): return f"The average {metric} is {s.mean():,.2f}, based on {len(s):,} non-missing records."
    if any(w in q for w in ["median"]): return f"The median {metric} is {s.median():,.2f}."
    if cat and any(w in q for w in ["highest","maximum","max","top","lowest","minimum","min"]):
        grouped=df.groupby(cat,dropna=False)[metric].sum().sort_values(ascending=False)
        if any(w in q for w in ["lowest","minimum","min"]):
            key,value=grouped.index[-1],grouped.iloc[-1]
            return f"The lowest total {metric} is for {key}: {value:,.2f} (grouped by {cat})."
        key,value=grouped.index[0],grouped.iloc[0]
        return f"The highest total {metric} is for {key}: {value:,.2f} (grouped by {cat}). This is a descriptive result, not an explanation of why it occurred."
    if any(w in q for w in ["highest","maximum","max","top"]):
        idx=pd.to_numeric(df[metric],errors="coerce").idxmax()
        return f"The highest {metric} is {s.max():,.2f} at row index {idx}. This is a descriptive result, not an explanation of why it occurred."
    if any(w in q for w in ["lowest","minimum","min"]): return f"The lowest {metric} is {s.min():,.2f}."
    if cat:
        g=df.groupby(cat,dropna=False)[metric].sum().sort_values(ascending=False)
        if len(g):
            return f"By {cat}, the largest total {metric} is {g.index[0]} ({g.iloc[0]:,.2f}); the smallest is {g.index[-1]} ({g.iloc[-1]:,.2f}). These are totals, not per-customer or per-unit rates."
    return f"For {metric}: total {s.sum():,.2f}; average {s.mean():,.2f}; median {s.median():,.2f}; minimum {s.min():,.2f}; maximum {s.max():,.2f}. These figures are calculated directly from the uploaded data."

def analyse_dataset(df, source="uploaded file"):
    numeric=_numeric_columns(df); dates=_date_columns(df)
    categories=[c for c in df.columns if c not in numeric and c not in dates and df[c].nunique(dropna=True)<=max(30,int(len(df)*.25))]
    total=int(df.shape[0]*df.shape[1]); missing=int(df.isna().sum().sum()); duplicates=int(df.duplicated().sum())
    stats={}
    for c in numeric:
        s=pd.to_numeric(df[c],errors="coerce").dropna()
        if len(s): stats[c]={"sum":float(s.sum()),"mean":float(s.mean()),"median":float(s.median()),"min":float(s.min()),"max":float(s.max())}
    kpis=detect_kpis(df,numeric); anomalies=detect_anomalies(df,numeric)
    facts=[f"Dataset contains {len(df):,} records and {len(df.columns):,} fields.",
           f"{missing:,} of {total:,} cells are missing ({missing/total*100 if total else 0:.1f}%).",
           f"{duplicates:,} fully duplicated rows were found."]
    for k in kpis[:4]: facts.append(f"Detected {k['type']} measure '{k['field']}': total {k['total']:,.2f}; average {k['average']:,.2f}.")
    corr=None
    if len(numeric)>1:
        cm=df[numeric].corr(numeric_only=True); pairs=[]
        for i,a in enumerate(numeric):
            for b in numeric[i+1:]:
                v=cm.loc[a,b]
                if pd.notna(v): pairs.append((abs(float(v)),a,b,float(v)))
        if pairs:
            _,a,b,r=max(pairs); corr={"a":a,"b":b,"r":r}
    suggestions=[]
    if missing:
        top=df.isna().sum().sort_values(ascending=False); top=top[top>0].head(3)
        suggestions.append({"title":"Review missing values","detail":"Check whether blanks mean unknown, not applicable or a capture failure before imputing or excluding them.","evidence":", ".join(f"{c}: {v}" for c,v in top.items())})
    if duplicates: suggestions.append({"title":"Validate duplicate records","detail":"Confirm whether repeated rows are duplicate imports or legitimate repeated events before removing them.","evidence":f"{duplicates} duplicated rows"})
    if anomalies:
        a=anomalies[0]; suggestions.append({"title":"Investigate unusual values","detail":"Check source records and business context before treating statistical outliers as errors or exceptional performance.","evidence":f"{a['field']}: {a['count']} values outside the 1.5×IQR fence"})
    if dates and numeric: suggestions.append({"title":"Evaluate performance over time","detail":"Compare consistent periods and annotate promotions, price changes, outages and other known events.","evidence":f"Date fields: {', '.join(map(str,dates))}; measures: {', '.join(map(str,numeric[:4]))}"})
    if categories and numeric: suggestions.append({"title":"Compare business segments","detail":"Compare totals and rates across product, region or customer groups; check group sizes before prioritising action.","evidence":f"Candidate dimensions: {', '.join(map(str,categories[:4]))}"})
    if not suggestions: suggestions.append({"title":"Confirm field definitions","detail":"Document each field's meaning, unit, time coverage and source before interpreting performance.","evidence":"No obvious quality issue detected."})
    likely=kpis[0]["field"] if kpis else (numeric[0] if numeric else None)
    return {"source":source,"rows":len(df),"cols":len(df.columns),"total_cells":total,"missing":missing,"duplicates":duplicates,
            "numeric":numeric,"dates":dates,"categories":categories,"stats":stats,"likely":likely,"kpis":kpis,
            "anomalies":anomalies,"facts":facts,"suggestions":suggestions,"correlation":corr}

def make_summary(r):
    text=f"The dataset contains {r['rows']:,} records across {r['cols']:,} fields. The quality scan found {r['missing']:,} missing cells and {r['duplicates']:,} duplicate rows. "
    if r.get("kpis"):
        k=r["kpis"][0]; text+=f"The leading detected measure is {k['field']} ({k['type']}), with a total of {k['total']:,.2f} and an average of {k['average']:,.2f}. "
    if r.get("anomalies"):
        a=r["anomalies"][0]; text+=f"A statistical outlier scan flagged {a['count']} unusual values in {a['field']}. "
    return text+"Treat statistical signals as prompts for validation; they do not establish causes or business impact."