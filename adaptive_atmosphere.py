"""Dataset-aware ambient accents that never override the selected workspace theme."""
import re
import streamlit as st

_SECTORS = {
    "Healthcare": ["patient", "diagnos", "clinical", "hospital", "medical", "health", "doctor", "nurse", "admission", "discharge", "mortality", "treatment", "pharma", "drug", "vital", "blood"],
    "Education": ["student", "school", "university", "college", "course", "grade", "gpa", "exam", "attendance", "teacher", "faculty", "class", "enrol", "semester", "learning"],
    "Finance & Banking": ["revenue", "profit", "loss", "balance", "account", "transaction", "bank", "loan", "credit", "debit", "interest", "invoice", "payment", "cash", "stock", "portfolio", "expense", "budget", "financial"],
    "Manufacturing & Industry": ["factory", "plant", "machine", "production", "manufactur", "defect", "downtime", "shift", "assembly", "quality", "yield", "equipment"],
    "Retail & E-commerce": ["product", "sku", "order", "cart", "customer", "sales", "quantity", "discount", "category", "inventory", "store", "shipment", "return", "basket"],
    "Agriculture": ["crop", "farm", "soil", "harvest", "irrigation", "rainfall", "fertilizer", "livestock", "yield", "seed", "field", "agri"],
    "Transport & Logistics": ["route", "delivery", "shipment", "vehicle", "fleet", "distance", "transit", "logistic", "freight", "warehouse", "driver", "fuel", "tracking"],
    "Media & Entertainment": ["song", "music", "artist", "album", "track", "stream", "listener", "playlist", "video", "movie", "film", "genre", "view", "subscriber", "engagement"],
    "Human Resources": ["employee", "staff", "salary", "payroll", "recruit", "candidate", "attrition", "tenure", "department", "performance", "workforce", "hiring"],
    "Energy & Environment": ["energy", "power", "electricity", "solar", "wind", "emission", "carbon", "climate", "temperature", "waste", "water", "renewable", "pollution"],
    "Real Estate & Property": ["property", "real estate", "listing", "rent", "tenant", "mortgage", "bedroom", "square feet", "valuation", "building"],
}

def detect_sector(df):
    headers = " ".join(str(c).lower().replace("_", " ") for c in df.columns)
    samples = []
    for col in df.select_dtypes(include=["object", "category"]).columns[:8]:
        samples.extend(df[col].dropna().astype(str).head(30).tolist())
    sample = " ".join(samples).lower()
    scores = {}
    for sector, terms in _SECTORS.items():
        scores[sector] = sum(3 if re.search(re.escape(term), headers) else 1 if re.search(re.escape(term), sample) else 0 for term in terms)
    ranked = sorted(scores.items(), key=lambda item: item[1], reverse=True)
    best, score = ranked[0]
    second = ranked[1][1]
    if score < 3:
        return "General / Unclassified"
    if second >= 3 and score - second <= 1:
        return "Mixed-sector dataset"
    return best

def apply_adaptive_atmosphere(df, theme="Futuristic Dark"):
    """Identify the dataset sector without changing theme-owned surfaces or text colours."""
    sector = detect_sector(df)
    st.caption(f"✦ Dataset context · {sector} · {theme} visual identity active")
    return sector
