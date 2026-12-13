"""Adaptive visual atmosphere for datasets from any sector."""
import re
import streamlit as st

_SECTORS = {
    "Healthcare": {
        "terms": ["patient", "diagnos", "clinical", "hospital", "medical", "health", "doctor", "nurse", "admission", "discharge", "mortality", "treatment", "pharma", "drug", "vital", "blood"],
        "colors": ("#071C25", "#23C9B7", "#7CE7D6"),
        "glow": "radial-gradient(ellipse at 12% 18%, #23C9B744, transparent 38%), radial-gradient(ellipse at 88% 82%, #7CE7D622, transparent 34%)",
    },
    "Education": {
        "terms": ["student", "school", "university", "college", "course", "grade", "gpa", "exam", "attendance", "teacher", "faculty", "class", "enrol", "semester", "learning"],
        "colors": ("#17132B", "#A78BFA", "#F0ABFC"),
        "glow": "radial-gradient(ellipse at 15% 12%, #A78BFA44, transparent 38%), radial-gradient(ellipse at 86% 78%, #F0ABFC22, transparent 34%)",
    },
    "Finance & Banking": {
        "terms": ["revenue", "profit", "loss", "balance", "account", "transaction", "bank", "loan", "credit", "debit", "interest", "invoice", "payment", "cash", "stock", "portfolio", "expense", "budget", "financial"],
        "colors": ("#171A22", "#D7B66D", "#8AB4D8"),
        "glow": "radial-gradient(ellipse at 14% 16%, #D7B66D40, transparent 38%), radial-gradient(ellipse at 88% 80%, #8AB4D822, transparent 34%)",
    },
    "Manufacturing & Industry": {
        "terms": ["factory", "plant", "machine", "production", "manufactur", "defect", "downtime", "shift", "assembly", "quality", "yield", "equipment", "工場"],
        "colors": ("#171B24", "#F59E0B", "#60A5FA"),
        "glow": "radial-gradient(ellipse at 12% 18%, #F59E0B40, transparent 38%), radial-gradient(ellipse at 88% 80%, #60A5FA22, transparent 34%)",
    },
    "Retail & E-commerce": {
        "terms": ["product", "sku", "order", "cart", "customer", "sales", "quantity", "discount", "category", "inventory", "store", "shipment", "return", "basket"],
        "colors": ("#191326", "#F472B6", "#8B9CFF"),
        "glow": "radial-gradient(ellipse at 12% 18%, #F472B640, transparent 38%), radial-gradient(ellipse at 88% 80%, #8B9CFF22, transparent 34%)",
    },
    "Agriculture": {
        "terms": ["crop", "farm", "soil", "harvest", "irrigation", "rainfall", "fertilizer", "livestock", "yield", "seed", "field", "agri"],
        "colors": ("#10231C", "#79C66B", "#D6C77A"),
        "glow": "radial-gradient(ellipse at 12% 18%, #79C66B40, transparent 38%), radial-gradient(ellipse at 88% 80%, #D6C77A22, transparent 34%)",
    },
    "Transport & Logistics": {
        "terms": ["route", "delivery", "shipment", "vehicle", "fleet", "distance", "transit", "logistic", "freight", "warehouse", "driver", "fuel", "tracking"],
        "colors": ("#101D2B", "#38BDF8", "#A3E635"),
        "glow": "radial-gradient(ellipse at 12% 18%, #38BDF840, transparent 38%), radial-gradient(ellipse at 88% 80%, #A3E63522, transparent 34%)",
    },
    "Media & Entertainment": {
        "terms": ["song", "music", "artist", "album", "track", "stream", "listener", "playlist", "video", "movie", "film", "genre", "view", "subscriber", "engagement"],
        "colors": ("#21132A", "#D946EF", "#38BDF8"),
        "glow": "radial-gradient(ellipse at 12% 18%, #D946EF44, transparent 38%), radial-gradient(ellipse at 88% 80%, #38BDF822, transparent 34%)",
    },
    "Human Resources": {
        "terms": ["employee", "staff", "salary", "payroll", "recruit", "candidate", "attrition", "tenure", "department", "performance", "workforce", "hiring"],
        "colors": ("#17202C", "#60A5FA", "#C4B5FD"),
        "glow": "radial-gradient(ellipse at 12% 18%, #60A5FA40, transparent 38%), radial-gradient(ellipse at 88% 80%, #C4B5FD22, transparent 34%)",
    },
    "Energy & Environment": {
        "terms": ["energy", "power", "electricity", "solar", "wind", "emission", "carbon", "climate", "temperature", "waste", "water", "renewable", "pollution"],
        "colors": ("#10221F", "#34D399", "#67E8F9"),
        "glow": "radial-gradient(ellipse at 12% 18%, #34D39940, transparent 38%), radial-gradient(ellipse at 88% 80%, #67E8F922, transparent 34%)",
    },
    "Real Estate & Property": {
        "terms": ["property", "real estate", "listing", "rent", "tenant", "mortgage", "房", "bedroom", "square feet", "valuation", "building"],
        "colors": ("#211B18", "#D6A77A", "#A5B4FC"),
        "glow": "radial-gradient(ellipse at 12% 18%, #D6A77A40, transparent 38%), radial-gradient(ellipse at 88% 80%, #A5B4FC22, transparent 34%)",
    },
}

def detect_sector(df):
    """Infer a likely sector from headers and a small sample of text values."""
    headers = " ".join(str(c).lower().replace("_", " ") for c in df.columns)
    sample_parts = []
    for col in df.select_dtypes(include=["object", "category"]).columns[:8]:
        vals = df[col].dropna().astype(str).head(30).tolist()
        sample_parts.extend(vals)
    sample = " ".join(sample_parts).lower()
    scores = {}
    for sector, config in _SECTORS.items():
        score = 0
        for term in config["terms"]:
            pattern = re.escape(term)
            if re.search(pattern, headers):
                score += 3
            elif re.search(pattern, sample):
                score += 1
        scores[sector] = score
    ranked = sorted(scores.items(), key=lambda item: item[1], reverse=True)
    best, score = ranked[0]
    second_score = ranked[1][1]
    if score < 3:
        return "General / Unclassified", 0, None
    if second_score >= 3 and score - second_score <= 1:
        return "Mixed-sector dataset", score, None
    return best, score, _SECTORS[best]

def apply_adaptive_atmosphere(df, theme="Futuristic Dark"):
    """Apply a sector-aware atmosphere while respecting the selected visual identity."""
    sector, score, style = detect_sector(df)
    theme_tokens = {
        "Futuristic Dark": {"base": "#090D1A", "surface": "#11182A", "grid": "rgba(139,124,255,.12)", "glow_alpha": ".26"},
        "Luxury Professional": {"base": "#101113", "surface": "#191A1D", "grid": "rgba(215,194,138,.10)", "glow_alpha": ".18"},
        "Modern Minimal": {"base": "#F4F6FA", "surface": "#FFFFFF", "grid": "rgba(88,101,217,.09)", "glow_alpha": ".14"},
    }
    token = theme_tokens.get(theme, theme_tokens["Futuristic Dark"])
    sector_accent = style["colors"][1] if style else "#8B7CFF"
    sector_accent2 = style["colors"][2] if style else "#37D6F5"
    # Keep the chosen identity in control; sector detection only changes the ambient glow.
    if theme == "Luxury Professional":
        accent, accent2 = "#D7C28A", "#9DB4C8"
    elif theme == "Modern Minimal":
        accent, accent2 = "#5865D9", "#087F78"
    else:
        accent, accent2 = sector_accent, sector_accent2
    if theme == "Modern Minimal":
        base = token["base"]
        gradient = f"radial-gradient(ellipse at 12% 8%, {accent}18 0%, transparent 34%), radial-gradient(ellipse at 88% 82%, {accent2}14 0%, transparent 32%), linear-gradient(145deg, {base} 0%, #EDF1F8 58%, {accent}0C 100%)"
    else:
        base = token["base"]
        gradient = f"radial-gradient(ellipse at 12% 8%, {accent}38 0%, transparent 36%), radial-gradient(ellipse at 88% 82%, {accent2}25 0%, transparent 34%), linear-gradient(145deg, {base} 0%, {token['surface']} 58%, {accent}16 100%)"
    st.markdown(f"""
    <style>
    .stApp {{
        background: {gradient} !important;
        background-attachment: fixed !important;
    }}
    .stApp:before {{
        opacity: .18 !important;
        background-image: linear-gradient({accent}16 1px, transparent 1px),
                          linear-gradient(90deg, {accent}16 1px, transparent 1px) !important;
        background-size: 52px 52px !important;
        mask-image: linear-gradient(to bottom, black, transparent 82%) !important;
    }}
    div[data-testid="stMetric"] {{
        border-color: {accent}55 !important;
        box-shadow: 0 8px 28px {accent}12 !important;
    }}
    </style>
    """, unsafe_allow_html=True)
    description = f"{theme} · {sector}" if style else f"{theme} · {sector}"
    st.caption(f"✦ Adaptive atmosphere · {description} · visual identity preserved")
    return sector
