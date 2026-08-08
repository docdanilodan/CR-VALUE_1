# -*- coding: utf-8 -*-
"""
FinancePlus Cliente 360 + CloudFinance CR ULTIMATE - Streamlit
================================================================
Versione web per GitHub + Streamlit Cloud.
Non usa Tkinter. Mantiene il cuore operativo: import Centrale Rischi,
CF-Credit Score, micro-score, indicatori, garanzia MCC, report PDF e guida.
"""
from __future__ import annotations

import io
import json
import math
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import pandas as pd
import streamlit as st

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle, PageBreak
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

APP_NAME = "FinancePlus Cliente 360 + CloudFinance CR ULTIMATE"
APP_VERSION = "2.0 GitHub/Streamlit"
PRIMARY = "#1d71b8"
PRIMARY_DARK = "#165a92"
BRONZE = "#b8792a"
BG = "#f5f8fc"
CARD = "#ffffff"
TEXT = "#1f2d3d"
MUTED = "#64748b"
GREEN = "#00a651"
LIME = "#8ccf4f"
YELLOW = "#ffb000"
RED = "#f21a1a"

MONTHS_IT = {
    "gen": 1, "gennaio": 1, "feb": 2, "febbraio": 2, "mar": 3, "marzo": 3,
    "apr": 4, "aprile": 4, "mag": 5, "maggio": 5, "giu": 6, "giugno": 6,
    "lug": 7, "luglio": 7, "ago": 8, "agosto": 8, "set": 9, "sett": 9,
    "settembre": 9, "ott": 10, "ottobre": 10, "nov": 11, "novembre": 11,
    "dic": 12, "dicembre": 12,
}

KNOWN_BANKS = [
    "UNICREDIT SPA", "BNP PARIBAS LEASE GROUP", "AGOS DUCATO SPA", "BANCA IFIS S.P.A.",
    "BANCA NAZIONALE DEL LAVORO S.P.A.", "INTESA SANPAOLO SPA", "BANCO BPM SPA",
    "CREDITO EMILIANO SOCIETA PER AZIONI", "BANCA MONTE DEI PASCHI DI SIENA S.P.A.",
    "SELMA BIPIEMME LEASING SPA", "BPER BANCA SPA", "CREDIT AGRICOLE ITALIA S.P.A."
]

@dataclass
class CRRecord:
    period: str
    intermediario: str
    categoria: str
    accordato: float
    utilizzato: float
    durata_residua: str = "fino a 1 anno"
    note: str = ""

    @property
    def sconfinamento(self) -> float:
        return max(0.0, self.utilizzato - self.accordato)

    @property
    def utilizzo_pct(self) -> float:
        return self.utilizzato / self.accordato if self.accordato else (1.0 if self.utilizzato > 0 else 0.0)


def parse_decimal(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("EUR", "").replace("€", "").replace(" ", "")
    if not text:
        return 0.0
    text = text.replace(".", "").replace(",", ".")
    try:
        return float(re.sub(r"[^0-9.\-]", "", text) or 0)
    except Exception:
        return 0.0


def money(v: Any) -> str:
    try:
        return f"{float(v):,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "0"


def euro(v: Any) -> str:
    return "€ " + money(v)


def pct(v: Any, decimals: int = 1) -> str:
    try:
        return f"{float(v) * 100:.{decimals}f}%".replace(".", ",")
    except Exception:
        return "0,0%"


def detect_period(text: str, default: str = "2020-03") -> str:
    if not text:
        return default
    match = re.search(r"(gen|feb|mar|apr|mag|giu|lug|ago|set|sett|ott|nov|dic)[a-z]*[-\s/]*(20\d{2}|\d{2})", text, re.I)
    if match:
        month = MONTHS_IT.get(match.group(1).lower()[:3], 3)
        year_s = match.group(2)
        year = int(year_s if len(year_s) == 4 else "20" + year_s)
        return f"{year:04d}-{month:02d}"
    match = re.search(r"(20\d{2})[-/](0?[1-9]|1[0-2])", text)
    if match:
        return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}"
    return default


def add_months(period: str, delta: int) -> str:
    y, m = [int(x) for x in period.split("-")[:2]]
    idx = y * 12 + m - 1 + delta
    return f"{idx // 12:04d}-{idx % 12 + 1:02d}"


def last_n_periods(last_period: str, n: int) -> List[str]:
    return [add_months(last_period, -i) for i in range(max(1, n))]


def rating_from_score(score: float) -> str:
    if score >= 85:
        return "Sicurezza"
    if score >= 65:
        return "Solvibilità"
    if score >= 45:
        return "Vulnerabilità"
    if score >= 25:
        return "Rischio"
    return "Rischio Default"


def rating_color(rating: str) -> str:
    return {
        "Sicurezza": GREEN, "Solvibilità": LIME, "Vulnerabilità": YELLOW,
        "Rischio": RED, "Rischio Default": "#7f1d1d",
    }.get(rating, PRIMARY)


def read_uploaded_file(uploaded) -> Tuple[str, Optional[pd.DataFrame]]:
    name = uploaded.name.lower()
    raw = uploaded.read()
    uploaded.seek(0)
    if name.endswith(".csv"):
        for sep in [";", ",", "\t"]:
            try:
                df = pd.read_csv(io.BytesIO(raw), sep=sep)
                if len(df.columns) > 1:
                    return "", df
            except Exception:
                pass
        return raw.decode("utf-8", errors="ignore"), None
    if name.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(raw))
        return "", df
    if name.endswith(".pdf") and PdfReader is not None:
        try:
            reader = PdfReader(io.BytesIO(raw))
            parts = []
            for page in reader.pages:
                try:
                    parts.append(page.extract_text() or "")
                except Exception:
                    parts.append("")
            return "\n".join(parts), None
        except Exception:
            return "", None
    return raw.decode("utf-8", errors="ignore"), None


def records_from_dataframe(df: pd.DataFrame) -> List[CRRecord]:
    df = df.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]
    def pick(row, names, default=""):
        for n in names:
            if n in row and pd.notna(row[n]):
                return row[n]
        return default
    out: List[CRRecord] = []
    for _, row in df.iterrows():
        period = str(pick(row, ["period", "periodo", "mese", "data"], ""))
        period = period[:7] if re.match(r"20\d{2}-\d{2}", period) else detect_period(period, "2020-03")
        categoria = str(pick(row, ["categoria", "tipo", "rischio", "forma tecnica"], "Cassa"))
        cat_low = categoria.lower()
        if "auto" in cat_low:
            categoria = "Autoliquidanti"
        elif "revoca" in cat_low:
            categoria = "Revoca"
        elif "scaden" in cat_low or "mutuo" in cat_low or "leasing" in cat_low:
            categoria = "Scadenza"
        else:
            categoria = "Cassa"
        rec = CRRecord(
            period=period,
            intermediario=str(pick(row, ["intermediario", "banca", "ente", "istituto"], "Intermediario")),
            categoria=categoria,
            accordato=parse_decimal(pick(row, ["accordato", "accordato operativo", "accordato_operativo", "fido"], 0)),
            utilizzato=parse_decimal(pick(row, ["utilizzato", "esposizione", "debito", "uso"], 0)),
            durata_residua=str(pick(row, ["durata", "durata residua", "residual_duration"], "fino a 1 anno")),
            note=str(pick(row, ["note", "anomalie", "alert"], "")),
        )
        if rec.accordato or rec.utilizzato:
            out.append(rec)
    return out


def records_from_text(text: str) -> List[CRRecord]:
    out: List[CRRecord] = []
    if not text.strip():
        return out
    current_category = "Cassa"
    current_period = detect_period(text, "2020-03")
    for raw in text.splitlines():
        line = " ".join(raw.strip().split())
        if not line:
            continue
        lower = line.lower()
        per = detect_period(line, "")
        if per:
            current_period = per
        if "autoliquid" in lower:
            current_category = "Autoliquidanti"
        elif "revoca" in lower and "risch" in lower:
            current_category = "Revoca"
        elif "scadenza" in lower and "risch" in lower:
            current_category = "Scadenza"
        bank = None
        normalized = lower.replace(".", "")
        for b in KNOWN_BANKS:
            if b.lower().replace(".", "") in normalized:
                bank = b
                break
        if not bank:
            continue
        nums = []
        for token in re.findall(r"\d{1,3}(?:\.\d{3})*(?:,\d+)?%?|\d+(?:,\d+)?%?", line):
            if token.endswith("%"):
                continue
            nums.append(parse_decimal(token))
        if len(nums) >= 2:
            accordato = nums[0]
            utilizzato = nums[1]
            if len(nums) >= 3 and nums[1] <= 100 and nums[2] > 100:
                utilizzato = nums[2]
            note = "Tensione fin." if (current_category in {"Autoliquidanti", "Revoca"} and accordato and utilizzato / accordato > .85) or (current_category == "Scadenza" and accordato and utilizzato > accordato) else ""
            if accordato or utilizzato:
                out.append(CRRecord(current_period, bank, current_category, accordato, utilizzato, "oltre 1 anno" if current_category == "Scadenza" else "fino a 1 anno", note))
    return out


def load_demo_records() -> List[CRRecord]:
    demo_path = Path("data/centrale_rischi_demo.csv")
    if demo_path.exists():
        return records_from_dataframe(pd.read_csv(demo_path))
    # fallback minimale
    return [
        CRRecord("2020-03", "UNICREDIT SPA", "Autoliquidanti", 819448, 729448, "fino a 1 anno", "Tensione fin."),
        CRRecord("2020-03", "AGOS DUCATO SPA", "Revoca", 590300, 590409, "a revoca", "Tensione fin."),
        CRRecord("2020-03", "UNICREDIT SPA", "Scadenza", 933889, 933889, "oltre 1 anno", ""),
    ]


def records_to_dataframe(records: List[CRRecord]) -> pd.DataFrame:
    return pd.DataFrame([{
        "period": r.period, "intermediario": r.intermediario, "categoria": r.categoria,
        "accordato": r.accordato, "utilizzato": r.utilizzato, "sconfinamento": r.sconfinamento,
        "utilizzo_pct": r.utilizzo_pct, "durata_residua": r.durata_residua, "note": r.note,
    } for r in records])


def filter_window(df: pd.DataFrame, mode: str) -> pd.DataFrame:
    if df.empty:
        return df
    latest = sorted(df["period"].dropna().astype(str).unique())[-1]
    if "Ultimo" in mode and "12" not in mode and "36" not in mode:
        periods = [latest]
    elif "12" in mode:
        periods = last_n_periods(latest, 12)
    else:
        periods = last_n_periods(latest, 36)
    return df[df["period"].isin(periods)].copy()


def utilization(df: pd.DataFrame, category: str) -> float:
    f = df[df["categoria"] == category]
    acc = f["accordato"].sum()
    used = f["utilizzato"].sum()
    return float(used / acc) if acc else (1.0 if used else 0.0)


def score_for(df: pd.DataFrame, mode: str) -> int:
    w = filter_window(df, mode)
    if w.empty:
        return 61
    total_acc = w["accordato"].sum()
    total_used = w["utilizzato"].sum()
    util = float(total_used / total_acc) if total_acc else 0.0
    aut = utilization(w, "Autoliquidanti")
    rev = utilization(w, "Revoca")
    scad = utilization(w, "Scadenza")
    sconfs = int((w["sconfinamento"] > 0).sum())
    periods = max(1, w["period"].nunique())
    scon_amt = w["sconfinamento"].sum()
    score = 100.0
    score -= max(0.0, util - 0.65) * 90
    score -= max(0.0, aut - 0.85) * 45
    score -= max(0.0, rev - 0.85) * 55
    score -= max(0.0, scad - 1.00) * 70
    score -= min(30.0, sconfs * (2.0 / periods) * 8)
    if total_acc:
        score -= min(20.0, (scon_amt / total_acc) * 150)
    return int(max(8, min(97, round(score))))


def summary(df: pd.DataFrame, mode: str) -> Dict[str, Any]:
    w = filter_window(df, mode)
    if w.empty:
        return {}
    periods = max(1, w["period"].nunique())
    total_acc = w["accordato"].sum() / periods
    total_used = w["utilizzato"].sum() / periods
    aut = utilization(w, "Autoliquidanti")
    rev = utilization(w, "Revoca")
    scad = utilization(w, "Scadenza")
    cash_wallet_risk = (w.loc[w["categoria"].isin(["Revoca", "Scadenza"]), "accordato"].sum() / w["accordato"].sum()) if w["accordato"].sum() else 0
    duration = (w.loc[w["categoria"].isin(["Revoca", "Autoliquidanti"]), "accordato"].sum() / w["accordato"].sum()) if w["accordato"].sum() else 0
    score = score_for(df, mode)
    return {
        "accordato": total_acc, "utilizzato": total_used, "margine": total_acc - total_used,
        "aut_util": aut, "rev_util": rev, "scad_util": scad,
        "cash_wallet_risk": cash_wallet_risk, "duration": duration,
        "sconfinamenti": int((w["sconfinamento"] > 0).sum()), "sconfinamento_amount": w["sconfinamento"].sum(),
        "enti": w["intermediario"].nunique(), "linee": len(w), "score": score, "rating": rating_from_score(score),
    }


def alert_list(df: pd.DataFrame) -> List[str]:
    s = summary(df, "Ultimi 36")
    alerts = []
    if not s:
        return ["Nessun dato disponibile."]
    if s["aut_util"] > .85:
        alerts.append("Rischi autoliquidanti in tensione: utilizzo superiore all'85%.")
    if s["rev_util"] > .85:
        alerts.append("Rischi a revoca in tensione: margine operativo insufficiente.")
    if s["scad_util"] > 1:
        alerts.append("Rischi a scadenza oltre accordato: verificare piani e rate scadute.")
    if s["cash_wallet_risk"] > .60:
        alerts.append("Cash Wallet Risk Index elevato: portafoglio concentrato su revoca/scadenza.")
    if s["duration"] > .60:
        alerts.append("Duration elevata: esposizione eccessiva su breve termine.")
    if s["sconfinamenti"] > 0:
        alerts.append(f"Sconfinamenti rilevati: {s['sconfinamenti']} linee con utilizzo superiore all'accordato.")
    return alerts or ["Nessuna anomalia grave rilevata sui dati importati."]


def generate_pdf(company: str, df: pd.DataFrame, finance_amount: float, coverage: float) -> bytes:
    if not REPORTLAB_OK:
        return b""
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=1.2*cm, leftMargin=1.2*cm, topMargin=1.2*cm, bottomMargin=1.2*cm)
    styles = getSampleStyleSheet()
    title = ParagraphStyle("TitleFP", parent=styles["Title"], fontSize=18, leading=22, textColor=colors.HexColor(PRIMARY_DARK))
    h2 = ParagraphStyle("H2FP", parent=styles["Heading2"], fontSize=12, leading=15, textColor=colors.HexColor(PRIMARY))
    body = ParagraphStyle("BodyFP", parent=styles["BodyText"], fontSize=8.5, leading=11)
    story = [Paragraph("FinancePlus Cliente 360 + CloudFinance CR ULTIMATE", title), Spacer(1, 8), Paragraph(f"Azienda: {company or '-'}", h2), Paragraph(f"Generato il {datetime.now().strftime('%d/%m/%Y %H:%M')}", body), Spacer(1, 12)]
    for mode in ["Ultimo mese", "Ultimi 12", "Ultimi 36"]:
        s = summary(df, mode)
        if not s:
            continue
        data = [["Indicatore", "Valore"], ["Score", f"{s['score']}/100 - {s['rating']}"], ["Accordato medio", euro(s['accordato'])], ["Utilizzato medio", euro(s['utilizzato'])], ["Margine", euro(s['margine'])], ["Autoliquidanti", pct(s['aut_util'])], ["Revoca", pct(s['rev_util'])], ["Scadenza", pct(s['scad_util'])], ["Sconfinamenti", str(s['sconfinamenti'])]]
        t = Table(data, colWidths=[7*cm, 9*cm])
        t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor(PRIMARY)), ("TEXTCOLOR", (0,0), (-1,0), colors.white), ("GRID", (0,0), (-1,-1), .25, colors.HexColor("#b8c7d9")), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold")]))
        story += [Paragraph(mode, h2), t, Spacer(1, 10)]
    guarantee = finance_amount * coverage / 100
    story += [Paragraph("Garanzia MCC simulata", h2), Paragraph(f"Importo finanziamento: {euro(finance_amount)} - Copertura: {coverage:.0f}% - Garanzia stimata: {euro(guarantee)}", body), Spacer(1, 10)]
    story.append(Paragraph("Alert e raccomandazioni", h2))
    for a in alert_list(df):
        story.append(Paragraph("• " + a, body))
    story.append(PageBreak())
    detail = df.copy()
    detail["accordato"] = detail["accordato"].map(money)
    detail["utilizzato"] = detail["utilizzato"].map(money)
    detail["sconfinamento"] = detail["sconfinamento"].map(money)
    rows = [["Periodo", "Intermediario", "Categoria", "Accordato", "Utilizzato", "Sconf."]] + detail[["period", "intermediario", "categoria", "accordato", "utilizzato", "sconfinamento"]].head(45).values.tolist()
    t = Table(rows, colWidths=[2*cm, 4.1*cm, 3*cm, 2.4*cm, 2.4*cm, 2*cm])
    t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor(PRIMARY)), ("TEXTCOLOR", (0,0), (-1,0), colors.white), ("GRID", (0,0), (-1,-1), .25, colors.HexColor("#d6e2ee")), ("FONTSIZE", (0,0), (-1,-1), 7)]))
    story += [Paragraph("Dettaglio Centrale Rischi", h2), t]
    doc.build(story)
    return buffer.getvalue()


def apply_css():
    st.markdown(f"""
    <style>
    .stApp {{ background: {BG}; }}
    .fp-card {{ background: {CARD}; border:1px solid #dbe7f3; border-radius:14px; padding:18px; box-shadow:0 2px 8px rgba(15,23,42,.05); }}
    .fp-title {{ color:{PRIMARY_DARK}; font-weight:800; font-size:2rem; margin-bottom:.2rem; }}
    .fp-subtitle {{ color:{MUTED}; font-size:1rem; }}
    .metric-card {{ background:white; border-left:5px solid {PRIMARY}; border-radius:12px; padding:14px; }}
    .rating-pill {{ display:inline-block; padding:8px 14px; border-radius:999px; color:white; font-weight:700; }}
    .small-muted {{ color:{MUTED}; font-size:.88rem; }}
    </style>
    """, unsafe_allow_html=True)


def require_access_password() -> bool:
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main():
    st.set_page_config(page_title=APP_NAME, page_icon="📊", layout="wide")
    if not require_access_password():
        return
    apply_css()

    with st.sidebar:
        st.markdown(f"### {APP_NAME}")
        st.caption(APP_VERSION)
        section = st.radio("Menu", ["Dashboard", "Import Centrale Rischi", "CF-Credit Score", "Analisi quantitativa", "Micro-score", "Report PDF", "Guida GitHub/Streamlit"])
        st.divider()
        company = st.text_input("Azienda", value=st.session_state.get("company", "AZIENDA DEMO S.R.L."))
        st.session_state["company"] = company
        use_demo = st.toggle("Usa dati demo se non carico file", value=True)

    if "records" not in st.session_state:
        st.session_state["records"] = load_demo_records() if use_demo else []

    uploaded = None
    if section == "Import Centrale Rischi":
        uploaded = st.file_uploader("Carica PDF originale Banca d'Italia, CSV o Excel", type=["pdf", "csv", "xlsx", "xls", "txt"])
        if uploaded is not None:
            text, df_uploaded = read_uploaded_file(uploaded)
            records = records_from_dataframe(df_uploaded) if df_uploaded is not None else records_from_text(text)
            if not records and use_demo:
                st.warning("Il file non è leggibile o non contiene righe riconosciute. Carico dati demo per test operativo.")
                records = load_demo_records()
            st.session_state["records"] = records
            st.success(f"Record importati: {len(records)}")

    df = records_to_dataframe(st.session_state.get("records", []))
    if df.empty and use_demo:
        st.session_state["records"] = load_demo_records()
        df = records_to_dataframe(st.session_state["records"])

    st.markdown(f"<div class='fp-title'>{APP_NAME}</div><div class='fp-subtitle'>Cliente 360, Centrale Rischi, score, micro-score, MCC e report PDF.</div>", unsafe_allow_html=True)
    st.write("")

    if section == "Dashboard":
        s = summary(df, "Ultimi 36")
        score = s.get("score", 0)
        rating = s.get("rating", "-")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("CF-Credit Score", f"{score}/100", rating)
        c2.metric("Accordato medio", euro(s.get("accordato", 0)))
        c3.metric("Utilizzato medio", euro(s.get("utilizzato", 0)))
        c4.metric("Sconfinamenti", int(s.get("sconfinamenti", 0)))
        st.markdown(f"<span class='rating-pill' style='background:{rating_color(rating)}'>{rating}</span>", unsafe_allow_html=True)
        st.write("")
        left, right = st.columns([1.2, 1])
        with left:
            st.subheader("Andamento mensile")
            trend = df.groupby("period", as_index=False)[["accordato", "utilizzato", "sconfinamento"]].sum().sort_values("period")
            st.line_chart(trend.set_index("period")[["accordato", "utilizzato"]])
            st.bar_chart(trend.set_index("period")[["sconfinamento"]])
        with right:
            st.subheader("Alert principali")
            for a in alert_list(df):
                st.warning(a) if "tensione" in a.lower() or "sconfin" in a.lower() or "elevat" in a.lower() else st.success(a)
            st.subheader("Composizione per categoria")
            cat = df.groupby("categoria", as_index=False)[["accordato", "utilizzato"]].sum()
            st.dataframe(cat, use_container_width=True, hide_index=True)

    elif section == "Import Centrale Rischi":
        st.subheader("Tabella record importati")
        edited = st.data_editor(df, use_container_width=True, num_rows="dynamic", key="editor_cr")
        if st.button("Salva modifiche in sessione"):
            st.session_state["records"] = [CRRecord(str(r.period), str(r.intermediario), str(r.categoria), parse_decimal(r.accordato), parse_decimal(r.utilizzato), str(r.durata_residua), str(r.note)) for r in edited.itertuples(index=False)]
            st.success("Dati aggiornati nella sessione Streamlit.")
        st.download_button("Scarica CSV normalizzato", edited.to_csv(index=False).encode("utf-8"), "centrale_rischi_normalizzata.csv", "text/csv")

    elif section == "CF-Credit Score":
        cols = st.columns(3)
        for col, mode in zip(cols, ["Ultimo mese", "Ultimi 12", "Ultimi 36"]):
            s = summary(df, mode)
            score = s.get("score", 0); rating = s.get("rating", "-")
            col.metric(mode, f"{score}/100", rating)
            col.markdown(f"<span class='rating-pill' style='background:{rating_color(rating)}'>{rating}</span>", unsafe_allow_html=True)
        st.subheader("Matrice indicatori")
        rows = []
        for mode in ["Ultimo mese", "Ultimi 12", "Ultimi 36"]:
            s = summary(df, mode)
            rows.append({"Periodo": mode, "Autoliquidanti": pct(s.get("aut_util",0)), "Revoca": pct(s.get("rev_util",0)), "Scadenza": pct(s.get("scad_util",0)), "Cash Wallet Risk": pct(s.get("cash_wallet_risk",0)), "Duration": pct(s.get("duration",0)), "Rating": s.get("rating", "-")})
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    elif section == "Analisi quantitativa":
        mode = st.selectbox("Perimetro", ["Ultimo mese", "Ultimi 12", "Ultimi 36"], index=2)
        s = summary(df, mode)
        table = pd.DataFrame([
            ["Ammontare affidamenti", euro(s.get("accordato",0))], ["Ammontare utilizzi", euro(s.get("utilizzato",0))], ["Margine utilizzo", euro(s.get("margine",0))],
            ["Utilizzo autoliquidanti", pct(s.get("aut_util",0))], ["Utilizzo revoca", pct(s.get("rev_util",0))], ["Utilizzo scadenza", pct(s.get("scad_util",0))],
            ["Cash Wallet Risk Index", pct(s.get("cash_wallet_risk",0))], ["Duration", pct(s.get("duration",0))], ["Enti segnalanti", s.get("enti",0)], ["Linee", s.get("linee",0)],
        ], columns=["Indicatore", "Valore"])
        st.dataframe(table, use_container_width=True, hide_index=True)
        st.subheader("Dettaglio per intermediario")
        by_bank = df.groupby("intermediario", as_index=False)[["accordato", "utilizzato", "sconfinamento"]].sum().sort_values("utilizzato", ascending=False)
        st.dataframe(by_bank, use_container_width=True, hide_index=True)

    elif section == "Micro-score":
        st.subheader("Micro-score per area")
        s = summary(df, "Ultimi 36")
        micro = pd.DataFrame([
            ["Rischi autoliquidanti", 100 - max(0, s.get("aut_util",0)-.85)*130, "Controlla margine su anticipo fatture/portafoglio."],
            ["Rischi a revoca", 100 - max(0, s.get("rev_util",0)-.85)*150, "Controlla aperture di credito e utilizzi a breve."],
            ["Rischi a scadenza", 100 - max(0, s.get("scad_util",0)-1)*160, "Controlla mutui/leasing e regolarità rimborsi."],
            ["Equilibrio cassa", 100 - max(0, s.get("cash_wallet_risk",0)-.60)*110 - max(0, s.get("duration",0)-.60)*90, "Bilanciamento del portafoglio cassa."],
            ["Sconfinamenti", max(10, 90 - s.get("sconfinamenti",0)*4), "Numero e importo delle linee oltre accordato."],
        ], columns=["Area", "Score", "Commento"])
        micro["Score"] = micro["Score"].clip(0, 100).round(0).astype(int)
        micro["Rating"] = micro["Score"].apply(rating_from_score)
        st.dataframe(micro, use_container_width=True, hide_index=True)
        st.subheader("Linee in tensione")
        tensione = df[(df["utilizzo_pct"] > .85) | (df["sconfinamento"] > 0)].copy()
        tensione["utilizzo_pct"] = tensione["utilizzo_pct"].map(lambda x: pct(x))
        st.dataframe(tensione, use_container_width=True, hide_index=True)

    elif section == "Report PDF":
        st.subheader("Garanzia MCC e report operativo")
        c1, c2 = st.columns(2)
        finance_amount = c1.number_input("Importo finanziamento", min_value=0.0, value=300000.0, step=10000.0)
        coverage = c2.slider("Copertura MCC simulata", 0, 100, 80)
        st.metric("Garanzia stimata", euro(finance_amount * coverage / 100))
        if REPORTLAB_OK:
            pdf = generate_pdf(company, df, finance_amount, coverage)
            st.download_button("Genera e scarica report PDF", pdf, f"report_financeplus_{company.replace(' ', '_')}.pdf", "application/pdf")
        else:
            st.error("ReportLab non installato. Aggiungi reportlab in requirements.txt per generare PDF.")
        st.download_button("Scarica dati JSON", json.dumps({"company": company, "records": df.to_dict(orient="records")}, ensure_ascii=False, indent=2).encode("utf-8"), "financeplus_sessione.json", "application/json")

    elif section == "Guida GitHub/Streamlit":
        st.subheader("Come pubblicare su GitHub e Streamlit Cloud")
        st.markdown("""
        1. Carica su GitHub l'intera cartella del progetto.
        2. Su Streamlit Cloud scegli il repository.
        3. Imposta come file principale `streamlit_app.py`.
        4. Streamlit installerà automaticamente `requirements.txt`.
        5. Per la versione desktop usa invece `python app_cliente360_cloudfinance_cr_ultimate.py` sul tuo PC.
        """)
        st.info("La versione Streamlit non usa Tkinter, quindi è compatibile con Streamlit Cloud. La versione desktop resta disponibile nel file .py originale.")
        st.subheader("Struttura consigliata")
        st.code("""FinancePlus_Cliente360_CloudFinance_Ultimate_GitHub_Streamlit/
├── streamlit_app.py
├── app_cliente360_cloudfinance_cr_ultimate.py
├── requirements.txt
├── README.md
├── .streamlit/config.toml
├── data/centrale_rischi_demo.csv
├── docs/manuale_illustrativo_cliente360_cloudfinance_ultimate.pdf
└── assets/""")

if __name__ == "__main__":
    main()
