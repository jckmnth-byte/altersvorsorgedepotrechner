from __future__ import annotations

import html
import inspect
from collections import deque
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Deque, Dict, List, Optional, Sequence, Tuple

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st


# =============================================================================
# KONSTANTEN & DARK-MODE-FARBSCHEMA (OHNE EMOJIS)
# =============================================================================

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL = BASE_DIR / "msci_world_timeseries.xlsx"
CACHE_VERSION = "v24_experten_bootstrap_px_und_perf"

# Gesetzliche Ertragsanteilstabelle (§ 22 Nr. 1 Satz 3 Buchst. a Doppelbuchst. bb EStG)
ERTRAGSANTEIL_TABELLE: Dict[int, float] = {
    55: 0.26, 56: 0.26, 57: 0.25, 58: 0.24, 59: 0.23,
    60: 0.22, 61: 0.22, 62: 0.21, 63: 0.20, 64: 0.19,
    65: 0.18, 66: 0.18, 67: 0.17, 68: 0.16, 69: 0.15,
    70: 0.15, 71: 0.14, 72: 0.13, 73: 0.13, 74: 0.12,
    75: 0.11, 76: 0.10, 77: 0.10, 78: 0.09, 79: 0.09,
    80: 0.08, 81: 0.08, 82: 0.07, 83: 0.07, 84: 0.06,
    85: 0.06, 86: 0.05, 87: 0.05, 88: 0.04, 89: 0.04,
    90: 0.04, 91: 0.03, 92: 0.03, 93: 0.03, 94: 0.02,
    95: 0.02, 96: 0.02, 97: 0.01,
}

STRATEGIEN_REIHENFOLGE: List[str] = [
    "Hybrid (Altersvorsorgedepot und ETF)",
    "Freies ETF-Depot",
    "Altersvorsorgedepot komplett",
    "Schicht 3 Nettopolice",
    "HARF22 Bruttopolice",
]

# Helle, klar unterscheidbare Kurvenfarben fuer Dark Mode
COLORS: Dict[str, str] = {
    "Hybrid (Altersvorsorgedepot und ETF)": "#2DD4BF",
    "Freies ETF-Depot": "#F59E0B",
    "Altersvorsorgedepot komplett": "#60A5FA",
    "Schicht 3 Nettopolice": "#A78BFA",
    "HARF22 Bruttopolice": "#FB7185",
}

PLOTLY_DASH: Dict[str, str] = {
    "Hybrid (Altersvorsorgedepot und ETF)": "solid",
    "Freies ETF-Depot": "solid",
    "Altersvorsorgedepot komplett": "dash",
    "Schicht 3 Nettopolice": "dashdot",
    "HARF22 Bruttopolice": "dot",
}

PLOTLY_MARKERS: Dict[str, str] = {
    "Hybrid (Altersvorsorgedepot und ETF)": "circle",
    "Freies ETF-Depot": "square",
    "Altersvorsorgedepot komplett": "diamond",
    "Schicht 3 Nettopolice": "triangle-up",
    "HARF22 Bruttopolice": "x",
}

SCHNELLRECHNER_VAR_ORDER: List[str] = ["rente", "sparrate", "rest", "entnahme", "anspar"]

SCHNELLRECHNER_VARS: Dict[str, Dict[str, Any]] = {
    "rente": {
        "label": "Monatliche Netto-Rente (€/M., real)",
        "kurz": "Monatliche Netto-Rente",
        "einheit_real": "€/M. (real)",
        "einheit_nom": "€/M. (nom. Start)",
        "besser": "hoch",
        "help": "Gewünschte bzw. erreichbare monatliche Zusatzrente nach Steuern in heutiger Kaufkraft.",
    },
    "sparrate": {
        "label": "Monatliche Start-Sparrate (€/M., real)",
        "kurz": "Start-Sparrate",
        "einheit_real": "€/M. (real)",
        "einheit_nom": "€/M. (Start)",
        "besser": "niedrig",
        "help": "Monatliche Eigen-Einzahlung zu Beginn des Sparplans in heutiger Kaufkraft.",
    },
    "rest": {
        "label": "Ziel-Restvermögen am Ende (€, real)",
        "kurz": "Restvermögen am Ende",
        "einheit_real": "€ (real)",
        "einheit_nom": "€ (nominal)",
        "besser": "hoch",
        "help": "Netto-Kapital nach latenten Steuern, das am Ende der Auszahlungsdauer noch übrig sein soll (0 € = vollständiger Kapitalverzehr).",
    },
    "entnahme": {
        "label": "Auszahlungsdauer / Rentenbezugszeit (Jahre)",
        "kurz": "Auszahlungsdauer",
        "einheit_real": "Jahre",
        "einheit_nom": "Jahre",
        "besser": "hoch",
        "help": "Wie viele Jahre im Ruhestand die monatliche Wunschrente bezogen wird (bestimmt zusammen mit dem Rentenbeginn das Endalter).",
    },
    "anspar": {
        "label": "Anspardauer bis Rentenbeginn (Jahre)",
        "kurz": "Anspardauer",
        "einheit_real": "Jahre",
        "einheit_nom": "Jahre",
        "besser": "niedrig",
        "help": "Wie viele Jahre ab Startalter eingezahlt wird, bevor der Rentenbezug startet (Startalter + Anspardauer = Renteneintrittsalter).",
    },
}

PLOTLY_CONFIG: Dict[str, object] = {
    "displaylogo": False,
    "responsive": True,
    "modeBarButtonsToRemove": ["lasso2d", "select2d", "autoScale2d"],
    "toImageButtonOptions": {
        "format": "svg",
        "filename": "altersvorsorge_grafik",
        "scale": 2,
    },
}


# =============================================================================
# CUSTOM CSS (KONSISTENTES DARK-DESIGN MIT HOHEM KONTRAST & TEXTUMBRUCH)
# =============================================================================

CUSTOM_CSS = """
<style>
    :root {
        --page-bg: #0B1120;
        --surface: #111827;
        --surface-elevated: #1E293B;
        --surface-soft: #162032;
        --border-subtle: #263449;
        --border-strong: #3B4D68;
        --text-primary: #F1F5F9;
        --text-secondary: #CBD5E1;
        --text-muted: #94A3B8;
        --accent-teal: #0F766E;
        --accent-teal-bright: #14B8A6;
        --accent-blue: #38BDF8;
        --accent-amber: #F59E0B;
    }

    html, body, .stApp, [data-testid="stAppViewContainer"] {
        background-color: var(--page-bg) !important;
        color: var(--text-primary) !important;
        font-family: "Inter", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif;
    }

    header[data-testid="stHeader"] {
        background-color: var(--page-bg) !important;
    }

    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 3.0rem;
        max-width: 1440px;
    }

    .stMarkdown p, .stMarkdown li, [data-testid="stWidgetLabel"] p,
    [data-testid="stRadio"] label, [data-testid="stCheckbox"] label,
    [data-testid="stCaptionContainer"] {
        color: var(--text-primary);
    }

    [data-testid="stCaptionContainer"] p {
        color: var(--text-muted) !important;
    }

    h1 {
        font-size: 1.78rem !important;
        font-weight: 700 !important;
        color: #F8FAFC !important;
        letter-spacing: -0.02em;
        border-bottom: 2px solid var(--border-strong);
        padding-bottom: 0.45rem;
        margin-bottom: 0.5rem !important;
    }

    h2 {
        font-size: 1.24rem !important;
        font-weight: 650 !important;
        color: #E2E8F0 !important;
        margin-top: 1.5rem !important;
        margin-bottom: 0.65rem !important;
        border-bottom: 1px solid var(--border-subtle);
        padding-bottom: 0.28rem;
    }

    h3 {
        font-size: 1.05rem !important;
        font-weight: 650 !important;
        color: #F1F5F9 !important;
        margin-top: 1.05rem !important;
    }

    /* Primary & Secondary Buttons: weisse Schrift auf tiefem Petrol */
    .stButton > button[kind="primary"],
    .stButton > button[data-testid="baseButton-primary"],
    button[kind="primary"] {
        background-color: var(--accent-teal) !important;
        border: 1px solid var(--accent-teal-bright) !important;
        color: #FFFFFF !important;
        font-weight: 650 !important;
        border-radius: 8px !important;
        padding: 0.58rem 1.3rem !important;
        box-shadow: 0 2px 8px rgba(20, 184, 166, 0.25) !important;
    }

    .stButton > button[kind="primary"] *,
    .stButton > button[data-testid="baseButton-primary"] *,
    button[kind="primary"] * {
        color: #FFFFFF !important;
    }

    .stButton > button[kind="primary"]:hover,
    .stButton > button[data-testid="baseButton-primary"]:hover,
    button[kind="primary"]:hover {
        background-color: #0D9488 !important;
        border-color: #2DD4BF !important;
        color: #FFFFFF !important;
    }

    .stButton > button[kind="secondary"],
    .stButton > button[data-testid="baseButton-secondary"] {
        background-color: var(--surface-elevated) !important;
        border: 1px solid var(--border-strong) !important;
        color: var(--text-primary) !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
    }

    /* Seitenleiste */
    section[data-testid="stSidebar"] {
        background-color: #0F172A !important;
        border-right: 1px solid var(--border-subtle) !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpander"] {
        background-color: var(--surface) !important;
        border: 1px solid var(--border-subtle) !important;
        border-radius: 8px !important;
        margin-bottom: 0.55rem !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpander"] summary,
    section[data-testid="stSidebar"] [data-testid="stExpander"] summary p,
    section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    section[data-testid="stSidebar"] [data-testid="stCheckbox"] p {
        color: var(--text-primary) !important;
        opacity: 1 !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpander"] summary p {
        font-weight: 600 !important;
        color: #E2E8F0 !important;
    }

    section[data-testid="stSidebar"] [data-testid="stSliderTickBarMin"],
    section[data-testid="stSidebar"] [data-testid="stSliderTickBarMax"],
    section[data-testid="stSidebar"] [data-testid="stThumbValue"] {
        color: var(--text-secondary) !important;
        opacity: 1 !important;
    }

    section[data-testid="stSidebar"] input,
    section[data-testid="stSidebar"] [data-baseweb="select"] > div {
        background-color: var(--surface-elevated) !important;
        color: var(--text-primary) !important;
        border-color: var(--border-strong) !important;
    }

    /* Kompakte Ausrichtung von Vollbreiten-Ueberschrift + Schieberegler + exakter Zahleneingabe */
    .sl-lbl-txt {
        font-size: 0.855rem;
        font-weight: 500;
        color: var(--text-primary);
        line-height: 1.32;
    }

    .sl-hdr-fb {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.35rem;
        width: 100%;
        font-size: 0.855rem;
        font-weight: 500;
        color: var(--text-primary);
        line-height: 1.32;
        margin-top: 0.35rem;
        margin-bottom: 0.05rem;
    }

    .sl-hdr-q {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 16px;
        height: 16px;
        border-radius: 50%;
        border: 1px solid var(--border-strong);
        color: var(--text-muted);
        font-size: 0.70rem;
        font-weight: 700;
        flex: 0 0 16px;
        cursor: help;
    }

    section[data-testid="stSidebar"] [data-testid="stElementContainer"]:has(.sl-lbl-txt) {
        margin-bottom: -0.65rem !important;
    }

    [data-testid="stMainBlockContainer"] [data-testid="stElementContainer"]:has(.sl-lbl-txt) {
        margin-bottom: -0.55rem !important;
    }

    section[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] {
        align-items: center !important;
        gap: 0.45rem !important;
    }

    section[data-testid="stSidebar"] button[data-testid="stNumberInputStepDown"],
    section[data-testid="stSidebar"] button[data-testid="stNumberInputStepUp"] {
        display: none !important;
    }

    section[data-testid="stSidebar"] [data-testid="stNumberInput"] input {
        padding-left: 0.42rem !important;
        padding-right: 0.42rem !important;
        text-align: right !important;
        font-size: 0.84rem !important;
        font-variant-numeric: tabular-nums !important;
    }

    /* Hauptbereich: Boxen & Eingaben einheitlich OBEN ausrichten; nur Slider+Eingabe zentrieren */
    [data-testid="stMainBlockContainer"] [data-testid="stHorizontalBlock"] {
        align-items: flex-start !important;
    }

    [data-testid="stMainBlockContainer"] [data-testid="stHorizontalBlock"]:has([data-testid="stSlider"]) {
        align-items: center !important;
    }

    [data-testid="stNumberInput"] input {
        font-variant-numeric: tabular-nums !important;
    }

    /* Reiter-Navigation */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.35rem;
        background-color: var(--surface);
        padding: 0.38rem;
        border-radius: 10px;
        border: 1px solid var(--border-subtle);
        margin-bottom: 1.0rem;
        flex-wrap: wrap;
    }

    .stTabs [data-baseweb="tab"] {
        background-color: transparent !important;
        color: var(--text-muted) !important;
        border-radius: 7px !important;
        padding: 0.5rem 0.95rem !important;
        font-weight: 600 !important;
        font-size: 0.90rem !important;
        border: 1px solid transparent !important;
    }

    .stTabs [data-baseweb="tab"]:hover {
        background-color: var(--surface-elevated) !important;
        color: #F8FAFC !important;
    }

    .stTabs [aria-selected="true"] {
        background-color: var(--surface-elevated) !important;
        color: #2DD4BF !important;
        border: 1px solid var(--border-strong) !important;
        box-shadow: 0 1px 4px rgba(0, 0, 0, 0.28);
    }

    .stTabs [data-baseweb="tab-highlight"] {
        display: none !important;
    }

    /* Responsive KPI-Karten */
    .kpi-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
        gap: 0.85rem;
        margin: 0.85rem 0 1.2rem 0;
        align-items: stretch;
    }

    .kpi-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-top: 3px solid #60A5FA;
        border-radius: 8px;
        padding: 0.95rem 1.05rem;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.22);
        min-width: 0;
        overflow: hidden;
    }

    .kpi-card.kpi-winner {
        border-top: 3px solid #2DD4BF;
        background-color: #0D2629;
        border-color: #155E63;
    }

    .kpi-label {
        font-size: 0.78rem;
        font-weight: 650;
        color: var(--text-secondary);
        line-height: 1.35;
        margin-bottom: 0.35rem;
    }

    .kpi-value {
        font-size: clamp(1.00rem, 1.18vw, 1.28rem);
        font-weight: 700;
        color: #F8FAFC;
        white-space: normal;
        overflow-wrap: break-word;
        word-break: break-word;
        line-height: 1.26;
        margin-bottom: 0.28rem;
    }

    .kpi-sub {
        font-size: 0.80rem;
        color: var(--text-muted);
        line-height: 1.35;
    }

    .info-panel {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-left: 4px solid var(--accent-blue);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin: 0.75rem 0 1.05rem 0;
        font-size: 0.92rem;
        line-height: 1.60;
        color: var(--text-primary);
    }

    .step-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-left: 4px solid var(--accent-teal-bright);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin-bottom: 0.80rem;
        font-size: 0.92rem;
        line-height: 1.62;
        color: var(--text-primary);
    }

    .step-title {
        font-weight: 700;
        font-size: 0.94rem;
        color: #5EEAD4;
        margin-bottom: 0.35rem;
    }

    .disclaimer-box {
        background-color: #271E0C;
        border: 1px solid #78350F;
        border-left: 4px solid var(--accent-amber);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin-top: 1.1rem;
        font-size: 0.90rem;
        line-height: 1.60;
        color: #FEF3C7;
    }

    .legend-box {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin-top: 0.60rem;
        margin-bottom: 1.0rem;
        font-size: 0.89rem;
        line-height: 1.65;
        color: var(--text-secondary);
    }

    .legend-box b {
        color: #F8FAFC;
    }

    /* Erklaerungstabellen mit sauberem Textumbruch */
    .doc-table-wrap {
        width: 100%;
        overflow-x: auto;
        margin: 0.55rem 0 1.15rem 0;
        border: 1px solid var(--border-subtle);
        border-radius: 8px;
        background-color: var(--surface);
    }

    table.doc-table {
        width: 100%;
        border-collapse: collapse;
        table-layout: fixed;
        font-size: 0.89rem;
        line-height: 1.55;
        color: var(--text-primary);
    }

    table.doc-table thead th {
        background-color: var(--surface-elevated);
        color: #F8FAFC;
        font-weight: 700;
        text-align: left;
        padding: 0.72rem 0.90rem;
        border-bottom: 1px solid var(--border-strong);
        white-space: normal;
        word-wrap: break-word;
    }

    table.doc-table tbody td {
        padding: 0.72rem 0.90rem;
        border-bottom: 1px solid var(--border-subtle);
        vertical-align: top;
        color: var(--text-secondary);
        white-space: normal;
        word-wrap: break-word;
        overflow-wrap: break-word;
    }

    table.doc-table tbody tr:last-child td {
        border-bottom: none;
    }

    table.doc-table tbody tr:nth-child(even) {
        background-color: #141D2E;
    }

    table.doc-table tbody td:first-child {
        color: #F8FAFC;
        font-weight: 600;
    }

    .badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.45rem;
        margin: 0.35rem 0 0.85rem 0;
    }

    .status-badge {
        background-color: var(--surface);
        border: 1px solid var(--border-strong);
        border-radius: 999px;
        padding: 0.24rem 0.75rem;
        font-size: 0.78rem;
        font-weight: 600;
        color: var(--text-secondary);
    }

    .status-badge.active {
        background-color: #0F2E2B;
        border-color: #14B8A6;
        color: #5EEAD4;
    }

    .sidebar-caption {
        font-size: 0.78rem;
        font-weight: 700;
        color: #5EEAD4;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-bottom: 0.45rem;
    }

    /* Dossier-Karten: 2-Spalten-Raster & Schritt-fuer-Schritt-Timeline */
    .dossier-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(320px, 1fr));
        gap: 0.90rem;
        margin: 0.55rem 0 1.05rem 0;
    }

    .dossier-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-top: 3px solid var(--accent-teal-bright);
        border-radius: 8px;
        padding: 0.95rem 1.10rem;
        font-size: 0.90rem;
        line-height: 1.58;
        color: var(--text-secondary);
    }

    .dossier-card.card-blue {
        border-top-color: var(--accent-blue);
    }

    .dossier-card.card-amber {
        border-top-color: var(--accent-amber);
    }

    .dossier-card-title {
        font-weight: 700;
        font-size: 0.95rem;
        color: #F8FAFC;
        margin-bottom: 0.45rem;
    }

    .dossier-card ul {
        margin: 0.25rem 0 0.25rem 1.15rem;
        padding: 0;
    }

    .dossier-card li {
        margin-bottom: 0.35rem;
        color: var(--text-secondary);
    }

    .dossier-card b {
        color: #F8FAFC;
    }

    .timeline-wrap {
        display: flex;
        flex-direction: column;
        gap: 0.65rem;
        margin: 0.55rem 0 1.15rem 0;
    }

    .timeline-step {
        display: flex;
        align-items: flex-start;
        gap: 0.85rem;
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-radius: 8px;
        padding: 0.85rem 1.05rem;
    }

    .timeline-badge {
        flex: 0 0 28px;
        height: 28px;
        border-radius: 50%;
        background-color: #0F2E2B;
        border: 1px solid #14B8A6;
        color: #5EEAD4;
        font-weight: 700;
        font-size: 0.84rem;
        display: flex;
        align-items: center;
        justify-content: center;
        margin-top: 0.08rem;
    }

    .timeline-body {
        flex: 1;
        min-width: 0;
        font-size: 0.90rem;
        line-height: 1.58;
        color: var(--text-secondary);
    }

    .timeline-head {
        font-weight: 700;
        font-size: 0.93rem;
        color: #F8FAFC;
        margin-bottom: 0.22rem;
    }

    .timeline-body b {
        color: #F8FAFC;
    }

    .tax-formula-box {
        background-color: #0D1B2A;
        border: 1px solid #1E3A5F;
        border-left: 4px solid #38BDF8;
        border-radius: 8px;
        padding: 0.90rem 1.10rem;
        margin: 0.55rem 0 1.00rem 0;
        font-size: 0.89rem;
        line-height: 1.62;
        color: var(--text-secondary);
    }

    .tax-formula-box b {
        color: #F8FAFC;
    }

    .tax-formula-box code {
        background-color: #16263D;
        color: #7DD3FC;
        padding: 0.12rem 0.36rem;
        border-radius: 4px;
        font-size: 0.84rem;
    }

    /* Kompakte 3-Spalten-Konzeptkarten (z. B. Entnahmeplan / Leibrente / Kombi-Rente) */
    .concept-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
        gap: 0.80rem;
        margin: 0.55rem 0 1.05rem 0;
    }

    .concept-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-top: 3px solid var(--accent-teal-bright);
        border-radius: 8px;
        padding: 0.85rem 1.00rem;
        font-size: 0.88rem;
        line-height: 1.54;
        color: var(--text-secondary);
    }

    .concept-card.c-amber { border-top-color: var(--accent-amber); }
    .concept-card.c-blue { border-top-color: var(--accent-blue); }
    .concept-card.c-purple { border-top-color: #A78BFA; }

    .concept-title {
        font-weight: 700;
        font-size: 0.93rem;
        color: #F8FAFC;
        margin-bottom: 0.30rem;
    }

    .concept-card b {
        color: #F8FAFC;
    }

    .chart-guide {
        background-color: #0F1A2C;
        border-left: 3px solid #38BDF8;
        border-radius: 0 6px 6px 0;
        padding: 0.55rem 0.90rem;
        margin: 0.25rem 0 0.65rem 0;
        font-size: 0.87rem;
        line-height: 1.52;
        color: var(--text-secondary);
    }

    .chart-guide b {
        color: #E2E8F0;
    }

    /* Einheitliche Oberkanten-Ausrichtung in der 5-Spalten-Schnellrechner-Leiste */
    .sr-target-wrap {
        display: flex;
        flex-direction: column;
        width: 100%;
    }

    .sr-target-lbl {
        font-size: 0.875rem;
        font-weight: 500;
        color: #5EEAD4;
        line-height: 1.4;
        margin-bottom: 0.34rem;
        min-height: 1.35rem;
    }

    .sr-target-wrap.sr-t2 .sr-target-lbl {
        color: #7DD3FC;
    }

    .sr-target-pill {
        background-color: #0D2629;
        border: 1px dashed #14B8A6;
        border-radius: 8px;
        min-height: 40px;
        padding: 0.38rem 0.68rem;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.35rem;
        font-size: 0.84rem;
        font-weight: 650;
        color: #F8FAFC;
        box-sizing: border-box;
    }

    .sr-target-wrap.sr-t2 .sr-target-pill {
        background-color: #102038;
        border-color: #38BDF8;
    }

    .sr-target-tag {
        font-size: 0.72rem;
        font-weight: 700;
        color: #5EEAD4;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        white-space: nowrap;
    }

    .sr-target-wrap.sr-t2 .sr-target-tag {
        color: #7DD3FC;
    }

    /* Seitenleisten-Gruppenueberschriften & dezenter Expertenbereich */
    .sb-group-title {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #5EEAD4;
        margin: 0.85rem 0 0.35rem 0;
        padding-bottom: 0.22rem;
        border-bottom: 1px solid #263449;
    }

    .sb-group-title.sb-expert-grp {
        color: #94A3B8;
        border-bottom-style: dashed;
        margin-top: 0.95rem;
    }

    .sb-expert-hint {
        font-size: 0.77rem;
        color: #94A3B8;
        line-height: 1.4;
        background-color: #0D1424;
        border: 1px dashed #263449;
        border-radius: 7px;
        padding: 0.45rem 0.65rem;
        margin-top: 0.25rem;
    }

    .sb-expert-hint b {
        color: #CBD5E1;
    }
</style>
"""


# =============================================================================
# 1. PARAMETER-DATACLASSES
# =============================================================================

@dataclass(frozen=True)
class MakroParameter:
    inflation_pa: float = 0.020
    dynamik_sparrate_pa: float = 0.020
    dynamik_entnahme_pa: float = 0.020
    dynamik_foerdergrenze_pa: float = 0.000
    basiszins_vorabpauschale_pa: float = 0.025
    dividendenrendite_pa: float = 0.020
    dynamische_makro_zyklen: bool = True
    makro_zyklus_seed: int = 101
    anzahl_kinder: int = 0
    kinderzulage_pa: float = 300.0
    kinderzulage_start_jahr: int = 1
    kinderzulage_dauer_jahre: int = 20


@dataclass(frozen=True)
class PortfolioAllokation:
    aktienquote_einzahl: float = 1.00
    aktienquote_auszahl: float = 0.70
    tagesgeld_zins_pa: float = 0.025
    umschichtung_jahre_vor_rente: int = 5
    umschichtung_schritte: int = 5
    cashflow_rebalancing_etf: bool = True
    versicherung_ablaufmanagement: bool = True


@dataclass(frozen=True)
class BootstrapKalibrierung:
    stationaerer_block_bootstrap: bool = True
    regime_kopplung_aktiv: bool = True
    drift_daempfung_pa: float = 0.010
    startbewertung_normalisierung_pa: float = 0.005
    drift_unsicherheit_pa: float = 0.0075
    geschichteter_drift: bool = True
    mean_reversion_aktiv: bool = True
    mean_reversion_staerke_pa: float = 0.07
    fx_risiko_aktiv: bool = True
    fx_vola_pa: float = 0.060
    makro_aktien_kopplung: bool = True
    rentenstart_stresstest: str = "Kein künstlicher Schock"


@dataclass(frozen=True)
class SteuerParameter:
    steuersatz_anspar: float = 0.42
    steuersatz_alter: float = 0.35
    soli_auf_est: bool = False
    kirchensteuer_satz: float = 0.0
    abgeltungssteuer: float = 0.26375
    teilfreistellung_depot: float = 0.30
    teilfreistellung_schicht3: float = 0.15
    halbeinkuenfte_faktor: float = 0.50
    sparer_pauschbetrag_pa: float = 1000.0
    steuererstattung_monat: int = 7
    progressiver_est_tarif: bool = True
    sonstiges_einkommen_alter_real: float = 24000.0
    steuerreform_aktiv: bool = False
    steuerreform_ab_jahr: int = 15
    steuerreform_abg_neu: float = 0.30
    steuerreform_est_zuschlag: float = 0.02

    @property
    def zuschlag_faktor(self) -> float:
        return 1.0 + (0.055 if self.soli_auf_est else 0.0) + self.kirchensteuer_satz

    @property
    def eff_est_anspar(self) -> float:
        return min(0.55, self.steuersatz_anspar * self.zuschlag_faktor)

    @property
    def eff_est_alter_flach(self) -> float:
        return min(0.55, self.steuersatz_alter * self.zuschlag_faktor)


@dataclass(frozen=True)
class ProduktKosten:
    ter_pa: float = 0.0020
    av_depotgebuehr_pa: float = 0.0030
    etf_depotgebuehr_pa: float = 0.0000
    etf_ordergebuehr_quote: float = 0.0000
    s3_netto_gamma_pa: float = 0.0020
    s3_netto_stueckkosten_pa: float = 36.0
    s3_netto_rentenfaktor_10k: float = 26.5
    # HARF22 Bruttopolice (HDI CleverInvest Privatrente – Hauptversicherung)
    s3_brutto_alpha_quote: float = 0.025
    s3_brutto_alpha_monate: int = 60
    s3_brutto_alpha_auf_dynamik: bool = True
    s3_brutto_beta_quote: float = 0.110
    s3_brutto_stueckkosten_pa: float = 0.0
    s3_brutto_gamma_pa: float = 0.00156
    s3_brutto_gamma_auszahl_pa: float = 0.0000
    s3_brutto_auszahlkosten_quote: float = 0.015
    s3_brutto_ter_override_aktiv: bool = False
    s3_brutto_ter_pa: float = 0.0004
    s3_brutto_rentenfaktor_10k: float = 21.0
    av_rentenfaktor_10k: float = 25.0


@dataclass(frozen=True)
class AuszahlungsOptionen:
    modus: str = "entnahmeplan"  # "entnahmeplan", "leibrente", "kombi"
    kombi_verrentung_alter: int = 75
    leibrente_dynamik_pa: float = 0.015
    rentengarantiezeit_jahre: int = 10
    altersanpassung_rf_aktiv: bool = True
    verrentungsquote: float = 1.00  # 0.0..1.0 (Anteil des verrentbaren Guthabens, der verrentet wird)


def ertragsanteil_fuer_alter(alter: int) -> float:
    """Gesetzlicher Ertragsanteil nach § 22 Nr. 1 S. 3 Buchst. a bb EStG."""
    if alter <= 55:
        return 0.26
    if alter >= 97:
        return 0.01
    return ERTRAGSANTEIL_TABELLE.get(int(alter), 0.17)


def _sterbewahrscheinlichkeit_jahr(alter: int) -> float:
    """
    Realistische jaehrliche Unisex-Sterbewahrscheinlichkeit q_x (Gompertz-Makeham-Approximation,
    angelehnt an Destatis/DAV-Kohortensterbetafel fuer heutige Berufseinsteiger ~Jahrgang 2000:
    bedingte Restlebenserwartung ab Alter 67 ca. 22-23 Jahre, Median-Sterbealter ~89-90).
    """
    x = float(alter)
    if x >= 112.0:
        return 1.0
    mu = 0.00025 + 0.0000185 * float(np.exp(0.0955 * x))
    return float(min(1.0, max(0.0, 1.0 - np.exp(-mu))))


def berechne_ueberlebenskurve(start_alter: int, end_alter: int = 112) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """
    Liefert (alter_arr, surv_prob, death_prob) bedingt darauf, dass `start_alter` erreicht wurde:
    - surv_prob[k]: Wahrscheinlichkeit, mindestens Alter start_alter + k zu erreichen (S(0) = 1.0)
    - death_prob[k]: Wahrscheinlichkeit, im Altersjahr [start_alter + k, start_alter + k + 1) zu versterben
    """
    n = max(1, int(end_alter) - int(start_alter) + 1)
    alter_arr = np.arange(int(start_alter), int(start_alter) + n, dtype=int)
    surv = np.zeros(n, dtype=float)
    death = np.zeros(n, dtype=float)
    s_cur = 1.0
    for k, a in enumerate(alter_arr):
        surv[k] = s_cur
        q = 1.0 if k == n - 1 else _sterbewahrscheinlichkeit_jahr(int(a))
        death[k] = s_cur * q
        s_cur = max(0.0, s_cur * (1.0 - q))
    return alter_arr, surv, death


def berechne_leibrenten_barwertfaktor(alter: int, rechnungszins_pa: float = 0.020) -> float:
    """Versicherungsmathematischer Barwertfaktor a_x (vorschuessige Jahresrente 1 Euro lebenslang)."""
    alter_arr, surv, _ = berechne_ueberlebenskurve(int(alter), end_alter=112)
    k = np.arange(len(alter_arr), dtype=float)
    diskont = (1.0 + rechnungszins_pa) ** (-k)
    return float(np.sum(surv * diskont))


def skaliere_rentenfaktor_nach_alter(
    rf_basis: float, basis_alter: int, ziel_alter: int, aktiv: bool = True
) -> float:
    """
    Passt den Rentenfaktor bei aufgeschobener Verrentung (z. B. Kombi ab Alter 75 statt 67)
    versicherungsmathematisch ueber das Verhaeltnis der Leibrenten-Barwertfaktoren an.
    """
    if (not aktiv) or ziel_alter <= basis_alter or rf_basis <= 0.0:
        return float(rf_basis)
    a_base = berechne_leibrenten_barwertfaktor(basis_alter)
    a_ziel = max(1.5, berechne_leibrenten_barwertfaktor(ziel_alter))
    faktor = float(np.clip(a_base / a_ziel, 1.0, 2.35))
    return float(rf_basis * faktor)


def beschreibe_auszahlungsmodus(auszahlung: AuszahlungsOptionen, renten_alter: int) -> str:
    vq_pct = int(round(float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0)) * 100.0))
    vq_txt = "100 % Vollverrentung" if vq_pct >= 100 else f"{vq_pct} % Teil-Verrentung / {100 - vq_pct} % investierter Rest"
    if auszahlung.modus == "leibrente":
        return (
            f"Lebenslange Leibrente ab Alter {renten_alter} ({vq_txt}, "
            f"Dynamik {_fmt_pct(auszahlung.leibrente_dynamik_pa, 1)} p.a., "
            f"Garantiezeit {auszahlung.rentengarantiezeit_jahre} J.; freies ETF-Depot bleibt im Entnahmeplan)."
        )
    if auszahlung.modus == "kombi":
        v_alt = max(renten_alter + 1, int(auszahlung.kombi_verrentung_alter))
        return (
            f"Kombi-Strategie: Entnahmeplan bis Alter {v_alt}, danach {vq_txt} "
            f"(Ertragsanteil {_fmt_pct(ertragsanteil_fuer_alter(v_alt), 0)}, Dynamik {_fmt_pct(auszahlung.leibrente_dynamik_pa, 1)} p.a.)."
        )
    return "Flexibler Entnahmeplan (Kapital bleibt vollständig investiert und vererbbar)."


# =============================================================================
# 2. STEUER-HILFSFUNKTIONEN (§ 32a EStG) & DYNAMISCHE MAKRO-ZYKLEN
# =============================================================================

def est_tarif_real(zve_real: float) -> float:
    """Progressiver deutscher Einkommensteuertarif in heutiger Kaufkraft (angelehnt an § 32a EStG 2026)."""
    if zve_real <= 12348.0:
        return 0.0
    if zve_real <= 17799.0:
        y = (zve_real - 12348.0) / 10000.0
        return (917.26 * y + 1400.0) * y
    t_17 = (917.26 * 0.5451 + 1400.0) * 0.5451
    if zve_real <= 69878.0:
        z = (zve_real - 17799.0) / 10000.0
        return (172.81 * z + 2400.0) * z + t_17
    t_69 = (172.81 * 5.2079 + 2400.0) * 5.2079 + t_17
    if zve_real <= 277825.0:
        return 0.42 * (zve_real - 69878.0) + t_69
    t_277 = 0.42 * (277825.0 - 69878.0) + t_69
    return 0.45 * (zve_real - 277825.0) + t_277


def berechne_eff_est_satz_alter(
    steuer: SteuerParameter,
    zusatz_stpfl_jahr_real: float,
    reform_aktiv_jetzt: bool = False,
) -> float:
    zuschlag_reform = steuer.steuerreform_est_zuschlag if (steuer.steuerreform_aktiv and reform_aktiv_jetzt) else 0.0
    if not steuer.progressiver_est_tarif:
        return min(0.55, steuer.eff_est_alter_flach + zuschlag_reform)

    basis = max(0.0, steuer.sonstiges_einkommen_alter_real)
    delta = max(100.0, zusatz_stpfl_jahr_real)
    dt = est_tarif_real(basis + delta) - est_tarif_real(basis)
    eff = (dt / delta) * steuer.zuschlag_faktor + zuschlag_reform
    return min(0.55, max(0.0, eff))


def baue_makro_zeitreihen(
    n_total_m: int,
    years: np.ndarray,
    makro: MakroParameter,
    tagesgeld_zins_pa: float,
    seed: int = 101,
    m_preise: Optional[np.ndarray] = None,
    makro_aktien_kopplung: bool = False,
) -> Tuple[np.ndarray, np.ndarray, Dict[int, float], np.ndarray]:
    jahre_arr = np.arange(n_total_m + 1, dtype=float) / 12.0
    unique_years = sorted(set(int(y) for y in years))

    if not makro.dynamische_makro_zyklen:
        infl_arr = (1.0 + makro.inflation_pa) ** jahre_arr
        m_tg = (1.0 + tagesgeld_zins_pa) ** (1.0 / 12.0) - 1.0
        m_tg_zins_arr = np.full(n_total_m, m_tg, dtype=float)
        vap_basis_by_year = {y: makro.basiszins_vorabpauschale_pa for y in unique_years}
        div_adj_arr = np.ones(n_total_m + 1, dtype=float)
        return infl_arr, m_tg_zins_arr, vap_basis_by_year, div_adj_arr

    rng = np.random.default_rng(seed)
    n_yrs = len(unique_years)
    infl_y = np.zeros(n_yrs, dtype=float)
    tg_y = np.zeros(n_yrs, dtype=float)
    vap_y = np.zeros(n_yrs, dtype=float)
    div_delta_y = np.zeros(n_yrs, dtype=float)

    # Optionale Kopplung an tatsaechliche jaehrliche Aktienrenditen (Stagflations- & Zinszyklus-Realismus)
    eq_z_by_idx = np.zeros(n_yrs, dtype=float)
    if makro_aktien_kopplung and m_preise is not None and len(m_preise) == n_total_m + 1:
        y_first: Dict[int, float] = {}
        y_last: Dict[int, float] = {}
        for idx_m in range(n_total_m + 1):
            yy = int(years[idx_m])
            if yy not in y_first:
                y_first[yy] = float(m_preise[idx_m])
            y_last[yy] = float(m_preise[idx_m])
        eq_rets = np.array([
            np.log(max(1e-6, y_last[y]) / max(1e-6, y_first[y])) for y in unique_years
        ], dtype=float)
        if float(np.std(eq_rets)) > 0.02:
            eq_z_by_idx = np.clip((eq_rets - float(np.mean(eq_rets))) / max(0.08, float(np.std(eq_rets))), -2.5, 2.5)

    real_spread = tagesgeld_zins_pa - makro.inflation_pa
    cur_inf = makro.inflation_pa
    cur_tg = tagesgeld_zins_pa

    for idx in range(n_yrs):
        z_eq = float(eq_z_by_idx[idx])
        # Schwache Boersenjahre erhoehen moderat das Inflations-/Stagflationsrisiko (rho ~ -0,25)
        shock_inf = rng.normal(0.0, 0.0105) - 0.0038 * z_eq
        cur_inf = float(np.clip(0.72 * cur_inf + 0.28 * makro.inflation_pa + shock_inf, 0.00, 0.080))
        infl_y[idx] = cur_inf

        # Notenbank-Reaktion: Inflation treibt Zins, tiefe Aktien-Rezession daempft Zins leicht
        rezession_impuls = 0.0035 * min(0.0, z_eq + 0.6)
        ziel_tg = cur_inf + real_spread + rezession_impuls
        shock_tg = rng.normal(0.0, 0.0058)
        cur_tg = float(np.clip(0.68 * cur_tg + 0.32 * ziel_tg + shock_tg, 0.00, 0.085))
        tg_y[idx] = cur_tg

        vap_y[idx] = float(np.clip(makro.basiszins_vorabpauschale_pa + 0.80 * (cur_tg - tagesgeld_zins_pa), 0.00, 0.065))
        # Dividendenrendite reagiert leicht prozyklisch mit verzoegerten Kuerzungen in Krisen
        div_delta_y[idx] = float(np.clip(rng.normal(0.0, 0.0028) + 0.0012 * z_eq, -0.007, 0.006))

    y_to_idx = {y: idx for idx, y in enumerate(unique_years)}
    infl_arr = np.empty(n_total_m + 1, dtype=float)
    infl_arr[0] = 1.0
    m_tg_zins_arr = np.empty(n_total_m, dtype=float)
    div_adj_arr = np.empty(n_total_m + 1, dtype=float)
    div_adj_arr[0] = 1.0

    for i in range(n_total_m):
        yi = y_to_idx[int(years[i])]
        infl_arr[i + 1] = infl_arr[i] * ((1.0 + infl_y[yi]) ** (1.0 / 12.0))
        m_tg_zins_arr[i] = (1.0 + tg_y[yi]) ** (1.0 / 12.0) - 1.0
        div_adj_arr[i + 1] = div_adj_arr[i] * ((1.0 + div_delta_y[yi]) ** (1.0 / 12.0))

    vap_basis_by_year = {y: float(vap_y[y_to_idx[y]]) for y in unique_years}
    return infl_arr, m_tg_zins_arr, vap_basis_by_year, div_adj_arr


# =============================================================================
# 3. DATENLADEN (URSPRUNGSEXCEL ODER UPLOAD)
# =============================================================================

def lade_historische_kurse(
    quelle: Any,
    dateiname_hint: str = "msci_world_timeseries.xlsx",
    sheet_name: str | int = "Tabelle1",
    skalierungsfaktor: float = 1e6,
    dividendenrendite_pa: float = 0.020,
    bereinige_ausreisser: bool = True,
) -> Tuple[pd.Series, List[str], Dict[str, object]]:
    if isinstance(quelle, (str, Path)):
        pfad = Path(quelle)
        if not pfad.exists():
            raise FileNotFoundError(f"Datei nicht gefunden: {pfad}")
        suffix = pfad.suffix.lower()
        if suffix in {".xlsx", ".xls"}:
            xls = pd.ExcelFile(pfad)
            blatt = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
            df = pd.read_excel(pfad, sheet_name=blatt)
        else:
            blatt = "CSV"
            df = pd.read_csv(pfad)
    else:
        suffix = Path(dateiname_hint).suffix.lower()
        if suffix in {".xlsx", ".xls"}:
            xls = pd.ExcelFile(quelle)
            blatt = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
            df = pd.read_excel(xls, sheet_name=blatt)
        else:
            blatt = "CSV"
            df = pd.read_csv(quelle)

    df.columns = [str(c).strip() for c in df.columns]
    datum_col = "Date" if "Date" in df.columns else df.columns[0]
    kurs_col = "Open" if "Open" in df.columns else df.columns[1]

    df[datum_col] = pd.to_datetime(df[datum_col])
    raw_rows = len(df)
    nan_rows = int(df[kurs_col].isna().sum())

    df = df.dropna(subset=[datum_col, kurs_col]).sort_values(datum_col).drop_duplicates(datum_col)
    raw = df.set_index(datum_col)[kurs_col].astype(float)
    if skalierungsfaktor and skalierungsfaktor != 1.0:
        raw = raw / skalierungsfaktor

    bereinigte_tage: List[str] = []
    ist_taeglich = len(raw) > 10 and raw.index.to_series().diff().median() <= pd.Timedelta(days=5)
    if bereinige_ausreisser and ist_taeglich:
        ret = raw.pct_change()
        ret_next = ret.shift(-1)
        mask = (
            (ret.abs() > 0.11)
            & (ret_next.abs() > 0.11)
            & (ret * ret_next < 0)
            & ((ret + ret_next).abs() < 0.04)
        )
        bereinigte_tage = [str(d.date()) for d in raw.index[mask]]
        raw = raw.copy()
        raw.loc[mask] = np.nan
        raw = raw.interpolate(method="time")

    voller_index = pd.date_range(raw.index.min(), raw.index.max(), freq="D")
    serie = raw.reindex(voller_index).ffill().bfill()

    yrs_tot = (serie.index[-1] - serie.index[0]).days / 365.25
    cagr_kurs = (serie.iloc[-1] / serie.iloc[0]) ** (1.0 / yrs_tot) - 1.0

    if dividendenrendite_pa > 0.0:
        jahre = (serie.index - serie.index[0]).days.to_numpy(dtype=float) / 365.25
        serie = serie * ((1.0 + dividendenrendite_pa) ** jahre)

    kurse_m = serie.loc[serie.index.day == 1].sort_index()
    cagr_gesamt = (kurse_m.iloc[-1] / kurse_m.iloc[0]) ** (1.0 / yrs_tot) - 1.0

    meta = {
        "blatt": blatt,
        "zeilen_roh": raw_rows,
        "nan_rows": nan_rows,
        "min_datum": str(kurse_m.index.min().date()),
        "max_datum": str(kurse_m.index.max().date()),
        "monate": len(kurse_m),
        "jahre_verfuegbar": int(len(kurse_m) // 12),
        "cagr_kurs_pct": cagr_kurs * 100.0,
        "cagr_pct": cagr_gesamt * 100.0,
    }
    return kurse_m, bereinigte_tage, meta


# =============================================================================
# 4. GLEITPFAD, KONTO-KLASSEN & SIMULATIONSMOTOR
# =============================================================================

def baue_aktienquoten_zeitplan(
    n_anspar_monate: int,
    n_entnahme_monate: int,
    allokation: PortfolioAllokation,
    gleitpfad_erlaubt: bool = True,
) -> Tuple[np.ndarray, Dict[int, float]]:
    n_total = n_anspar_monate + n_entnahme_monate
    w_ein = allokation.aktienquote_einzahl
    w_aus = allokation.aktienquote_auszahl

    w_monat = np.full(n_total, w_ein, dtype=float)
    schritt_map: Dict[int, float] = {}

    if abs(w_ein - w_aus) < 1e-9:
        w_monat[n_anspar_monate:] = w_aus
        return w_monat, schritt_map

    u_monate = min(n_anspar_monate, max(0, int(allokation.umschichtung_jahre_vor_rente) * 12))
    if (not gleitpfad_erlaubt) or u_monate == 0:
        w_monat[n_anspar_monate:] = w_aus
        schritt_map[n_anspar_monate] = w_aus
        return w_monat, schritt_map

    k_eff = min(max(1, int(allokation.umschichtung_schritte)), u_monate)
    start_u = n_anspar_monate - u_monate

    for j in range(k_eff):
        m_idx = start_u + int(round(j * u_monate / k_eff))
        m_idx = min(n_anspar_monate, max(0, m_idx))
        ziel_q = w_ein + ((j + 1) / k_eff) * (w_aus - w_ein)
        w_monat[m_idx:] = ziel_q
        schritt_map[m_idx] = ziel_q

    w_monat[n_anspar_monate:] = w_aus
    return w_monat, schritt_map


def beschreibe_umschichtungsplan(allokation: PortfolioAllokation) -> str:
    w_ein = allokation.aktienquote_einzahl * 100.0
    w_aus = allokation.aktienquote_auszahl * 100.0
    if abs(w_ein - w_aus) < 0.01:
        return f"Konstant {w_ein:.0f} Prozent MSCI World / {100 - w_ein:.0f} Prozent Tagesgeld (keine Umschichtung)."
    u = int(allokation.umschichtung_jahre_vor_rente)
    k = int(allokation.umschichtung_schritte)
    if u == 0:
        return f"Einmalige Umschichtung zu Rentenbeginn: {w_ein:.0f} Prozent → {w_aus:.0f} Prozent MSCI World."
    k_eff = min(max(1, k), u * 12)
    stufen = [w_ein + (j / k_eff) * (w_aus - w_ein) for j in range(k_eff + 1)]
    if len(stufen) <= 7:
        pfad_txt = " → ".join(f"{q:.0f} %" for q in stufen)
    else:
        pfad_txt = f"{stufen[0]:.0f} % → {stufen[1]:.1f} % → ... → {stufen[-2]:.1f} % → {stufen[-1]:.0f} %"
    abstand_m = (u * 12) / k_eff
    return f"Startet {u} Jahre vor Rentenbeginn in {k_eff} Schritten (alle {abstand_m:.1f} Monate): {pfad_txt} MSCI World.".replace(".", ",")


class FastFifoEtfKonto:
    __slots__ = (
        "steuer", "tranchen", "rest_pauschbetrag",
        "sum_anteile", "sum_kosten_vap", "max_basis_vap",
        "tagesgeld_bestand", "kum_vap_steuer", "kum_zins_steuer",
        "kum_umschichtung_steuer", "kum_verkauf_steuer",
    )

    def __init__(self, steuer: SteuerParameter):
        self.steuer = steuer
        self.tranchen: Deque[list] = deque()
        self.rest_pauschbetrag = steuer.sparer_pauschbetrag_pa
        self.sum_anteile = 0.0
        self.sum_kosten_vap = 0.0
        self.max_basis_vap = 0.0
        self.tagesgeld_bestand = 0.0
        self.kum_vap_steuer = 0.0
        self.kum_zins_steuer = 0.0
        self.kum_umschichtung_steuer = 0.0
        self.kum_verkauf_steuer = 0.0

    def reset_jahres_pauschbetrag(self) -> None:
        self.rest_pauschbetrag = self.steuer.sparer_pauschbetrag_pa

    def verzinse_tagesgeld(self, monats_zins: float, abg_satz: float) -> float:
        if self.tagesgeld_bestand <= 1e-12 or monats_zins <= 0.0:
            return 0.0
        brutto_zins = self.tagesgeld_bestand * monats_zins
        genutzt = min(self.rest_pauschbetrag, brutto_zins)
        self.rest_pauschbetrag -= genutzt
        steuer = max(0.0, brutto_zins - genutzt) * abg_satz
        self.tagesgeld_bestand += (brutto_zins - steuer)
        self.kum_zins_steuer += steuer
        return steuer

    def kaufe_etf(self, year: int, month: int, betrag_netto: float, nav_kurs: float) -> None:
        if betrag_netto <= 0.0 or nav_kurs <= 0.0:
            return
        a = betrag_netto / nav_kurs
        self.tranchen.append([year, month, a, nav_kurs])
        self.sum_anteile += a
        self.sum_kosten_vap += betrag_netto
        if nav_kurs > self.max_basis_vap:
            self.max_basis_vap = nav_kurs

    def zahle_tagesgeld_ein(self, betrag: float) -> None:
        if betrag > 0.0:
            self.tagesgeld_bestand += betrag

    def kaufe_portfolio(
        self, year: int, month: int, betrag: float, nav_kurs: float,
        ziel_aktienquote: float, order_keep: float, cashflow_rebalancing: bool = True
    ) -> float:
        if betrag <= 0.0:
            return 0.0
        gesamt_neu = self.brutto_wert(nav_kurs) + betrag
        if cashflow_rebalancing and gesamt_neu > 1e-6 and 0.0 < ziel_aktienquote < 1.0:
            etf_ist = self.etf_brutto_wert(nav_kurs)
            etf_ziel = gesamt_neu * ziel_aktienquote
            etf_brutto = min(betrag, max(0.0, etf_ziel - etf_ist))
        else:
            etf_brutto = betrag * ziel_aktienquote
        tg_betrag = betrag - etf_brutto
        etf_netto = etf_brutto * order_keep
        self.kaufe_etf(year, month, etf_netto, nav_kurs)
        self.zahle_tagesgeld_ein(tg_betrag)
        return etf_brutto - etf_netto

    def etf_brutto_wert(self, nav_kurs: float) -> float:
        return self.sum_anteile * nav_kurs

    def brutto_wert(self, nav_kurs: float) -> float:
        return self.sum_anteile * nav_kurs + self.tagesgeld_bestand

    def etf_netto_liq(self, nav_kurs: float, abg_satz: float, nutze_pauschbetrag: bool = False) -> float:
        if self.sum_anteile <= 1e-12:
            return 0.0
        brutto = self.sum_anteile * nav_kurs
        tfs_rest = 1.0 - self.steuer.teilfreistellung_depot
        if nav_kurs >= self.max_basis_vap:
            stpfl = (brutto - self.sum_kosten_vap) * tfs_rest
        else:
            stpfl = 0.0
            for t in self.tranchen:
                diff = nav_kurs - t[3]
                if diff > 0.0:
                    stpfl += t[2] * diff * tfs_rest
        if nutze_pauschbetrag:
            stpfl = max(0.0, stpfl - self.rest_pauschbetrag)
        return max(0.0, brutto - stpfl * abg_satz)

    def netto_liquidationswert(self, nav_kurs: float, abg_satz: float, nutze_pauschbetrag: bool = False) -> float:
        return self.etf_netto_liq(nav_kurs, abg_satz, nutze_pauschbetrag) + self.tagesgeld_bestand

    def buche_vorabpauschale(
        self, vorjahr: int, nav_anfang: float, nav_ende: float, nav_aktuell: float, basiszins_pa: float, abg_satz: float
    ) -> float:
        if self.sum_anteile <= 1e-12 or basiszins_pa <= 0.0 or nav_ende <= 0.0:
            return 0.0
        tfs_rest = 1.0 - self.steuer.teilfreistellung_depot
        gesamt_vap_brutto = 0.0
        old_zuwachs = nav_ende - nav_anfang
        old_vap = min(0.7 * basiszins_pa * nav_anfang, old_zuwachs) if old_zuwachs > 0.0 else 0.0

        for t in self.tranchen:
            ty = t[0]
            if ty > vorjahr:
                continue
            if ty < vorjahr:
                vap_je_a = old_vap
            else:
                monatsfaktor = (13 - t[1]) / 12.0
                start_k = t[3]
                zuwachs = nav_ende - start_k
                vap_je_a = min(0.7 * basiszins_pa * start_k * monatsfaktor, zuwachs) if zuwachs > 0.0 else 0.0
            if vap_je_a > 0.0:
                a = t[2]
                gesamt_vap_brutto += a * vap_je_a
                t[3] += vap_je_a
                self.sum_kosten_vap += a * vap_je_a
                if t[3] > self.max_basis_vap:
                    self.max_basis_vap = t[3]

        if gesamt_vap_brutto <= 0.0:
            return 0.0

        vap_tfs = gesamt_vap_brutto * tfs_rest
        genutzt = min(self.rest_pauschbetrag, vap_tfs)
        self.rest_pauschbetrag -= genutzt
        vap_steuer = max(0.0, vap_tfs - genutzt) * abg_satz

        if vap_steuer > 0.0:
            if self.tagesgeld_bestand >= vap_steuer:
                self.tagesgeld_bestand -= vap_steuer
                self.kum_vap_steuer += vap_steuer
                return vap_steuer
            aus_tg = self.tagesgeld_bestand
            self.tagesgeld_bestand = 0.0
            rest_steuer = vap_steuer - aus_tg
            bezahlt, extra_tax = self.verkaufe_fifo_netto(rest_steuer, nav_aktuell, abg_satz)
            self.kum_vap_steuer += aus_tg + bezahlt
            return aus_tg + bezahlt + extra_tax
        return 0.0

    def verkaufe_fifo_brutto(self, ziel_brutto: float, nav_kurs: float, abg_satz: float) -> Tuple[float, float]:
        if ziel_brutto <= 0.0 or self.sum_anteile <= 1e-12 or nav_kurs <= 0.0:
            return 0.0, 0.0
        tfs_rest = 1.0 - self.steuer.teilfreistellung_depot
        brutto_verkauft = 0.0
        steuer_sum = 0.0

        while self.tranchen and (ziel_brutto - brutto_verkauft) > 1e-8:
            t = self.tranchen[0]
            a = t[2]
            if a <= 1e-12:
                self.tranchen.popleft()
                continue
            rest_b = ziel_brutto - brutto_verkauft
            tranche_b = a * nav_kurs
            verk_a = a if tranche_b <= rest_b else (rest_b / nav_kurs)
            basis = t[3]
            gewinn_je_a = nav_kurs - basis if nav_kurs > basis else 0.0
            stpfl = verk_a * gewinn_je_a * tfs_rest

            if stpfl > 0.0 and self.rest_pauschbetrag > 1e-9:
                frei = min(self.rest_pauschbetrag, stpfl)
                self.rest_pauschbetrag -= frei
                stpfl -= frei

            tax = stpfl * abg_satz
            t[2] -= verk_a
            self.sum_anteile -= verk_a
            self.sum_kosten_vap -= verk_a * basis
            brutto_verkauft += verk_a * nav_kurs
            steuer_sum += tax
            if t[2] <= 1e-12:
                self.tranchen.popleft()

        if not self.tranchen:
            self.sum_anteile = 0.0
            self.sum_kosten_vap = 0.0
            self.max_basis_vap = 0.0
        return brutto_verkauft - steuer_sum, steuer_sum

    def verkaufe_fifo_netto(self, ziel_netto: float, nav_kurs: float, abg_satz: float) -> Tuple[float, float]:
        if ziel_netto <= 0.0 or self.sum_anteile <= 1e-12 or nav_kurs <= 0.0:
            return 0.0, 0.0
        tfs_rest = 1.0 - self.steuer.teilfreistellung_depot
        erhalten = 0.0
        steuer_sum = 0.0

        while self.tranchen and (ziel_netto - erhalten) > 1e-8:
            t = self.tranchen[0]
            a = t[2]
            if a <= 1e-12:
                self.tranchen.popleft()
                continue
            rest = ziel_netto - erhalten
            basis = t[3]
            gewinn_je_a = nav_kurs - basis if nav_kurs > basis else 0.0
            stpfl_je_a = gewinn_je_a * tfs_rest

            if stpfl_je_a > 0.0 and self.rest_pauschbetrag > 1e-9:
                max_a = min(a, self.rest_pauschbetrag / stpfl_je_a)
                max_erl = max_a * nav_kurs
                if max_erl >= rest:
                    verk = rest / nav_kurs
                    t[2] -= verk
                    self.sum_anteile -= verk
                    self.sum_kosten_vap -= verk * basis
                    self.rest_pauschbetrag -= verk * stpfl_je_a
                    erhalten += rest
                    if t[2] <= 1e-12:
                        self.tranchen.popleft()
                    break
                t[2] -= max_a
                self.sum_anteile -= max_a
                self.sum_kosten_vap -= max_a * basis
                self.rest_pauschbetrag = max(0.0, self.rest_pauschbetrag - max_a * stpfl_je_a)
                erhalten += max_erl
                if t[2] <= 1e-12:
                    self.tranchen.popleft()
                continue

            steuer_je_a = stpfl_je_a * abg_satz
            netto_je_a = nav_kurs - steuer_je_a
            max_netto = a * netto_je_a
            if max_netto >= rest:
                verk = rest / netto_je_a
                t[2] -= verk
                self.sum_anteile -= verk
                self.sum_kosten_vap -= verk * basis
                erhalten += rest
                steuer_sum += verk * steuer_je_a
                if t[2] <= 1e-12:
                    self.tranchen.popleft()
                break
            self.sum_anteile -= a
            self.sum_kosten_vap -= a * basis
            erhalten += max_netto
            steuer_sum += a * steuer_je_a
            self.tranchen.popleft()

        if not self.tranchen:
            self.sum_anteile = 0.0
            self.sum_kosten_vap = 0.0
            self.max_basis_vap = 0.0
        self.kum_verkauf_steuer += steuer_sum
        return erhalten, steuer_sum

    def rebalance_auf_zielquote(
        self, year: int, month: int, nav_kurs: float, ziel_aktienquote: float,
        order_keep: float, abg_satz: float, schwelle: float = 0.005
    ) -> float:
        gesamt = self.brutto_wert(nav_kurs)
        if gesamt <= 1e-6:
            return 0.0
        etf_w = self.etf_brutto_wert(nav_kurs)
        ist_q = etf_w / gesamt
        if abs(ist_q - ziel_aktienquote) <= schwelle:
            return 0.0

        if ist_q > ziel_aktienquote:
            ziel_etf = gesamt * ziel_aktienquote
            verkauf_brutto = max(0.0, etf_w - ziel_etf)
            netto_erl, tax = self.verkaufe_fifo_brutto(verkauf_brutto, nav_kurs, abg_satz)
            self.tagesgeld_bestand += netto_erl
            self.kum_umschichtung_steuer += tax
            return tax
        else:
            ziel_tg = gesamt * (1.0 - ziel_aktienquote)
            umschichten = min(self.tagesgeld_bestand, max(0.0, self.tagesgeld_bestand - ziel_tg))
            if umschichten > 0.0:
                self.tagesgeld_bestand -= umschichten
                self.kaufe_etf(year, month, umschichten * order_keep, nav_kurs)
            return 0.0

    def entnehme_portfolio_netto(
        self, ziel_netto: float, nav_kurs: float, ziel_aktienquote: float, abg_satz: float
    ) -> Tuple[float, float]:
        if ziel_netto <= 0.0:
            return 0.0, 0.0
        etf_n = self.etf_netto_liq(nav_kurs, abg_satz, nutze_pauschbetrag=True)
        tg_n = self.tagesgeld_bestand
        avail = etf_n + tg_n
        if avail <= 1e-6:
            return 0.0, 0.0

        eff_z = min(ziel_netto, avail)
        etf_b = self.etf_brutto_wert(nav_kurs)
        gesamt_b = etf_b + tg_n
        ziel_etf_nach = max(0.0, (gesamt_b - eff_z) * ziel_aktienquote)
        ziel_tg_nach = max(0.0, (gesamt_b - eff_z) * (1.0 - ziel_aktienquote))

        bedarf_aus_tg = max(0.0, tg_n - ziel_tg_nach)
        bedarf_aus_etf = max(0.0, etf_b - ziel_etf_nach)

        if bedarf_aus_tg + bedarf_aus_etf <= 1e-6:
            aus_tg = min(tg_n, eff_z * (1.0 - ziel_aktienquote))
        else:
            aus_tg = min(tg_n, eff_z * (bedarf_aus_tg / (bedarf_aus_tg + bedarf_aus_etf)))

        self.tagesgeld_bestand -= aus_tg
        rest_aus_etf = eff_z - aus_tg
        got_etf, tax_etf = self.verkaufe_fifo_netto(rest_aus_etf, nav_kurs, abg_satz)
        got_tot = aus_tg + got_etf

        if (eff_z - got_tot) > 1e-6 and self.tagesgeld_bestand > 1e-6:
            nachschub = min(self.tagesgeld_bestand, eff_z - got_tot)
            self.tagesgeld_bestand -= nachschub
            got_tot += nachschub

        return got_tot, tax_etf


class FastMantelKonto:
    __slots__ = ("bucket_typ", "steuer", "regel_12_62", "anteile", "kostenbasis")

    def __init__(self, bucket_typ: str, steuer: SteuerParameter, regel_12_62: bool = True):
        self.bucket_typ = bucket_typ
        self.steuer = steuer
        self.regel_12_62 = regel_12_62
        self.anteile = 0.0
        self.kostenbasis = 0.0

    def kaufe(self, netto_anlage: float, eigen_brutto: float, nav_kurs: float) -> None:
        if netto_anlage > 0.0 and nav_kurs > 0.0:
            self.anteile += netto_anlage / nav_kurs
        if eigen_brutto > 0.0:
            self.kostenbasis += eigen_brutto

    def ziehe_gebuehr_ab(self, betrag: float, nav_kurs: float) -> float:
        if betrag <= 0.0 or nav_kurs <= 0.0 or self.anteile <= 0.0:
            return 0.0
        wert = self.anteile * nav_kurs
        abz = betrag if betrag < wert else wert
        self.anteile -= abz / nav_kurs
        return abz

    def brutto_wert(self, nav_kurs: float) -> float:
        return self.anteile * nav_kurs

    def stpfl_anteil_quote(self, nav_kurs: float) -> float:
        wert = self.anteile * nav_kurs
        if wert <= 0.0:
            return 0.0
        if self.bucket_typ == "av_gefoerdert":
            return 1.0
        gq = 1.0 - self.kostenbasis / wert
        if gq <= 0.0:
            return 0.0
        if self.bucket_typ == "av_ungefoerdert":
            return gq * (self.steuer.halbeinkuenfte_faktor if self.regel_12_62 else 1.0)
        return gq * (1.0 - self.steuer.teilfreistellung_schicht3) * (self.steuer.halbeinkuenfte_faktor if self.regel_12_62 else 1.0)

    def eff_steuersatz(self, nav_kurs: float, est_satz: float) -> float:
        return self.stpfl_anteil_quote(nav_kurs) * est_satz

    def netto_liquidationswert(self, nav_kurs: float, est_satz: float, auszahlkosten_quote: float = 0.0) -> float:
        c = max(0.0, min(0.5, auszahlkosten_quote))
        return (self.anteile * nav_kurs) * (1.0 - c) * (1.0 - self.eff_steuersatz(nav_kurs, est_satz))

    def entnehme_netto(
        self, ziel_netto: float, nav_kurs: float, est_satz: float, auszahlkosten_quote: float = 0.0
    ) -> Tuple[float, float, float, float]:
        """Liefert (erhalten_netto, gezahlte_steuer, stpfl_einkommen_nom, auszahlkosten_gebuehr)."""
        wert = self.anteile * nav_kurs
        if ziel_netto <= 0.0 or wert <= 0.0:
            return 0.0, 0.0, 0.0, 0.0
        stpfl_q = self.stpfl_anteil_quote(nav_kurs)
        tau = stpfl_q * est_satz
        c = max(0.0, min(0.5, auszahlkosten_quote))
        netto_faktor = (1.0 - c) * (1.0 - tau)
        avail = wert * netto_faktor
        if avail <= ziel_netto:
            fee = wert * c
            brutto_nach_kosten = wert - fee
            tax = brutto_nach_kosten * tau
            stpfl = brutto_nach_kosten * stpfl_q
            self.anteile = 0.0
            self.kostenbasis = 0.0
            return avail, tax, stpfl, fee
        brutto_fonds = ziel_netto / netto_faktor
        frac = min(1.0, brutto_fonds / wert)
        self.anteile *= (1.0 - frac)
        self.kostenbasis *= (1.0 - frac)
        fee = brutto_fonds * c
        brutto_nach_kosten = brutto_fonds - fee
        tax = brutto_nach_kosten * tau
        stpfl = brutto_nach_kosten * stpfl_q
        return ziel_netto, tax, stpfl, fee


def _baue_mantel_mischindex(
    m_preise: np.ndarray,
    w_monat: np.ndarray,
    ter_pa: float,
    mantel_gebuehr_pa: float,
    m_tg_zins_arr: np.ndarray,
    mantel_gebuehr_auszahl_pa: Optional[float] = None,
    n_anspar_monate: Optional[int] = None,
) -> np.ndarray:
    n_total_m = len(m_preise) - 1
    m_eq_ret = (m_preise[1:] / m_preise[:-1]) * ((1.0 - ter_pa) ** (1.0 / 12.0)) - 1.0
    port_ret = w_monat * m_eq_ret + (1.0 - w_monat) * m_tg_zins_arr
    if mantel_gebuehr_auszahl_pa is None or n_anspar_monate is None:
        mantel_drag = (1.0 - mantel_gebuehr_pa) ** (1.0 / 12.0)
    else:
        drag_ein = (1.0 - mantel_gebuehr_pa) ** (1.0 / 12.0)
        drag_aus = (1.0 - mantel_gebuehr_auszahl_pa) ** (1.0 / 12.0)
        mantel_drag = np.full(n_total_m, drag_ein, dtype=float)
        if n_anspar_monate < n_total_m:
            mantel_drag[n_anspar_monate:] = drag_aus
    faktoren = np.maximum(1e-6, (1.0 + port_ret) * mantel_drag)

    nav = np.empty(n_total_m + 1, dtype=float)
    nav[0] = 100.0
    nav[1:] = 100.0 * np.cumprod(faktoren)
    return nav


def simuliere_pfad(
    m_preise: np.ndarray,
    years: np.ndarray,
    months: np.ndarray,
    n_anspar_monate: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation = PortfolioAllokation(1.0, 1.0, 0.025, 0, 1),
    strategien_filter: Optional[Sequence[str]] = None,
    record_yearly_full: bool = False,
    record_monthly_full: bool = False,
    makro_seed_offset: int = 0,
    makro_aktien_kopplung: bool = False,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
    record_monthly_cashflows: bool = False,
    record_yearly_cashflows: bool = False,
) -> Dict[str, Dict]:
    n_total_m = len(m_preise) - 1
    n_entn_m = n_total_m - n_anspar_monate
    n_total_yrs = n_total_m // 12

    jahre_arr = np.arange(n_total_m + 1, dtype=float) / 12.0
    infl_arr, m_tg_zins_arr, vap_basis_by_year, div_adj_arr = baue_makro_zeitreihen(
        n_total_m,
        years,
        makro,
        allokation.tagesgeld_zins_pa,
        seed=makro.makro_zyklus_seed + makro_seed_offset,
        m_preise=m_preise,
        makro_aktien_kopplung=makro_aktien_kopplung,
    )
    m_preise_eff = m_preise * div_adj_arr

    w_monat_standard, schritt_map_etf = baue_aktienquoten_zeitplan(
        n_anspar_monate, n_entn_m, allokation, gleitpfad_erlaubt=True
    )
    w_monat_vers, _ = baue_aktienquoten_zeitplan(
        n_anspar_monate, n_entn_m, allokation, gleitpfad_erlaubt=allokation.versicherung_ablaufmanagement
    )

    filter_set = set(strategien_filter) if strategien_filter is not None else None
    need_etf = filter_set is None or ("Hybrid (Altersvorsorgedepot und ETF)" in filter_set) or ("Freies ETF-Depot" in filter_set)
    need_av = filter_set is None or ("Hybrid (Altersvorsorgedepot und ETF)" in filter_set) or ("Altersvorsorgedepot komplett" in filter_set)
    need_s3_n = filter_set is None or ("Schicht 3 Nettopolice" in filter_set)
    need_s3_b = filter_set is None or ("HARF22 Bruttopolice" in filter_set)

    nav_etf = m_preise_eff * ((1.0 - kosten.ter_pa - kosten.etf_depotgebuehr_pa) ** jahre_arr) if need_etf else None
    nav_av = _baue_mantel_mischindex(m_preise_eff, w_monat_standard, kosten.ter_pa, kosten.av_depotgebuehr_pa, m_tg_zins_arr) if need_av else None
    nav_s3_n = _baue_mantel_mischindex(m_preise_eff, w_monat_vers, kosten.ter_pa, kosten.s3_netto_gamma_pa, m_tg_zins_arr) if need_s3_n else None
    if need_s3_b:
        ter_s3_b = kosten.s3_brutto_ter_pa if kosten.s3_brutto_ter_override_aktiv else kosten.ter_pa
        nav_s3_b = _baue_mantel_mischindex(
            m_preise_eff,
            w_monat_vers,
            ter_s3_b,
            kosten.s3_brutto_gamma_pa,
            m_tg_zins_arr,
            mantel_gebuehr_auszahl_pa=kosten.s3_brutto_gamma_auszahl_pa,
            n_anspar_monate=n_anspar_monate,
        )
    else:
        nav_s3_b = None

    etf_y_start: Dict[int, float] = {}
    etf_y_end: Dict[int, float] = {}
    if need_etf:
        for idx_m in range(n_total_m + 1):
            y = int(years[idx_m])
            if y not in etf_y_start:
                etf_y_start[y] = float(nav_etf[idx_m])
            etf_y_end[y] = float(nav_etf[idx_m])

    if makro.dynamische_makro_zyklen and abs(makro.dynamik_sparrate_pa - makro.inflation_pa) < 1e-6:
        budgets_nom = start_budget_real * infl_arr[:n_anspar_monate]
    else:
        budgets_nom = start_budget_real * ((1.0 + makro.dynamik_sparrate_pa) ** jahre_arr[:n_anspar_monate])

    if makro.dynamische_makro_zyklen and abs(makro.dynamik_entnahme_pa - makro.inflation_pa) < 1e-6:
        ziele_nom = ziel_entnahme_real * infl_arr[n_anspar_monate:n_total_m]
    else:
        ziele_nom = ziel_entnahme_real * ((1.0 + makro.dynamik_entnahme_pa) ** jahre_arr[n_anspar_monate:n_total_m])

    # Realistischer Abschlusskosten-Zeitplan fuer HARF22 (§ 4 DeckRV):
    # - Grundbeitragssumme (Startbeitrag * Laufzeit) ueber die ersten alpha_monate (z. B. 60 Monate)
    # - Bei aktivierten Dynamik-Abschlusskosten erzeugt jede Beitragserhoehung eine eigene Tranche ab Erhoehungsmonat
    brutto_alpha_sched = np.zeros(n_anspar_monate, dtype=float)
    if need_s3_b:
        alpha_monate = min(kosten.s3_brutto_alpha_monate, n_anspar_monate)
        if alpha_monate > 0 and kosten.s3_brutto_alpha_quote > 0.0 and n_anspar_monate > 0:
            init_sum = float(budgets_nom[0]) * n_anspar_monate
            brutto_alpha_sched[:alpha_monate] += (init_sum * kosten.s3_brutto_alpha_quote) / alpha_monate
            if kosten.s3_brutto_alpha_auf_dynamik:
                for idx_b in range(1, n_anspar_monate):
                    delta_b = float(budgets_nom[idx_b] - budgets_nom[idx_b - 1])
                    if delta_b > 1e-9:
                        rem_m = n_anspar_monate - idx_b
                        spread_m = min(kosten.s3_brutto_alpha_monate, rem_m)
                        if spread_m > 0:
                            brutto_alpha_sched[idx_b : idx_b + spread_m] += (delta_b * rem_m * kosten.s3_brutto_alpha_quote) / spread_m

    foerder_dyn_arr = (1.0 + makro.dynamik_foerdergrenze_pa) ** jahre_arr[:n_anspar_monate]
    foerder_lims = 150.0 * foerder_dyn_arr
    grund_zulage_maxs = 45.0 * foerder_dyn_arr
    kinder_zulage_maxs = np.zeros(n_anspar_monate, dtype=float)
    if int(makro.anzahl_kinder) > 0 and makro.kinderzulage_pa > 0.0 and int(makro.kinderzulage_dauer_jahre) > 0:
        kz_start_m = max(0, (int(makro.kinderzulage_start_jahr) - 1) * 12)
        kz_end_m = min(n_anspar_monate, kz_start_m + int(makro.kinderzulage_dauer_jahre) * 12)
        if kz_start_m < kz_end_m:
            kz_mon_basis = (int(makro.anzahl_kinder) * float(makro.kinderzulage_pa)) / 12.0
            kinder_zulage_maxs[kz_start_m:kz_end_m] = kz_mon_basis * foerder_dyn_arr[kz_start_m:kz_end_m]

    eff_est_anspar = steuer.eff_est_anspar
    ea = ertragsanteil_fuer_alter(renteneintritt_alter)
    ref_mon = steuer.steuererstattung_monat
    ord_keep = 1.0 - kosten.etf_ordergebuehr_quote
    cf_reb = allokation.cashflow_rebalancing_etf
    reform_m_idx = steuer.steuerreform_ab_jahr * 12 if steuer.steuerreform_aktiv else 10**9

    ausz_modus = auszahlung.modus
    verrentung_m_rel_plan: Optional[int] = None
    if ausz_modus == "leibrente":
        verrentung_m_rel_plan = 0
    elif ausz_modus == "kombi":
        verrentung_m_rel_plan = max(0, (int(auszahlung.kombi_verrentung_alter) - int(renteneintritt_alter)) * 12)

    configs = [
        ("Hybrid (Altersvorsorgedepot und ETF)", "hybrid", nav_av, nav_etf, kosten.av_rentenfaktor_10k, None, 0.0, 0.0, 0.0),
        ("Freies ETF-Depot", "etf", nav_etf, nav_etf, None, None, 0.0, 0.0, 0.0),
        ("Altersvorsorgedepot komplett", "av", nav_av, nav_av, kosten.av_rentenfaktor_10k, None, 0.0, 0.0, 0.0),
        ("Schicht 3 Nettopolice", "netto_s3", nav_s3_n, nav_s3_n, kosten.s3_netto_rentenfaktor_10k, None, 0.0, kosten.s3_netto_stueckkosten_pa, 0.0),
        ("HARF22 Bruttopolice", "brutto_s3", nav_s3_b, nav_s3_b, kosten.s3_brutto_rentenfaktor_10k, brutto_alpha_sched, kosten.s3_brutto_beta_quote, kosten.s3_brutto_stueckkosten_pa, kosten.s3_brutto_auszahlkosten_quote),
    ]
    if strategien_filter is not None:
        filter_set = set(strategien_filter)
        configs = [c for c in configs if c[0] in filter_set]

    out: Dict[str, Dict] = {}
    for name, mode, p1, p2, rf_10k, a_sched, b_q, stueck_pa, auszahl_q in configs:
        etf_k = FastFifoEtfKonto(steuer) if mode in ("etf", "hybrid") else None
        av_g = FastMantelKonto("av_gefoerdert", steuer) if mode in ("av", "hybrid") else None
        av_u = FastMantelKonto("av_ungefoerdert", steuer) if mode == "av" else None
        s3_k = FastMantelKonto("schicht3", steuer) if mode in ("netto_s3", "brutto_s3") else None

        pending_refund: Dict[int, float] = {}
        cum_eigen_real = 0.0
        cum_eigen_nom = 0.0
        cum_zulagen_real = 0.0
        cum_zulagen_nom = 0.0
        cum_grundzulagen_real = 0.0
        cum_grundzulagen_nom = 0.0
        cum_kinderzulagen_real = 0.0
        cum_kinderzulagen_nom = 0.0
        cum_erstattung_real = 0.0
        cum_erstattung_nom = 0.0
        cum_vap_zins_real = 0.0
        cum_vap_zins_nom = 0.0
        cum_entn_steuer_real = 0.0
        cum_entn_steuer_nom = 0.0
        cum_dir_kosten_real = 0.0
        cum_dir_kosten_nom = 0.0
        tot_entn_real = 0.0
        tot_entn_nom = 0.0
        erschoepft_monat: Optional[int] = None
        wunschrente_unterdeckt_monat: Optional[int] = None
        leibrente_real: Optional[float] = None
        leibrente_nom: Optional[float] = None
        ist_verrentet = False
        verrentet_ab_m: Optional[int] = None
        verrentung_alter_eff: Optional[int] = None
        verrentung_rf_eff: Optional[float] = None
        lr_br_g_start = 0.0
        lr_br_u_start = 0.0
        lr_br_s3_start = 0.0
        lr_ea_eff = ea
        lr_garantie_m = max(0, int(auszahlung.rentengarantiezeit_jahre) * 12)

        yr_netto_real = np.zeros(n_total_yrs + 1) if record_yearly_full else None
        yr_netto_nom = np.zeros(n_total_yrs + 1) if record_yearly_full else None

        m_brutto_real = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_netto_real = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_brutto_nom = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_netto_nom = np.zeros(n_total_m + 1) if record_monthly_full else None

        m_ausz_netto_real = np.zeros(n_entn_m) if record_monthly_cashflows else None
        m_ausz_netto_nom = np.zeros(n_entn_m) if record_monthly_cashflows else None
        m_garantie_rest_real = np.zeros(n_entn_m) if record_monthly_cashflows else None
        m_garantie_rest_nom = np.zeros(n_entn_m) if record_monthly_cashflows else None

        yr_eigen_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_eigen_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_zulage_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_zulage_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_grundzulage_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_grundzulage_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_kinderzulage_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_kinderzulage_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_erstattung_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_erstattung_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_ausz_real = np.zeros(n_total_yrs) if record_yearly_cashflows else None
        yr_ausz_nom = np.zeros(n_total_yrs) if record_yearly_cashflows else None

        def _abg_at(idx_m: int) -> float:
            return steuer.steuerreform_abg_neu if idx_m >= reform_m_idx else steuer.abgeltungssteuer

        def _gewichtete_est_stpfl_quote(idx_s: int) -> float:
            kk1, kk2 = float(p1[idx_s]), float(p2[idx_s])
            b_etf = etf_k.brutto_wert(kk2) if etf_k else 0.0
            b_avg = av_g.brutto_wert(kk1) if av_g else 0.0
            b_avu = av_u.brutto_wert(kk1) if av_u else 0.0
            b_s3 = s3_k.brutto_wert(kk1) if s3_k else 0.0
            tot_b = b_etf + b_avg + b_avu + b_s3
            if tot_b <= 1e-6:
                return 0.50
            stpfl_num = (
                (b_avg * av_g.stpfl_anteil_quote(kk1) if av_g else 0.0)
                + (b_avu * av_u.stpfl_anteil_quote(kk1) if av_u else 0.0)
                + (b_s3 * s3_k.stpfl_anteil_quote(kk1) if s3_k else 0.0)
            )
            return max(0.05, min(1.0, stpfl_num / tot_b))

        def _est_snapshot_at(idx_m: int) -> float:
            if not steuer.progressiver_est_tarif:
                return berechne_eff_est_satz_alter(steuer, 0.0, reform_aktiv_jetzt=(idx_m >= reform_m_idx))
            stpfl_jahr_real = 12.0 * ziel_entnahme_real * _gewichtete_est_stpfl_quote(idx_m)
            return berechne_eff_est_satz_alter(steuer, stpfl_jahr_real, reform_aktiv_jetzt=(idx_m >= reform_m_idx))

        def _snapshot(idx_s: int) -> Tuple[float, float]:
            kk1, kk2 = float(p1[idx_s]), float(p2[idx_s])
            abg_s = _abg_at(idx_s)
            est_s = _est_snapshot_at(idx_s)
            b_v = (
                (etf_k.brutto_wert(kk2) if etf_k else 0.0)
                + (av_g.brutto_wert(kk1) if av_g else 0.0)
                + (av_u.brutto_wert(kk1) if av_u else 0.0)
                + (s3_k.brutto_wert(kk1) if s3_k else 0.0)
            )
            n_v = (
                (etf_k.netto_liquidationswert(kk2, abg_s, False) if etf_k else 0.0)
                + (av_g.netto_liquidationswert(kk1, est_s) if av_g else 0.0)
                + (av_u.netto_liquidationswert(kk1, est_s) if av_u else 0.0)
                + (s3_k.netto_liquidationswert(kk1, est_s) if s3_k else 0.0)
            )
            return b_v, n_v

        # --- EINZAHLPHASE ---
        for i in range(n_anspar_monate):
            yr, mo = int(years[i]), int(months[i])
            k1, k2, inf = float(p1[i]), float(p2[i]), float(infl_arr[i])
            w_now = float(w_monat_standard[i])
            abg_now = _abg_at(i)

            if i > 0 and etf_k is not None and m_tg_zins_arr[i - 1] > 0.0:
                zt = etf_k.verzinse_tagesgeld(float(m_tg_zins_arr[i - 1]), abg_now)
                cum_vap_zins_nom += zt
                cum_vap_zins_real += zt / inf

            if i > 0 and mo == 1:
                if etf_k is not None:
                    etf_k.reset_jahres_pauschbetrag()
                    prev = yr - 1
                    if prev in etf_y_start:
                        bz_prev = vap_basis_by_year.get(prev, makro.basiszins_vorabpauschale_pa)
                        vt = etf_k.buche_vorabpauschale(
                            prev, etf_y_start[prev], etf_y_end[prev], k2, bz_prev, abg_now
                        )
                        cum_vap_zins_nom += vt
                        cum_vap_zins_real += vt / inf
                    if 0.0 < w_now < 1.0 and i not in schritt_map_etf:
                        rt = etf_k.rebalance_auf_zielquote(yr, mo, k2, w_now, ord_keep, abg_now, schwelle=0.05)
                        cum_vap_zins_nom += rt
                        cum_vap_zins_real += rt / inf
                if s3_k is not None and stueck_pa > 0.0:
                    abz = s3_k.ziehe_gebuehr_ab(stueck_pa, k1)
                    cum_dir_kosten_nom += abz
                    cum_dir_kosten_real += abz / inf

            if etf_k is not None and i in schritt_map_etf:
                rt = etf_k.rebalance_auf_zielquote(yr, mo, k2, schritt_map_etf[i], ord_keep, abg_now, schwelle=0.005)
                cum_entn_steuer_nom += rt
                cum_entn_steuer_real += rt / inf

            if mo == ref_mon:
                ref = pending_refund.pop(yr - 1, 0.0)
                if ref > 0.0:
                    cum_erstattung_nom += ref
                    cum_erstattung_real += ref / inf
                    if record_yearly_cashflows and (i // 12) < n_total_yrs:
                        yr_erstattung_nom[i // 12] += ref
                        yr_erstattung_real[i // 12] += ref / inf
                    if mode == "hybrid":
                        ok = etf_k.kaufe_portfolio(yr, mo, ref, k2, w_now, ord_keep, cashflow_rebalancing=cf_reb)
                        cum_dir_kosten_nom += ok
                        cum_dir_kosten_real += ok / inf
                    elif mode == "av":
                        av_u.kaufe(ref, ref, k1)

            budget = float(budgets_nom[i])
            cum_eigen_nom += budget
            cum_eigen_real += budget / inf
            if record_yearly_cashflows and (i // 12) < n_total_yrs:
                yr_eigen_nom[i // 12] += budget
                yr_eigen_real[i // 12] += budget / inf

            if mode == "etf":
                ok = etf_k.kaufe_portfolio(yr, mo, budget, k2, w_now, ord_keep, cashflow_rebalancing=cf_reb)
                cum_dir_kosten_nom += ok
                cum_dir_kosten_real += ok / inf
            elif mode in ("hybrid", "av"):
                f_lim = float(foerder_lims[i])
                gz_max = float(grund_zulage_maxs[i])
                kz_max = float(kinder_zulage_maxs[i])
                eigen_gef = budget if budget < f_lim else f_lim
                quote_f = (eigen_gef / f_lim) if f_lim > 0.0 else 0.0
                grund_zul = gz_max * quote_f
                kinder_zul = kz_max * quote_f
                zul = grund_zul + kinder_zul
                rest = budget - eigen_gef
                av_g.kaufe(eigen_gef + zul, eigen_gef, k1)
                cum_grundzulagen_nom += grund_zul
                cum_grundzulagen_real += grund_zul / inf
                cum_kinderzulagen_nom += kinder_zul
                cum_kinderzulagen_real += kinder_zul / inf
                cum_zulagen_nom += zul
                cum_zulagen_real += zul / inf
                if record_yearly_cashflows and (i // 12) < n_total_yrs:
                    yr_zulage_nom[i // 12] += zul
                    yr_zulage_real[i // 12] += zul / inf
                    yr_grundzulage_nom[i // 12] += grund_zul
                    yr_grundzulage_real[i // 12] += grund_zul / inf
                    yr_kinderzulage_nom[i // 12] += kinder_zul
                    yr_kinderzulage_real[i // 12] += kinder_zul / inf
                erstattung = (eigen_gef + zul) * eff_est_anspar - zul
                if erstattung > 0.0:
                    pending_refund[yr] = pending_refund.get(yr, 0.0) + erstattung
                if rest > 0.0:
                    if mode == "hybrid":
                        ok = etf_k.kaufe_portfolio(yr, mo, rest, k2, w_now, ord_keep, cashflow_rebalancing=cf_reb)
                        cum_dir_kosten_nom += ok
                        cum_dir_kosten_real += ok / inf
                    else:
                        av_u.kaufe(rest, rest, k1)
            else:
                a_now = float(a_sched[i]) if a_sched is not None else 0.0
                abz = budget * b_q + a_now
                netto_in = max(0.0, budget - abz)
                cum_dir_kosten_nom += budget - netto_in
                cum_dir_kosten_real += (budget - netto_in) / inf
                s3_k.kaufe(netto_in, budget, k1)

            if record_monthly_full:
                b_v, n_v = _snapshot(i)
                m_brutto_nom[i], m_netto_nom[i] = b_v, n_v
                m_brutto_real[i], m_netto_real[i] = b_v / inf, n_v / inf

            if record_yearly_full and (i + 1) % 12 == 0:
                y_i = (i + 1) // 12
                _, n_v = _snapshot(i + 1)
                yr_netto_nom[y_i] = n_v
                yr_netto_real[y_i] = n_v / float(infl_arr[i + 1])

        # --- STICHTAG RENTENBEGINN ---
        abg_r = _abg_at(n_anspar_monate)
        if etf_k is not None:
            yr_r, mo_r = int(years[n_anspar_monate]), int(months[n_anspar_monate])
            k2_r, inf_r = float(p2[n_anspar_monate]), float(infl_arr[n_anspar_monate])
            if m_tg_zins_arr[n_anspar_monate - 1] > 0.0:
                zt = etf_k.verzinse_tagesgeld(float(m_tg_zins_arr[n_anspar_monate - 1]), abg_r)
                cum_vap_zins_nom += zt
                cum_vap_zins_real += zt / inf_r
            if n_anspar_monate in schritt_map_etf:
                rt = etf_k.rebalance_auf_zielquote(yr_r, mo_r, k2_r, schritt_map_etf[n_anspar_monate], ord_keep, abg_r, schwelle=0.005)
                cum_entn_steuer_nom += rt
                cum_entn_steuer_real += rt / inf_r

        b_r, n_r = _snapshot(n_anspar_monate)
        inf_r = float(infl_arr[n_anspar_monate])
        rentenbeg_brutto_nom, rentenbeg_netto_nom = b_r, n_r
        rentenbeg_brutto_real, rentenbeg_netto_real = b_r / inf_r, n_r / inf_r
        k1_rb, k2_rb = float(p1[n_anspar_monate]), float(p2[n_anspar_monate])
        rb_etf_b = etf_k.brutto_wert(k2_rb) if etf_k else 0.0
        rb_etf_cost = (etf_k.sum_kosten_vap + etf_k.tagesgeld_bestand) if etf_k else 0.0
        rb_avg_b = av_g.brutto_wert(k1_rb) if av_g else 0.0
        rb_avu_b = av_u.brutto_wert(k1_rb) if av_u else 0.0
        rb_avu_cost = av_u.kostenbasis if av_u else 0.0
        rb_s3_b = s3_k.brutto_wert(k1_rb) if s3_k else 0.0
        rb_s3_cost = s3_k.kostenbasis if s3_k else 0.0
        rb_etf_gewinnquote = max(0.0, 1.0 - rb_etf_cost / rb_etf_b) if rb_etf_b > 1e-6 else 0.0
        rb_avu_gewinnquote = max(0.0, 1.0 - rb_avu_cost / rb_avu_b) if rb_avu_b > 1e-6 else 0.0
        rb_s3_gewinnquote = max(0.0, 1.0 - rb_s3_cost / rb_s3_b) if rb_s3_b > 1e-6 else 0.0
        rb_av_gef_anteil = (rb_avg_b / b_r) if b_r > 1e-6 else 0.0

        if rf_10k is not None:
            k1_r = float(p1[n_anspar_monate])
            ref_r = n_anspar_monate >= reform_m_idx
            if mode in ("netto_s3", "brutto_s3"):
                br_m = (s3_k.brutto_wert(k1_r) / 10_000.0) * rf_10k
                stpfl_lr_real = (12.0 * br_m * ea) / inf_r
                est_lr = berechne_eff_est_satz_alter(steuer, stpfl_lr_real, ref_r)
                leibrente_nom = br_m * (1.0 - ea * est_lr)
                leibrente_real = leibrente_nom / inf_r
            elif mode == "av":
                br_g = (av_g.brutto_wert(k1_r) / 10_000.0) * rf_10k
                br_u = (av_u.brutto_wert(k1_r) / 10_000.0) * rf_10k
                stpfl_lr_real = (12.0 * (br_g + br_u * ea)) / inf_r
                est_lr = berechne_eff_est_satz_alter(steuer, stpfl_lr_real, ref_r)
                leibrente_nom = br_g * (1.0 - est_lr) + br_u * (1.0 - ea * est_lr)
                leibrente_real = leibrente_nom / inf_r
            elif mode == "hybrid":
                br_g = (av_g.brutto_wert(k1_r) / 10_000.0) * rf_10k
                stpfl_lr_real = (12.0 * br_g) / inf_r
                est_lr = berechne_eff_est_satz_alter(steuer, stpfl_lr_real, ref_r)
                leibrente_nom = br_g * (1.0 - est_lr)
                leibrente_real = leibrente_nom / inf_r

        # --- AUSZAHLPHASE (ENTNAHMEPLAN, LEIBRENTE ODER KOMBI) ---
        w_aus = allokation.aktienquote_auszahl
        jahres_stpfl_est_real = 0.0
        kann_verrenten = (mode in ("hybrid", "av", "netto_s3", "brutto_s3")) and (rf_10k is not None)

        for m_rel in range(n_entn_m):
            i = n_anspar_monate + m_rel
            yr, mo = int(years[i]), int(months[i])
            k1, k2, inf = float(p1[i]), float(p2[i]), float(infl_arr[i])
            abg_now = _abg_at(i)
            ref_now = i >= reform_m_idx

            if m_rel > 0 and etf_k is not None and m_tg_zins_arr[i - 1] > 0.0:
                zt = etf_k.verzinse_tagesgeld(float(m_tg_zins_arr[i - 1]), abg_now)
                cum_vap_zins_nom += zt
                cum_vap_zins_real += zt / inf

            if mo == 1:
                jahres_stpfl_est_real = 0.0
                if etf_k is not None:
                    etf_k.reset_jahres_pauschbetrag()
                    prev = yr - 1
                    if prev in etf_y_start:
                        bz_prev = vap_basis_by_year.get(prev, makro.basiszins_vorabpauschale_pa)
                        vt = etf_k.buche_vorabpauschale(
                            prev, etf_y_start[prev], etf_y_end[prev], k2, bz_prev, abg_now
                        )
                        cum_vap_zins_nom += vt
                        cum_vap_zins_real += vt / inf
                    if 0.0 < w_aus < 1.0:
                        rt = etf_k.rebalance_auf_zielquote(yr, mo, k2, w_aus, ord_keep, abg_now, schwelle=0.05)
                        cum_entn_steuer_nom += rt
                        cum_entn_steuer_real += rt / inf
                if s3_k is not None and s3_k.anteile > 1e-12 and stueck_pa > 0.0:
                    stueck_eff = stueck_pa * (1.0 - float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0))) if ist_verrentet else stueck_pa
                    if stueck_eff > 1e-6:
                        abz = s3_k.ziehe_gebuehr_ab(stueck_eff, k1)
                        cum_dir_kosten_nom += abz
                        cum_dir_kosten_real += abz / inf

            if mo == ref_mon:
                ref = pending_refund.pop(yr - 1, 0.0)
                if ref > 0.0:
                    cum_erstattung_nom += ref
                    cum_erstattung_real += ref / inf
                    if record_yearly_cashflows and (i // 12) < n_total_yrs:
                        yr_erstattung_nom[i // 12] += ref
                        yr_erstattung_real[i // 12] += ref / inf
                    if mode == "hybrid":
                        ok = etf_k.kaufe_portfolio(yr, mo, ref, k2, w_aus, ord_keep, cashflow_rebalancing=cf_reb)
                        cum_dir_kosten_nom += ok
                        cum_dir_kosten_real += ok / inf
                    elif mode == "av":
                        if (not ist_verrentet) or (av_u.anteile > 1e-12):
                            av_u.kaufe(ref, ref, k1)
                        else:
                            # Ausstehende Steuererstattung nach 100-%-Verrentung direkt als Netto-Cashflow verbuchen
                            tot_entn_nom += ref
                            tot_entn_real += ref / inf

            # Pruefe Verrentungs-Stichtag (sofort bei "leibrente" oder ab Zielalter bei "kombi", inkl. Teil-Verrentungsquote)
            vq_eff = float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0))
            if kann_verrenten and (not ist_verrentet) and (vq_eff > 1e-6) and (verrentung_m_rel_plan is not None) and (m_rel == verrentung_m_rel_plan):
                v_alt = int(renteneintritt_alter) + (m_rel // 12)
                rf_eff = skaliere_rentenfaktor_nach_alter(
                    rf_10k, int(renteneintritt_alter), v_alt, auszahlung.altersanpassung_rf_aktiv
                )
                lr_ea_eff = ertragsanteil_fuer_alter(v_alt)
                keep_q = max(0.0, 1.0 - vq_eff)
                if mode == "hybrid":
                    b_g_v = av_g.brutto_wert(k1) * vq_eff
                    if b_g_v > 1e-6:
                        lr_br_g_start = (b_g_v / 10_000.0) * rf_eff
                        av_g.anteile *= keep_q
                        av_g.kostenbasis *= keep_q
                        ist_verrentet = True
                        verrentet_ab_m = m_rel
                        verrentung_alter_eff = v_alt
                        verrentung_rf_eff = rf_eff
                elif mode == "av":
                    b_g_v = av_g.brutto_wert(k1) * vq_eff
                    b_u_v = av_u.brutto_wert(k1) * vq_eff
                    if (b_g_v + b_u_v) > 1e-6:
                        lr_br_g_start = (b_g_v / 10_000.0) * rf_eff
                        lr_br_u_start = (b_u_v / 10_000.0) * rf_eff
                        av_g.anteile *= keep_q
                        av_g.kostenbasis *= keep_q
                        av_u.anteile *= keep_q
                        av_u.kostenbasis *= keep_q
                        ist_verrentet = True
                        verrentet_ab_m = m_rel
                        verrentung_alter_eff = v_alt
                        verrentung_rf_eff = rf_eff
                elif mode in ("netto_s3", "brutto_s3"):
                    b_s3_v = s3_k.brutto_wert(k1) * vq_eff
                    if b_s3_v > 1e-6:
                        lr_br_s3_start = (b_s3_v / 10_000.0) * rf_eff
                        s3_k.anteile *= keep_q
                        s3_k.kostenbasis *= keep_q
                        ist_verrentet = True
                        verrentet_ab_m = m_rel
                        verrentung_alter_eff = v_alt
                        verrentung_rf_eff = rf_eff

            ziel_nom = float(ziele_nom[m_rel])
            monat_ausz_nom = 0.0
            gar_rest_nom_now = 0.0

            if ist_verrentet:
                j_seit_v = (m_rel - int(verrentet_ab_m)) // 12
                lr_dyn = (1.0 + auszahlung.leibrente_dynamik_pa) ** j_seit_v
                br_g_now = lr_br_g_start * lr_dyn
                br_u_now = lr_br_u_start * lr_dyn
                br_s3_now = lr_br_s3_start * lr_dyn
                br_lr_tot = br_g_now + br_u_now + br_s3_now
                stpfl_lr_m = br_g_now + (br_u_now + br_s3_now) * lr_ea_eff

                if steuer.progressiver_est_tarif:
                    erw_stpfl_lr_real = max(jahres_stpfl_est_real + stpfl_lr_m / inf, 12.0 * (stpfl_lr_m / inf))
                    est_lr_now = berechne_eff_est_satz_alter(steuer, erw_stpfl_lr_real, ref_now)
                else:
                    est_lr_now = berechne_eff_est_satz_alter(steuer, 0.0, ref_now)

                tax_lr = stpfl_lr_m * est_lr_now
                netto_lr = max(0.0, br_lr_tot - tax_lr)
                jahres_stpfl_est_real += stpfl_lr_m / inf
                tot_entn_nom += netto_lr
                tot_entn_real += netto_lr / inf
                cum_entn_steuer_nom += tax_lr
                cum_entn_steuer_real += tax_lr / inf
                monat_ausz_nom += netto_lr

                # Rentengarantiezeit-Restwert (vererbbarer Netto-Wert bei Tod in diesem Monat)
                if record_monthly_cashflows and lr_garantie_m > 0:
                    rem_gar_m = max(0, lr_garantie_m - (m_rel - int(verrentet_ab_m) + 1))
                    gar_rest_nom_now = netto_lr * rem_gar_m

                # Pruefe ob noch investiertes Restkapital neben dem Leibrenten-Sockel besteht (Hybrid oder Teil-Verrentung < 100 %)
                ist_vollverrentet = (mode != "hybrid") and (vq_eff >= 0.999)
                if not ist_vollverrentet:
                    rest_bedarf_nom = max(0.0, ziel_nom - netto_lr)
                    if rest_bedarf_nom > 1e-6:
                        if steuer.progressiver_est_tarif:
                            stpfl_q_rem = _gewichtete_est_stpfl_quote(i)
                            erw_rem = max(jahres_stpfl_est_real + (rest_bedarf_nom / inf) * stpfl_q_rem, 12.0 * ziel_entnahme_real * stpfl_q_rem)
                            est_rem = berechne_eff_est_satz_alter(steuer, erw_rem, ref_now)
                        else:
                            est_rem = berechne_eff_est_satz_alter(steuer, 0.0, ref_now)

                        v_etf_r = etf_k.netto_liquidationswert(k2, abg_now, True) if (etf_k and etf_k.brutto_wert(k2) > 1e-6) else 0.0
                        v_avg_r = av_g.netto_liquidationswert(k1, est_rem) if (av_g and av_g.anteile > 1e-12) else 0.0
                        v_avu_r = av_u.netto_liquidationswert(k1, est_rem) if (av_u and av_u.anteile > 1e-12) else 0.0
                        v_s3_r = s3_k.netto_liquidationswert(k1, est_rem, auszahlkosten_quote=auszahl_q) if (s3_k and s3_k.anteile > 1e-12) else 0.0
                        avail_r = v_etf_r + v_avg_r + v_avu_r + v_s3_r

                        if avail_r <= 1e-6:
                            if erschoepft_monat is None:
                                erschoepft_monat = m_rel
                            if wunschrente_unterdeckt_monat is None:
                                wunschrente_unterdeckt_monat = m_rel
                        else:
                            if avail_r < rest_bedarf_nom * 0.995:
                                if erschoepft_monat is None:
                                    erschoepft_monat = m_rel
                                if wunschrente_unterdeckt_monat is None:
                                    wunschrente_unterdeckt_monat = m_rel
                            eff_rem = min(rest_bedarf_nom, avail_r)
                            inv_rem = eff_rem / avail_r
                            got_r = 0.0
                            tax_r = 0.0
                            fee_r = 0.0
                            stpfl_r = 0.0
                            if v_etf_r > 0.0:
                                g_e, tx_e = etf_k.entnehme_portfolio_netto(v_etf_r * inv_rem, k2, w_aus, abg_now)
                                got_r += g_e
                                tax_r += tx_e
                            if v_avg_r > 0.0:
                                g_e, tx_e, sp_e, fe_e = av_g.entnehme_netto(v_avg_r * inv_rem, k1, est_rem)
                                got_r += g_e
                                tax_r += tx_e
                                fee_r += fe_e
                                stpfl_r += sp_e
                            if v_avu_r > 0.0:
                                g_e, tx_e, sp_e, fe_e = av_u.entnehme_netto(v_avu_r * inv_rem, k1, est_rem)
                                got_r += g_e
                                tax_r += tx_e
                                fee_r += fe_e
                                stpfl_r += sp_e
                            if v_s3_r > 0.0:
                                g_e, tx_e, sp_e, fe_e = s3_k.entnehme_netto(v_s3_r * inv_rem, k1, est_rem, auszahlkosten_quote=auszahl_q)
                                got_r += g_e
                                tax_r += tx_e
                                fee_r += fe_e
                                stpfl_r += sp_e
                            jahres_stpfl_est_real += stpfl_r / inf
                            tot_entn_nom += got_r
                            tot_entn_real += got_r / inf
                            cum_entn_steuer_nom += tax_r
                            cum_entn_steuer_real += tax_r / inf
                            monat_ausz_nom += got_r
                            if fee_r > 0.0:
                                cum_dir_kosten_nom += fee_r
                                cum_dir_kosten_real += fee_r / inf
                else:
                    # 100-%-Vollverrentung (av, netto_s3, brutto_s3): Zahlung versiegt lebenslang NIE -> erschoepft_monat bleibt None!
                    # Fuer den Sparraten-/Rentenrechner pruefen wir zusaetzlich, ob die Wunschrente voll gedeckt ist:
                    if netto_lr < ziel_nom * 0.995 and wunschrente_unterdeckt_monat is None:
                        wunschrente_unterdeckt_monat = m_rel
            else:
                if steuer.progressiver_est_tarif:
                    stpfl_q_est = _gewichtete_est_stpfl_quote(i)
                    erwartete_jahres_stpfl = max(jahres_stpfl_est_real + ziel_entnahme_real * stpfl_q_est, 12.0 * ziel_entnahme_real * stpfl_q_est)
                    est_now = berechne_eff_est_satz_alter(steuer, erwartete_jahres_stpfl, ref_now)
                else:
                    est_now = berechne_eff_est_satz_alter(steuer, 0.0, ref_now)

                v_etf = etf_k.netto_liquidationswert(k2, abg_now, True) if (etf_k and etf_k.brutto_wert(k2) > 1e-6) else 0.0
                v_avg = av_g.netto_liquidationswert(k1, est_now) if (av_g and av_g.anteile > 1e-12) else 0.0
                v_avu = av_u.netto_liquidationswert(k1, est_now) if (av_u and av_u.anteile > 1e-12) else 0.0
                v_s3 = s3_k.netto_liquidationswert(k1, est_now, auszahlkosten_quote=auszahl_q) if (s3_k and s3_k.anteile > 1e-12) else 0.0
                avail = v_etf + v_avg + v_avu + v_s3

                if avail <= 1e-6:
                    if erschoepft_monat is None:
                        erschoepft_monat = m_rel
                    if wunschrente_unterdeckt_monat is None:
                        wunschrente_unterdeckt_monat = m_rel
                else:
                    if avail <= ziel_nom:
                        if erschoepft_monat is None:
                            erschoepft_monat = m_rel
                        if wunschrente_unterdeckt_monat is None:
                            wunschrente_unterdeckt_monat = m_rel
                    eff_z = ziel_nom if ziel_nom < avail else avail
                    inv_avail = eff_z / avail
                    got_sum = 0.0
                    tax_sum = 0.0
                    fee_sum = 0.0
                    stpfl_mon_nom = 0.0
                    if v_etf > 0.0:
                        g, tx = etf_k.entnehme_portfolio_netto(v_etf * inv_avail, k2, w_aus, abg_now)
                        got_sum += g
                        tax_sum += tx
                    if v_avg > 0.0:
                        g, tx, sp, fe = av_g.entnehme_netto(v_avg * inv_avail, k1, est_now)
                        got_sum += g
                        tax_sum += tx
                        fee_sum += fe
                        stpfl_mon_nom += sp
                    if v_avu > 0.0:
                        g, tx, sp, fe = av_u.entnehme_netto(v_avu * inv_avail, k1, est_now)
                        got_sum += g
                        tax_sum += tx
                        fee_sum += fe
                        stpfl_mon_nom += sp
                    if v_s3 > 0.0:
                        g, tx, sp, fe = s3_k.entnehme_netto(v_s3 * inv_avail, k1, est_now, auszahlkosten_quote=auszahl_q)
                        got_sum += g
                        tax_sum += tx
                        fee_sum += fe
                        stpfl_mon_nom += sp
                    jahres_stpfl_est_real += stpfl_mon_nom / inf
                    tot_entn_nom += got_sum
                    tot_entn_real += got_sum / inf
                    cum_entn_steuer_nom += tax_sum
                    cum_entn_steuer_real += tax_sum / inf
                    monat_ausz_nom += got_sum
                    if fee_sum > 0.0:
                        cum_dir_kosten_nom += fee_sum
                        cum_dir_kosten_real += fee_sum / inf

            if record_yearly_cashflows and (i // 12) < n_total_yrs:
                yr_ausz_nom[i // 12] += monat_ausz_nom
                yr_ausz_real[i // 12] += monat_ausz_nom / inf

            if record_monthly_cashflows:
                m_ausz_netto_nom[m_rel] = monat_ausz_nom
                m_ausz_netto_real[m_rel] = monat_ausz_nom / inf
                m_garantie_rest_nom[m_rel] = gar_rest_nom_now
                m_garantie_rest_real[m_rel] = gar_rest_nom_now / inf

            if record_monthly_full:
                b_v, n_v = _snapshot(i)
                m_brutto_nom[i], m_netto_nom[i] = b_v, n_v
                m_brutto_real[i], m_netto_real[i] = b_v / inf, n_v / inf

            if record_yearly_full and (i + 1) % 12 == 0:
                y_i = (i + 1) // 12
                _, n_v = _snapshot(i + 1)
                yr_netto_nom[y_i] = n_v
                yr_netto_real[y_i] = n_v / float(infl_arr[i + 1])

        if etf_k is not None and m_tg_zins_arr[n_total_m - 1] > 0.0:
            zt = etf_k.verzinse_tagesgeld(float(m_tg_zins_arr[n_total_m - 1]), _abg_at(n_total_m))
            cum_vap_zins_nom += zt
            cum_vap_zins_real += zt / float(infl_arr[n_total_m])

        b_f, n_f = _snapshot(n_total_m)
        inf_f = float(infl_arr[n_total_m])
        if record_monthly_full:
            m_brutto_nom[n_total_m], m_netto_nom[n_total_m] = b_f, n_f
            m_brutto_real[n_total_m], m_netto_real[n_total_m] = b_f / inf_f, n_f / inf_f

        rest_brutto_real = b_f / inf_f
        rest_netto_real = n_f / inf_f

        out[name] = {
            "eigen_real": cum_eigen_real,
            "eigen_nom": cum_eigen_nom,
            "zulagen_real": cum_zulagen_real,
            "zulagen_nom": cum_zulagen_nom,
            "grundzulagen_real": cum_grundzulagen_real,
            "grundzulagen_nom": cum_grundzulagen_nom,
            "kinderzulagen_real": cum_kinderzulagen_real,
            "kinderzulagen_nom": cum_kinderzulagen_nom,
            "erstattung_real": cum_erstattung_real,
            "erstattung_nom": cum_erstattung_nom,
            "vap_steuer_real": cum_vap_zins_real,
            "vap_steuer_nom": cum_vap_zins_nom,
            "entn_steuer_real": cum_entn_steuer_real,
            "entn_steuer_nom": cum_entn_steuer_nom,
            "direkte_kosten_real": cum_dir_kosten_real,
            "direkte_kosten_nom": cum_dir_kosten_nom,
            "latente_reststeuer_real": max(0.0, rest_brutto_real - rest_netto_real),
            "latente_reststeuer_nom": max(0.0, b_f - n_f),
            "rentenbeg_brutto_real": rentenbeg_brutto_real,
            "rentenbeg_netto_real": rentenbeg_netto_real,
            "rentenbeg_brutto_nom": rentenbeg_brutto_nom,
            "rentenbeg_netto_nom": rentenbeg_netto_nom,
            "rb_etf_gewinnquote": rb_etf_gewinnquote,
            "rb_avu_gewinnquote": rb_avu_gewinnquote,
            "rb_s3_gewinnquote": rb_s3_gewinnquote,
            "rb_av_gef_anteil": rb_av_gef_anteil,
            "rest_netto_real": rest_netto_real,
            "rest_netto_nom": n_f,
            "kum_entn_real": tot_entn_real,
            "kum_entn_nom": tot_entn_nom,
            "gesamt_netto_real": tot_entn_real + rest_netto_real,
            "gesamt_netto_nom": tot_entn_nom + n_f,
            "erschoepft_monat": erschoepft_monat,
            "wunschrente_unterdeckt_monat": wunschrente_unterdeckt_monat,
            "ist_verrentet": ist_verrentet,
            "verrentet_ab_m": verrentet_ab_m,
            "verrentung_alter_eff": verrentung_alter_eff,
            "verrentung_rf_eff": verrentung_rf_eff,
            "leibrente_real": leibrente_real,
            "leibrente_nom": leibrente_nom,
            "yr_netto_real": yr_netto_real,
            "yr_netto_nom": yr_netto_nom,
            "m_brutto_real": m_brutto_real,
            "m_netto_real": m_netto_real,
            "m_brutto_nom": m_brutto_nom,
            "m_netto_nom": m_netto_nom,
            "m_ausz_netto_real": m_ausz_netto_real,
            "m_ausz_netto_nom": m_ausz_netto_nom,
            "m_garantie_rest_real": m_garantie_rest_real,
            "m_garantie_rest_nom": m_garantie_rest_nom,
            "yr_eigen_real": yr_eigen_real,
            "yr_eigen_nom": yr_eigen_nom,
            "yr_zulage_real": yr_zulage_real,
            "yr_zulage_nom": yr_zulage_nom,
            "yr_grundzulage_real": yr_grundzulage_real,
            "yr_grundzulage_nom": yr_grundzulage_nom,
            "yr_kinderzulage_real": yr_kinderzulage_real,
            "yr_kinderzulage_nom": yr_kinderzulage_nom,
            "yr_erstattung_real": yr_erstattung_real,
            "yr_erstattung_nom": yr_erstattung_nom,
            "yr_ausz_real": yr_ausz_real,
            "yr_ausz_nom": yr_ausz_nom,
        }
    return out


# =============================================================================
# 5. ANALYSE-METHODEN: DETERMINISTISCH + TORNADO, ROLLIEREND, BOOTSTRAP
# =============================================================================

def berechne_deterministischen_basisverlauf(
    feste_rendite_pa: float,
    anspar_jahre: int,
    entnahme_jahre: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Tuple[Dict[str, Dict], np.ndarray]:
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12

    _m_d = np.arange(n_tot_m + 1, dtype=np.int64)
    jahre_x = _m_d / 12.0
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = 2026 + (_m_d // 12)
    mo_arr = 1 + (_m_d % 12)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    det_res = simuliere_pfad(
        p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
        renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo, record_monthly_full=True, auszahlung=auszahlung,
        record_yearly_cashflows=True,
    )
    return det_res, jahre_x


def _klammer_bounds(
    val: float, lo_std: float, hi_std: float, min_lim: float, max_lim: float, pad: float
) -> Tuple[float, float]:
    lo = lo_std if val >= lo_std else max(min_lim, val - pad)
    hi = hi_std if val <= hi_std else min(max_lim, val + pad)
    if hi - lo < 1e-9:
        lo = max(min_lim, val - pad)
        hi = min(max_lim, val + pad)
    return lo, hi


def _baue_tornado_parameter_specs(
    aktiv_strategien: Sequence[str],
    ist_vergleich: bool,
    feste_rendite_pa: float,
    start_budget_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
) -> List[Tuple[str, str, str, str, Dict[str, Any], Dict[str, Any]]]:
    """
    Erzeugt eine dynamisch an die gewaehlte(n) Strategie(n) angepasste Liste von
    (Variable, Label_Basis, Label_Niedrig, Label_Hoch, kw_low, kw_high).
    """
    aktiv = set(aktiv_strategien)
    hat_hyb = "Hybrid (Altersvorsorgedepot und ETF)" in aktiv
    hat_etf = "Freies ETF-Depot" in aktiv
    hat_av = "Altersvorsorgedepot komplett" in aktiv
    hat_netto = "Schicht 3 Nettopolice" in aktiv
    hat_harf = "HARF22 Bruttopolice" in aktiv

    hat_av_teil = hat_hyb or hat_av
    hat_etf_teil = hat_hyb or hat_etf
    hat_alter_est = hat_hyb or hat_av or hat_netto or hat_harf

    specs: List[Tuple[str, str, str, str, Dict[str, Any], Dict[str, Any]]] = []

    # 1. Universelle Makro- & Eingabe-Treiber
    r_lo = max(0.01, feste_rendite_pa - 0.02)
    r_hi = min(0.15, feste_rendite_pa + 0.02)
    specs.append((
        "Feste Jahresrendite",
        _fmt_pct(feste_rendite_pa, 2),
        _fmt_pct(r_lo, 1),
        _fmt_pct(r_hi, 1),
        dict(r_pa=r_lo),
        dict(r_pa=r_hi),
    ))

    delta_sb = max(100.0, round((start_budget_real * 0.20) / 25.0) * 25.0)
    sb_lo = max(50.0, start_budget_real - delta_sb)
    sb_hi = start_budget_real + delta_sb
    specs.append((
        "Monatliche Sparrate (real)",
        _fmt_eur(start_budget_real),
        _fmt_eur(sb_lo),
        _fmt_eur(sb_hi),
        dict(sb=sb_lo),
        dict(sb=sb_hi),
    ))

    inf_lo = max(0.0, makro.inflation_pa - 0.01)
    inf_hi = min(0.06, makro.inflation_pa + 0.01)
    specs.append((
        "Inflation pro Jahr",
        _fmt_pct(makro.inflation_pa, 1),
        _fmt_pct(inf_lo, 1),
        _fmt_pct(inf_hi, 1),
        dict(m_c=replace(makro, inflation_pa=inf_lo, dynamik_sparrate_pa=inf_lo, dynamik_entnahme_pa=inf_lo)),
        dict(m_c=replace(makro, inflation_pa=inf_hi, dynamik_sparrate_pa=inf_hi, dynamik_entnahme_pa=inf_hi)),
    ))

    # 2. Altersvorsorgedepot-spezifische Parameter (Hybrid / AV komplett)
    if hat_av_teil:
        av_lo, av_hi = _klammer_bounds(kosten.av_depotgebuehr_pa, 0.000, 0.008, 0.0, 0.015, 0.003)
        specs.append((
            "Depotgebühr Altersvorsorgedepot",
            _fmt_pct(kosten.av_depotgebuehr_pa, 2),
            _fmt_pct(av_lo, 2),
            _fmt_pct(av_hi, 2),
            dict(k_c=replace(kosten, av_depotgebuehr_pa=av_lo)),
            dict(k_c=replace(kosten, av_depotgebuehr_pa=av_hi)),
        ))
        ansp_lo, ansp_hi = _klammer_bounds(steuer.steuersatz_anspar, 0.25, 0.45, 0.14, 0.45, 0.05)
        specs.append((
            "Grenzsteuersatz Ansparphase",
            _fmt_pct(steuer.steuersatz_anspar, 0),
            _fmt_pct(ansp_lo, 0),
            _fmt_pct(ansp_hi, 0),
            dict(st_c=replace(steuer, steuersatz_anspar=ansp_lo)),
            dict(st_c=replace(steuer, steuersatz_anspar=ansp_hi)),
        ))

    # 3. Freies ETF-Depot / Hybrid spezifische Steuer- und Kostentreiber
    if hat_etf_teil:
        bz_lo, bz_hi = _klammer_bounds(makro.basiszins_vorabpauschale_pa, 0.005, 0.040, 0.0, 0.06, 0.01)
        specs.append((
            "Basiszins Vorabpauschale",
            _fmt_pct(makro.basiszins_vorabpauschale_pa, 1),
            _fmt_pct(bz_lo, 1),
            _fmt_pct(bz_hi, 1),
            dict(m_c=replace(makro, basiszins_vorabpauschale_pa=bz_lo)),
            dict(m_c=replace(makro, basiszins_vorabpauschale_pa=bz_hi)),
        ))
        abg_lo, abg_hi = _klammer_bounds(steuer.abgeltungssteuer, 0.20, 0.30, 0.15, 0.40, 0.03)
        specs.append((
            "Abgeltungssteuer (inkl. Soli)",
            _fmt_pct(steuer.abgeltungssteuer, 2),
            _fmt_pct(abg_lo, 1),
            _fmt_pct(abg_hi, 1),
            dict(st_c=replace(steuer, abgeltungssteuer=abg_lo)),
            dict(st_c=replace(steuer, abgeltungssteuer=abg_hi)),
        ))

    if hat_etf and not ist_vergleich:
        pb_lo, pb_hi = _klammer_bounds(steuer.sparer_pauschbetrag_pa, 0.0, 2000.0, 0.0, 4000.0, 500.0)
        specs.append((
            "Jährlicher Sparer-Pauschbetrag",
            _fmt_eur(steuer.sparer_pauschbetrag_pa),
            _fmt_eur(pb_lo),
            _fmt_eur(pb_hi),
            dict(st_c=replace(steuer, sparer_pauschbetrag_pa=pb_lo)),
            dict(st_c=replace(steuer, sparer_pauschbetrag_pa=pb_hi)),
        ))
        ter_lo, ter_hi = _klammer_bounds(kosten.ter_pa, 0.0004, 0.0050, 0.0, 0.015, 0.0015)
        specs.append((
            "Jährliche Fondskosten ETF (TER)",
            _fmt_pct(kosten.ter_pa, 2),
            _fmt_pct(ter_lo, 2),
            _fmt_pct(ter_hi, 2),
            dict(k_c=replace(kosten, ter_pa=ter_lo)),
            dict(k_c=replace(kosten, ter_pa=ter_hi)),
        ))
        etf_g_lo, etf_g_hi = _klammer_bounds(kosten.etf_depotgebuehr_pa, 0.0, 0.0040, 0.0, 0.01, 0.002)
        specs.append((
            "Depotgebühr freies ETF-Depot",
            _fmt_pct(kosten.etf_depotgebuehr_pa, 2),
            _fmt_pct(etf_g_lo, 2),
            _fmt_pct(etf_g_hi, 2),
            dict(k_c=replace(kosten, etf_depotgebuehr_pa=etf_g_lo)),
            dict(k_c=replace(kosten, etf_depotgebuehr_pa=etf_g_hi)),
        ))

    # 4. Ruhestands-Einkommensteuer (fuer alle ESt-pflichtigen Modelle)
    if hat_alter_est:
        st_basis_lbl = (
            f"§ 32a (Basis {_fmt_eur(steuer.sonstiges_einkommen_alter_real)})"
            if steuer.progressiver_est_tarif
            else _fmt_pct(steuer.steuersatz_alter, 0)
        )
        specs.append((
            "Steuersatz im Ruhestand",
            st_basis_lbl,
            "18 % (flach)",
            "42 % (flach)",
            dict(st_c=replace(steuer, steuersatz_alter=0.18, progressiver_est_tarif=False)),
            dict(st_c=replace(steuer, steuersatz_alter=0.42, progressiver_est_tarif=False)),
        ))

    # 5. Schicht 3 Nettopolice spezifische Parameter
    if hat_netto:
        ng_lo, ng_hi = _klammer_bounds(kosten.s3_netto_gamma_pa, 0.0005, 0.0050, 0.0, 0.012, 0.0015)
        specs.append((
            "Nettopolice Guthabenkosten (Gamma)",
            _fmt_pct(kosten.s3_netto_gamma_pa, 2),
            _fmt_pct(ng_lo, 2),
            _fmt_pct(ng_hi, 2),
            dict(k_c=replace(kosten, s3_netto_gamma_pa=ng_lo)),
            dict(k_c=replace(kosten, s3_netto_gamma_pa=ng_hi)),
        ))
        ns_lo, ns_hi = _klammer_bounds(kosten.s3_netto_stueckkosten_pa, 0.0, 72.0, 0.0, 180.0, 24.0)
        specs.append((
            "Nettopolice Stückkosten pro Jahr",
            _fmt_eur(kosten.s3_netto_stueckkosten_pa),
            _fmt_eur(ns_lo),
            _fmt_eur(ns_hi),
            dict(k_c=replace(kosten, s3_netto_stueckkosten_pa=ns_lo)),
            dict(k_c=replace(kosten, s3_netto_stueckkosten_pa=ns_hi)),
        ))
        if not ist_vergleich:
            ter_lo, ter_hi = _klammer_bounds(kosten.ter_pa, 0.0004, 0.0050, 0.0, 0.015, 0.0015)
            specs.append((
                "Jährliche Fondskosten ETF (TER)",
                _fmt_pct(kosten.ter_pa, 2),
                _fmt_pct(ter_lo, 2),
                _fmt_pct(ter_hi, 2),
                dict(k_c=replace(kosten, ter_pa=ter_lo)),
                dict(k_c=replace(kosten, ter_pa=ter_hi)),
            ))

    # 6. HARF22 Bruttopolice spezifische Parameter
    if hat_harf:
        hb_lo, hb_hi = _klammer_bounds(kosten.s3_brutto_beta_quote, 0.050, 0.130, 0.0, 0.16, 0.025)
        specs.append((
            "HARF22 laufende Beitragskosten (Beta)",
            _fmt_pct(kosten.s3_brutto_beta_quote, 2),
            _fmt_pct(hb_lo, 1),
            _fmt_pct(hb_hi, 1),
            dict(k_c=replace(kosten, s3_brutto_beta_quote=hb_lo)),
            dict(k_c=replace(kosten, s3_brutto_beta_quote=hb_hi)),
        ))
        ha_lo, ha_hi = _klammer_bounds(kosten.s3_brutto_alpha_quote, 0.000, 0.040, 0.0, 0.06, 0.015)
        specs.append((
            "HARF22 Abschlusskosten (Alpha)",
            _fmt_pct(kosten.s3_brutto_alpha_quote, 2),
            _fmt_pct(ha_lo, 1),
            _fmt_pct(ha_hi, 1),
            dict(k_c=replace(kosten, s3_brutto_alpha_quote=ha_lo)),
            dict(k_c=replace(kosten, s3_brutto_alpha_quote=ha_hi)),
        ))
        hg_lo, hg_hi = _klammer_bounds(kosten.s3_brutto_gamma_pa, 0.000, 0.0040, 0.0, 0.012, 0.0015)
        specs.append((
            "HARF22 Guthabenkosten Anspar (Gamma)",
            _fmt_pct(kosten.s3_brutto_gamma_pa, 3),
            _fmt_pct(hg_lo, 2),
            _fmt_pct(hg_hi, 2),
            dict(k_c=replace(kosten, s3_brutto_gamma_pa=hg_lo)),
            dict(k_c=replace(kosten, s3_brutto_gamma_pa=hg_hi)),
        ))
        hz_lo, hz_hi = _klammer_bounds(kosten.s3_brutto_auszahlkosten_quote, 0.000, 0.030, 0.0, 0.05, 0.010)
        specs.append((
            "HARF22 Kosten ab Rentenbeginn",
            _fmt_pct(kosten.s3_brutto_auszahlkosten_quote, 2),
            _fmt_pct(hz_lo, 1),
            _fmt_pct(hz_hi, 1),
            dict(k_c=replace(kosten, s3_brutto_auszahlkosten_quote=hz_lo)),
            dict(k_c=replace(kosten, s3_brutto_auszahlkosten_quote=hz_hi)),
        ))
        ter_h_akt = kosten.s3_brutto_ter_pa if kosten.s3_brutto_ter_override_aktiv else kosten.ter_pa
        ht_lo, ht_hi = _klammer_bounds(ter_h_akt, 0.0004, 0.0060, 0.0, 0.025, 0.0020)
        specs.append((
            "HARF22 Fondskosten (TER im Mantel)",
            _fmt_pct(ter_h_akt, 2),
            _fmt_pct(ht_lo, 2),
            _fmt_pct(ht_hi, 2),
            dict(k_c=replace(kosten, s3_brutto_ter_override_aktiv=True, s3_brutto_ter_pa=ht_lo)),
            dict(k_c=replace(kosten, s3_brutto_ter_override_aktiv=True, s3_brutto_ter_pa=ht_hi)),
        ))

    return specs


def berechne_tornado_analyse(
    feste_rendite_pa: float,
    anspar_jahre: int,
    entnahme_jahre: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    produkt_a: str,
    produkt_b: Optional[str] = None,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> pd.DataFrame:
    """
    Universelle Tornado-Einflussanalyse:
    - produkt_b is None: Sensitivitaet von Gesamtauszahlungen plus Endvermoegen fuer `produkt_a`.
    - produkt_b gesetzt: Sensitivitaet des Vorteils (`produkt_a` minus `produkt_b`).
    Parameter passen sich automatisch an die ausgewaehlte(n) Strategie(n) an.
    """
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    dates = pd.date_range("2026-01-01", periods=n_tot_m + 1, freq="MS")
    jahre_x = np.arange(n_tot_m + 1, dtype=float) / 12.0
    p_base = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = dates.year.to_numpy()
    mo_arr = dates.month.to_numpy()
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    ist_vergleich = produkt_b is not None
    filter_list = [produkt_a] if not ist_vergleich else [produkt_a, produkt_b]

    def _eval_metric(
        r_pa: float = feste_rendite_pa,
        sb: float = start_budget_real,
        m_c: MakroParameter = makro,
        st_c: SteuerParameter = steuer,
        k_c: ProduktKosten = kosten,
    ) -> Tuple[float, float]:
        pa_case = p_base if abs(r_pa - feste_rendite_pa) < 1e-12 else 100.0 * ((1.0 + r_pa) ** jahre_x)
        e = simuliere_pfad(
            pa_case, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=sb, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter, makro=m_c, steuer=st_c, kosten=k_c,
            allokation=reine_aktien_allo, strategien_filter=filter_list, auszahlung=auszahlung,
        )
        if not ist_vergleich:
            return e[produkt_a]["gesamt_netto_real"], e[produkt_a]["gesamt_netto_nom"]
        return (
            e[produkt_a]["gesamt_netto_real"] - e[produkt_b]["gesamt_netto_real"],
            e[produkt_a]["gesamt_netto_nom"] - e[produkt_b]["gesamt_netto_nom"],
        )

    base_real, base_nom = _eval_metric()
    specs = _baue_tornado_parameter_specs(
        filter_list, ist_vergleich, feste_rendite_pa, start_budget_real, makro, steuer, kosten
    )

    rows = []
    for var_name, lbl_basis, lbl_low, lbl_high, kw_low, kw_high in specs:
        val_r_lo, val_n_lo = _eval_metric(**kw_low)
        val_r_hi, val_n_hi = _eval_metric(**kw_high)
        rows.append({
            "Variable": var_name,
            "Label_Basis": lbl_basis,
            "Label_Niedrig": lbl_low,
            "Label_Hoch": lbl_high,
            "Achse_Label": (
                f"<b>{var_name}</b><br>"
                f"<span style='font-size:10.5px;color:#94A3B8'>Basis: {lbl_basis} | Intervall: {lbl_low} bis {lbl_high}</span>"
            ),
            "Delta_Real_Niedrig": val_r_lo - base_real,
            "Delta_Real_Hoch": val_r_hi - base_real,
            "Delta_Nom_Niedrig": val_n_lo - base_nom,
            "Delta_Nom_Hoch": val_n_hi - base_nom,
            "Neu_Real_Niedrig": val_r_lo,
            "Neu_Real_Hoch": val_r_hi,
            "Neu_Nom_Niedrig": val_n_lo,
            "Neu_Nom_Hoch": val_n_hi,
            "Basis_Real": base_real,
            "Basis_Nom": base_nom,
        })
    return pd.DataFrame(rows)


def _norm_ppf_approx(p: np.ndarray) -> np.ndarray:
    """Genauigkeits-Approximation (Acklam) fuer die inverse Standardnormalverteilung ohne SciPy."""
    p_c = np.clip(np.asarray(p, dtype=float), 1e-9, 1.0 - 1e-9)
    a = np.array([
        -3.969683028665376e+01,  2.209460984245205e+02,
        -2.759285104469687e+02,  1.383577518672690e+02,
        -3.066479806614716e+01,  2.506628277459239e+00,
    ])
    b = np.array([
        -5.447609879822406e+01,  1.615858368580409e+02,
        -1.556989798598866e+02,  6.680131188771972e+01,
        -1.328068155288572e+01,
    ])
    c = np.array([
        -7.784894002430293e-03, -3.223964580411365e-01,
        -2.400758277161838e+00, -2.549732539343734e+00,
         4.374664141464968e+00,  2.938163982698783e+00,
    ])
    d = np.array([
         7.784695709041462e-03,  3.224671290700398e-01,
         2.445134137142996e+00,  3.754408661907416e+00,
    ])
    p_low = 0.02425
    p_high = 1.0 - p_low
    x = np.empty_like(p_c)

    m_low = p_c < p_low
    if np.any(m_low):
        q = np.sqrt(-2.0 * np.log(p_c[m_low]))
        x[m_low] = (
            (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5])
            / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1.0)
        )
    m_mid = (~m_low) & (p_c <= p_high)
    if np.any(m_mid):
        q = p_c[m_mid] - 0.5
        r = q * q
        x[m_mid] = (
            (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q
            / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1.0)
        )
    m_hi = p_c > p_high
    if np.any(m_hi):
        q = np.sqrt(-2.0 * np.log(1.0 - p_c[m_hi]))
        x[m_hi] = -(
            (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5])
            / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1.0)
        )
    return x


def berechne_deterministischen_zielrechner(
    feste_rendite_pa: float,
    anspar_jahre: int,
    entnahme_jahre: int,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    aktuelle_sparrate_real: float,
    wunsch_rente_real: float,
    ziel_restkapital_real: float = 0.0,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Dict[str, Any]:
    """
    Deterministischer Vorwaerts- und Rueckwaertsrechner fuer alle 5 Strategien:
    - Berechnet fuer jede Strategie sowohl die benoetigte Start-Sparrate fuer `wunsch_rente_real`
      als auch die moegliche Netto-Monatsrente bei `aktuelle_sparrate_real` (jeweils mit
      Ziel-Restvermoegen >= ziel_restkapital_real am Ende der Entnahme).
    - Zeichnet fuer beide Szenarien den vollstaendigen Netto-Kapitalstock-Verlauf (real & nominal)
      sowie kompakte Ergebnis-Tabellen (real & nominal) auf.
    """
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    _m_d = np.arange(n_tot_m + 1, dtype=np.int64)
    jahre_x = _m_d / 12.0
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = 2026 + (_m_d // 12)
    mo_arr = 1 + (_m_d % 12)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    ziel_rest = max(0.0, float(ziel_restkapital_real))
    spar_in = max(25.0, float(aktuelle_sparrate_real))
    wunsch_in = max(50.0, float(wunsch_rente_real))

    infl_start = (1.0 + makro.inflation_pa) ** anspar_jahre
    infl_ende = (1.0 + makro.inflation_pa) ** (anspar_jahre + entnahme_jahre)
    spar_dyn_10 = (1.0 + makro.dynamik_sparrate_pa) ** min(10, anspar_jahre)
    spar_dyn_ende = (1.0 + makro.dynamik_sparrate_pa) ** anspar_jahre

    raw_metrics: Dict[str, Dict[str, float]] = {}
    rows_real = []
    rows_nom = []

    for strat in STRATEGIEN_REIHENFOLGE:
        def _reicht(sparrate_r: float, rente_r: float) -> bool:
            e = simuliere_pfad(
                p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
                start_budget_real=sparrate_r, ziel_entnahme_real=rente_r,
                renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                allokation=reine_aktien_allo, strategien_filter=[strat], auszahlung=auszahlung,
            )[strat]
            ok_lauf = (e["erschoepft_monat"] is None) and (e["wunschrente_unterdeckt_monat"] is None)
            if e["ist_verrentet"] and auszahlung.verrentungsquote >= 0.999 and strat != "Hybrid (Altersvorsorgedepot und ETF)":
                # Bei 100-%-vollverrenteter Leibrente existiert am Ende kein liquides Restkapital
                return ok_lauf
            return ok_lauf and (e["rest_netto_real"] >= ziel_rest - 1e-6)

        # 1. Benoetigte Start-Sparrate fuer Wunschrente
        lo_s, hi_s = 10.0, max(500.0, wunsch_in * 0.45)
        while (not _reicht(hi_s, wunsch_in)) and hi_s < 40_000.0:
            lo_s = hi_s
            hi_s *= 1.8
        for _ in range(13):
            mid = 0.5 * (lo_s + hi_s)
            if _reicht(mid, wunsch_in):
                hi_s = mid
            else:
                lo_s = mid
        req_spar_real = float(hi_s)

        # 2. Moegliche Monatsrente bei aktueller Sparrate
        if not _reicht(spar_in, 1.0):
            moegl_rente_real = 0.0
        else:
            lo_r, hi_r = 1.0, max(1000.0, spar_in * 8.0)
            while _reicht(spar_in, hi_r) and hi_r < 80_000.0:
                lo_r = hi_r
                hi_r *= 1.8
            for _ in range(13):
                mid = 0.5 * (lo_r + hi_r)
                if _reicht(spar_in, mid):
                    lo_r = mid
                else:
                    hi_r = mid
            moegl_rente_real = float(lo_r)

        # 3. Kennzahlen fuer beide Szenarien auswerten (ohne monatlichen Verlaufs-Overhead)
        e_req = simuliere_pfad(
            p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=req_spar_real, ziel_entnahme_real=wunsch_in,
            renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=reine_aktien_allo, strategien_filter=[strat], record_monthly_full=False, auszahlung=auszahlung,
        )[strat]
        e_sich = simuliere_pfad(
            p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=spar_in, ziel_entnahme_real=max(1.0, moegl_rente_real),
            renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=reine_aktien_allo, strategien_filter=[strat], record_monthly_full=False, auszahlung=auszahlung,
        )[strat]

        raw_metrics[strat] = {
            "sichere_rente_real": moegl_rente_real,
            "sichere_rente_nom_start": moegl_rente_real * infl_start,
            "sichere_rente_nom_ende": moegl_rente_real * infl_ende,
            "req_sparrate_real": req_spar_real,
            "req_sparrate_nom_start": req_spar_real,
            "req_sparrate_nom_10": req_spar_real * spar_dyn_10,
            "req_sparrate_nom_ende": req_spar_real * spar_dyn_ende,
            "eigenaufwand_real": float(e_req["eigen_real"]),
            "eigenaufwand_nom": float(e_req["eigen_nom"]),
            "rb_req_real": float(e_req["rentenbeg_netto_real"]),
            "rb_req_nom": float(e_req["rentenbeg_netto_nom"]),
            "rb_sich_real": float(e_sich["rentenbeg_netto_real"]),
            "rb_sich_nom": float(e_sich["rentenbeg_netto_nom"]),
        }

        rows_real.append({
            "Strategie": strat,
            "Mögliche monatliche Netto-Rente bei aktueller Sparrate (Euro, real)": round(moegl_rente_real),
            "Benötigte monatliche Start-Sparrate für Wunschrente (Euro, real)": round(req_spar_real),
            "Kapital zu Rentenbeginn bei Wunschrente (Euro, real)": round(raw_metrics[strat]["rb_req_real"]),
            "Gesamter realer Eigenaufwand für Wunschrente (Euro, real)": round(raw_metrics[strat]["eigenaufwand_real"]),
        })
        rows_nom.append({
            "Strategie": strat,
            "Mögliche Netto-Rente zu Rentenbeginn (Euro, nominal)": round(moegl_rente_real * infl_start),
            "Mögliche Netto-Rente am Ende der Entnahme (Euro, nominal)": round(moegl_rente_real * infl_ende),
            "Benötigte Sparrate zu Beginn (Euro, nominal)": round(req_spar_real),
            f"Benötigte Sparrate nach {min(10, anspar_jahre)} Jahren (Euro, nominal)": round(req_spar_real * spar_dyn_10),
            "Benötigte Sparrate im letzten Sparjahr (Euro, nominal)": round(req_spar_real * spar_dyn_ende),
            "Kapital zu Rentenbeginn bei Wunschrente (Euro, nominal)": round(raw_metrics[strat]["rb_req_nom"]),
        })

    return {
        "df_real": pd.DataFrame(rows_real),
        "df_nom": pd.DataFrame(rows_nom),
        "raw": raw_metrics,
        "jahre_x": jahre_x,
        "anspar_jahre": anspar_jahre,
        "entnahme_jahre": entnahme_jahre,
        "feste_rendite_pa": feste_rendite_pa,
        "aktuelle_sparrate_real": spar_in,
        "wunsch_rente_real": wunsch_in,
        "ziel_restkapital_real": ziel_rest,
        "ziel_restkapital_nom": ziel_rest * infl_ende,
        "infl_start": infl_start,
        "infl_ende": infl_ende,
        "ist_deterministisch": True,
    }


def _simuliere_det_einzel(
    strat: str,
    feste_rendite_pa: float,
    anspar_j: int,
    entn_j: int,
    start_alter: int,
    sparrate_real: float,
    rente_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
    record_monthly_full: bool = False,
) -> Dict[str, Any]:
    aj = max(1, int(anspar_j))
    ej = max(1, int(entn_j))
    n_anspar_m = aj * 12
    n_tot_m = (aj + ej) * 12
    m_idx = np.arange(n_tot_m + 1, dtype=np.int64)
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** (m_idx / 12.0))
    y_arr = 2026 + (m_idx // 12)
    mo_arr = 1 + (m_idx % 12)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)
    renten_alt = max(40, int(start_alter) + aj)
    return simuliere_pfad(
        p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=max(1.0, float(sparrate_real)),
        ziel_entnahme_real=max(0.0, float(rente_real)),
        renteneintritt_alter=renten_alt,
        makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo,
        strategien_filter=[strat],
        record_monthly_full=record_monthly_full,
        auszahlung=auszahlung,
    )[strat]


def _ist_det_erfuellt(
    erg: Dict[str, Any], strat: str, ziel_rest_real: float, auszahlung: AuszahlungsOptionen
) -> bool:
    ok_lauf = (erg["erschoepft_monat"] is None) and (erg["wunschrente_unterdeckt_monat"] is None)
    if erg.get("ist_verrentet") and auszahlung.verrentungsquote >= 0.999 and strat != "Hybrid (Altersvorsorgedepot und ETF)":
        return ok_lauf
    return ok_lauf and (float(erg["rest_netto_real"]) >= float(ziel_rest_real) - 1e-6)


def _loese_det_variable_fuer_strategie(
    strat: str,
    ziel_var: str,
    feste_rendite_pa: float,
    start_alter: int,
    anspar_j: int,
    entn_j: int,
    sparrate_real: float,
    rente_real: float,
    ziel_rest_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
    warm_guess: Optional[float] = None,
    n_bisect: int = 12,
) -> Dict[str, Any]:
    """Loest exakt eine der 5 Variablen (rente, sparrate, rest, entnahme, anspar) fuer eine Strategie."""
    aj = max(1, int(anspar_j))
    ej = max(1, int(entn_j))
    spar_v = max(10.0, float(sparrate_real))
    rent_v = max(10.0, float(rente_real))
    rest_v = max(0.0, float(ziel_rest_real))

    if ziel_var == "rente":
        def _ok_r(r_try: float) -> bool:
            e = _simuliere_det_einzel(
                strat, feste_rendite_pa, aj, ej, start_alter, spar_v, r_try, makro, steuer, kosten, auszahlung
            )
            return _ist_det_erfuellt(e, strat, rest_v, auszahlung)

        if not _ok_r(1.0):
            solved_r = 0.0
            erreichbar = False
        else:
            erreichbar = True
            if warm_guess is not None and warm_guess > 20.0:
                lo_r = max(1.0, warm_guess * 0.78)
                hi_r = min(80_000.0, warm_guess * 1.25)
                while (not _ok_r(lo_r)) and lo_r > 1.0:
                    hi_r = lo_r
                    lo_r = max(1.0, lo_r * 0.60)
                while _ok_r(hi_r) and hi_r < 80_000.0:
                    lo_r = hi_r
                    hi_r = min(80_000.0, hi_r * 1.60)
            else:
                lo_r, hi_r = 1.0, max(1000.0, spar_v * 6.0)
                while _ok_r(hi_r) and hi_r < 80_000.0:
                    lo_r = hi_r
                    hi_r = min(80_000.0, hi_r * 1.8)
            for _ in range(n_bisect):
                mid = 0.5 * (lo_r + hi_r)
                if _ok_r(mid):
                    lo_r = mid
                else:
                    hi_r = mid
            solved_r = float(lo_r)

        infl_s = (1.0 + makro.inflation_pa) ** aj
        infl_e = (1.0 + makro.inflation_pa) ** (aj + ej)
        ra_eff = int(start_alter) + aj
        ea_eff = ra_eff + ej
        return {
            "wert_real": solved_r,
            "wert_nom": solved_r * infl_s,
            "wert_nom_ende": solved_r * infl_e,
            "erreichbar": erreichbar,
            "sparrate_eff": spar_v,
            "rente_eff": solved_r,
            "rest_eff_real": rest_v,
            "rest_eff_nom": rest_v * infl_e,
            "anspar_eff": aj,
            "entnahme_eff": ej,
            "renten_alter_eff": ra_eff,
            "end_alter_eff": ea_eff,
            "tie_breaker": solved_r,
            "status": (
                f"Hält {ej} J. bis Alter {ea_eff} (Rest {_fmt_eur(rest_v)} real)"
                if erreichbar
                else f"Ziel-Restvermögen ({_fmt_eur(rest_v)}) auch bei 0 € Rente nicht erreichbar"
            ),
        }

    if ziel_var == "sparrate":
        def _ok_s(s_try: float) -> bool:
            e = _simuliere_det_einzel(
                strat, feste_rendite_pa, aj, ej, start_alter, s_try, rent_v, makro, steuer, kosten, auszahlung
            )
            return _ist_det_erfuellt(e, strat, rest_v, auszahlung)

        if warm_guess is not None and warm_guess > 25.0:
            lo_s = max(10.0, warm_guess * 0.78)
            hi_s = min(40_000.0, warm_guess * 1.25)
            while _ok_s(lo_s) and lo_s > 10.0:
                hi_s = lo_s
                lo_s = max(10.0, lo_s * 0.60)
            while (not _ok_s(hi_s)) and hi_s < 40_000.0:
                lo_s = hi_s
                hi_s = min(40_000.0, hi_s * 1.60)
        else:
            lo_s, hi_s = 10.0, max(500.0, rent_v * 0.45)
            while (not _ok_s(hi_s)) and hi_s < 40_000.0:
                lo_s = hi_s
                hi_s = min(40_000.0, hi_s * 1.8)
        erreichbar = _ok_s(hi_s)
        if erreichbar:
            for _ in range(n_bisect):
                mid = 0.5 * (lo_s + hi_s)
                if _ok_s(mid):
                    hi_s = mid
                else:
                    lo_s = mid
            solved_s = float(hi_s)
        else:
            solved_s = None

        spar_dyn_ende = (1.0 + makro.dynamik_sparrate_pa) ** aj
        infl_e = (1.0 + makro.inflation_pa) ** (aj + ej)
        ra_eff = int(start_alter) + aj
        ea_eff = ra_eff + ej
        return {
            "wert_real": solved_s,
            "wert_nom": solved_s,
            "wert_nom_ende": (solved_s * spar_dyn_ende) if solved_s is not None else None,
            "erreichbar": erreichbar,
            "sparrate_eff": solved_s if solved_s is not None else spar_v,
            "rente_eff": rent_v,
            "rest_eff_real": rest_v,
            "rest_eff_nom": rest_v * infl_e,
            "anspar_eff": aj,
            "entnahme_eff": ej,
            "renten_alter_eff": ra_eff,
            "end_alter_eff": ea_eff,
            "tie_breaker": -(solved_s if solved_s is not None else 1e9),
            "status": (
                f"Finanziert {_fmt_eur(rent_v)}/M. über {ej} J. (bis Alter {ea_eff}, Rest {_fmt_eur(rest_v)})"
                if erreichbar
                else "> 40.000 €/M. (nicht realistisch erreichbar)"
            ),
        }

    if ziel_var == "rest":
        e = _simuliere_det_einzel(
            strat, feste_rendite_pa, aj, ej, start_alter, spar_v, rent_v, makro, steuer, kosten, auszahlung
        )
        ra_eff = int(start_alter) + aj
        ea_eff = ra_eff + ej
        rest_r = float(e["rest_netto_real"])
        rest_n = float(e["rest_netto_nom"])
        em = e["erschoepft_monat"]
        erreichbar = (em is None) and (e["wunschrente_unterdeckt_monat"] is None)
        if e.get("ist_verrentet") and auszahlung.verrentungsquote >= 0.999 and strat != "Hybrid (Altersvorsorgedepot und ETF)":
            st_txt = f"100 % verrentet ab Alter {e['verrentung_alter_eff']} (0 € liquides Restkapital, lebenslange Rente)"
        elif em is not None:
            st_txt = f"Kapital erschöpft nach {_fmt_num(em / 12.0, 1)} J. (Alter {ra_eff + int(em // 12)})"
        else:
            st_txt = f"Durchgehalten bis Alter {ea_eff} | Restvermögen {_fmt_eur(rest_r)} real"
        return {
            "wert_real": rest_r,
            "wert_nom": rest_n,
            "wert_nom_ende": rest_n,
            "erreichbar": erreichbar,
            "sparrate_eff": spar_v,
            "rente_eff": rent_v,
            "rest_eff_real": rest_r,
            "rest_eff_nom": rest_n,
            "anspar_eff": aj,
            "entnahme_eff": ej,
            "renten_alter_eff": ra_eff,
            "end_alter_eff": ea_eff,
            "tie_breaker": rest_r + 1e-6 * float(e["gesamt_netto_real"]),
            "status": st_txt,
        }

    if ziel_var == "entnahme":
        max_entn = 65
        e = _simuliere_det_einzel(
            strat, feste_rendite_pa, aj, max_entn, start_alter, spar_v, rent_v,
            makro, steuer, kosten, auszahlung, record_monthly_full=True,
        )
        ra_eff = int(start_alter) + aj
        n_anspar_m = aj * 12
        ist_voll_lr = bool(
            e.get("ist_verrentet")
            and auszahlung.verrentungsquote >= 0.999
            and strat != "Hybrid (Altersvorsorgedepot und ETF)"
        )
        if ist_voll_lr:
            if e["wunschrente_unterdeckt_monat"] is None:
                dauer_j = float(max_entn)
                dauerhaft = True
                st_txt = f"Lebenslang gedeckt (≥ {max_entn} J., 100 % Leibrente)"
            else:
                m_u = int(e["wunschrente_unterdeckt_monat"])
                dauer_j = m_u / 12.0
                dauerhaft = False
                st_txt = f"Wunschrente gedeckt für {_fmt_num(dauer_j, 1)} J. (bis Alter {ra_eff + int(dauer_j)})"
        else:
            m_netto = e["m_netto_real"][n_anspar_m:]
            m_fail = max_entn * 12
            if e["erschoepft_monat"] is not None:
                m_fail = min(m_fail, int(e["erschoepft_monat"]))
            if e["wunschrente_unterdeckt_monat"] is not None:
                m_fail = min(m_fail, int(e["wunschrente_unterdeckt_monat"]))
            if rest_v > 1e-6:
                below = np.flatnonzero(m_netto < rest_v - 1e-6)
                if len(below) > 0:
                    m_fail = min(m_fail, int(below[0]))
            dauer_j = max(0.0, float(m_fail) / 12.0)
            dauerhaft = (m_fail >= max_entn * 12)
            if dauerhaft:
                st_txt = f"≥ {max_entn} J. (dauerhaft tragfähig bis Alter {ra_eff + max_entn}+)"
            else:
                st_txt = f"Reicht {_fmt_num(dauer_j, 1)} J. (bis Alter {ra_eff + int(round(dauer_j))})"

        ej_int = max(1, min(65, int(np.floor(dauer_j + 1e-9))))
        infl_e = (1.0 + makro.inflation_pa) ** (aj + ej_int)
        return {
            "wert_real": dauer_j,
            "wert_nom": dauer_j,
            "wert_nom_ende": dauer_j,
            "erreichbar": dauer_j >= 1.0,
            "dauerhaft": dauerhaft,
            "sparrate_eff": spar_v,
            "rente_eff": rent_v,
            "rest_eff_real": rest_v,
            "rest_eff_nom": rest_v * infl_e,
            "anspar_eff": aj,
            "entnahme_eff": ej_int,
            "renten_alter_eff": ra_eff,
            "end_alter_eff": ra_eff + ej_int,
            "tie_breaker": dauer_j + 1e-9 * float(e["rest_netto_real"]),
            "status": st_txt,
        }

    # ziel_var == "anspar" (kuerzeste Anspardauer in Jahren, um `ej` Jahre Wunschrente + `rest_v` zu schaffen)
    max_anspar = 65

    def _ok_a(a_try: int) -> Tuple[bool, float]:
        e = _simuliere_det_einzel(
            strat, feste_rendite_pa, a_try, ej, start_alter, spar_v, rent_v, makro, steuer, kosten, auszahlung
        )
        return _ist_det_erfuellt(e, strat, rest_v, auszahlung), float(e["rest_netto_real"])

    ok_max, rest_at_max = _ok_a(max_anspar)
    if not ok_max:
        return {
            "wert_real": None,
            "wert_nom": None,
            "wert_nom_ende": None,
            "erreichbar": False,
            "sparrate_eff": spar_v,
            "rente_eff": rent_v,
            "rest_eff_real": rest_v,
            "rest_eff_nom": rest_v * ((1.0 + makro.inflation_pa) ** (max_anspar + ej)),
            "anspar_eff": max_anspar,
            "entnahme_eff": ej,
            "renten_alter_eff": int(start_alter) + max_anspar,
            "end_alter_eff": int(start_alter) + max_anspar + ej,
            "tie_breaker": -1e9 + rest_at_max * 1e-6,
            "status": f"> {max_anspar} J. Sparzeit nötig (nicht erreichbar)",
        }

    lo_a, hi_a = 1, max_anspar
    best_rest_at_hi = rest_at_max
    if warm_guess is not None and 2 <= int(round(warm_guess)) <= max_anspar - 1:
        g_a = int(round(warm_guess))
        ok_g, r_g = _ok_a(g_a)
        if ok_g:
            hi_a = g_a
            best_rest_at_hi = r_g
            lo_a = max(1, g_a - 10)
            while lo_a > 1:
                ok_l, r_l = _ok_a(lo_a)
                if not ok_l:
                    break
                hi_a = lo_a
                best_rest_at_hi = r_l
                lo_a = max(1, lo_a - 10)
        else:
            lo_a = g_a
            hi_a = min(max_anspar, g_a + 10)
            while hi_a < max_anspar:
                ok_h, r_h = _ok_a(hi_a)
                if ok_h:
                    best_rest_at_hi = r_h
                    break
                lo_a = hi_a
                hi_a = min(max_anspar, hi_a + 10)

    while lo_a < hi_a:
        mid = (lo_a + hi_a) // 2
        ok_m, r_m = _ok_a(mid)
        if ok_m:
            hi_a = mid
            best_rest_at_hi = r_m
        else:
            lo_a = mid + 1

    ra_eff = int(start_alter) + hi_a
    ea_eff = ra_eff + ej
    infl_e = (1.0 + makro.inflation_pa) ** (hi_a + ej)
    return {
        "wert_real": float(hi_a),
        "wert_nom": float(hi_a),
        "wert_nom_ende": float(hi_a),
        "erreichbar": True,
        "sparrate_eff": spar_v,
        "rente_eff": rent_v,
        "rest_eff_real": rest_v,
        "rest_eff_nom": rest_v * infl_e,
        "anspar_eff": int(hi_a),
        "entnahme_eff": ej,
        "renten_alter_eff": ra_eff,
        "end_alter_eff": ea_eff,
        "tie_breaker": -float(hi_a) + best_rest_at_hi * 1e-9,
        "status": f"Rente ab Alter {ra_eff} ({hi_a} J. Sparen → {ej} J. Rente bis Alter {ea_eff})",
    }


def _waehle_bestes_produkt_aus_map(
    erg_map: Dict[str, Dict[str, Any]], ziel_var: str
) -> str:
    besser = SCHNELLRECHNER_VARS[ziel_var]["besser"]
    erreichbare = [s for s in STRATEGIEN_REIHENFOLGE if erg_map[s]["erreichbar"] and erg_map[s]["wert_real"] is not None]
    pool = erreichbare if erreichbare else list(STRATEGIEN_REIHENFOLGE)
    if besser == "hoch":
        return max(pool, key=lambda s: (erg_map[s]["wert_real"] if erg_map[s]["wert_real"] is not None else -1e18, erg_map[s]["tie_breaker"]))
    return min(pool, key=lambda s: (erg_map[s]["wert_real"] if erg_map[s]["wert_real"] is not None else 1e18, -erg_map[s]["tie_breaker"]))


def berechne_det_schnellrechner_1ziel(
    ziel_var: str,
    feste_rendite_pa: float,
    start_alter: int,
    anspar_j: int,
    entn_j: int,
    sparrate_real: float,
    rente_real: float,
    ziel_rest_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
) -> Dict[str, Any]:
    """Loest eine einzelne gewaehlte Zielgroesse fuer alle 5 Strategien deterministisch auf."""
    erg_map: Dict[str, Dict[str, Any]] = {}
    warm: Optional[float] = None
    for s in STRATEGIEN_REIHENFOLGE:
        r_s = _loese_det_variable_fuer_strategie(
            s, ziel_var, feste_rendite_pa, start_alter, anspar_j, entn_j,
            sparrate_real, rente_real, ziel_rest_real, makro, steuer, kosten, auszahlung,
            warm_guess=warm, n_bisect=12,
        )
        erg_map[s] = r_s
        if r_s["erreichbar"] and r_s["wert_real"] is not None:
            warm = float(r_s["wert_real"])

    best_s = _waehle_bestes_produkt_aus_map(erg_map, ziel_var)
    besser = SCHNELLRECHNER_VARS[ziel_var]["besser"]
    sorted_strats = sorted(
        STRATEGIEN_REIHENFOLGE,
        key=lambda s: (
            (erg_map[s]["wert_real"] if erg_map[s]["wert_real"] is not None else (-1e18 if besser == "hoch" else 1e18)),
            erg_map[s]["tie_breaker"],
        ),
        reverse=(besser == "hoch"),
    )

    rows_real = []
    rows_nom = []
    v_meta = SCHNELLRECHNER_VARS[ziel_var]
    for s in sorted_strats:
        d = erg_map[s]
        wr = d["wert_real"]
        wn = d["wert_nom"]
        if ziel_var in ("rente", "sparrate", "rest"):
            val_r_disp = round(wr) if wr is not None else None
            val_n_disp = round(wn) if wn is not None else None
        else:
            val_r_disp = round(wr, 1) if wr is not None else None
            val_n_disp = val_r_disp

        rows_real.append({
            "Produkt": s + (" (Bestes Produkt)" if s == best_s else ""),
            f"Aufgelöst: {v_meta['kurz']} ({v_meta['einheit_real']})": val_r_disp,
            "Start-Sparrate (€/M., real)": round(d["sparrate_eff"]) if d["erreichbar"] else None,
            "Monatsrente (€/M., real)": round(d["rente_eff"]) if d["erreichbar"] else None,
            "Rentenbeginn": f"Alter {d['renten_alter_eff']} ({d['anspar_eff']} J.)",
            "Rentenbezugszeit": f"{d['entnahme_eff']} J. (bis Alter {d['end_alter_eff']})",
            "Einordnung": d["status"],
        })
        rows_nom.append({
            "Produkt": s + (" (Bestes Produkt)" if s == best_s else ""),
            f"Aufgelöst: {v_meta['kurz']} ({v_meta['einheit_nom']})": val_n_disp,
            "Start-Sparrate (€/M., Start)": round(d["sparrate_eff"]) if d["erreichbar"] else None,
            "Rentenbeginn": f"Alter {d['renten_alter_eff']} ({d['anspar_eff']} J.)",
            "Rentenbezugszeit": f"{d['entnahme_eff']} J. (bis Alter {d['end_alter_eff']})",
            "Einordnung": d["status"],
        })

    return {
        "ziel_var": ziel_var,
        "ergebnisse": erg_map,
        "sorted_strats": sorted_strats,
        "best_strategie": best_s,
        "df_real": pd.DataFrame(rows_real),
        "df_nom": pd.DataFrame(rows_nom),
        "feste_rendite_pa": feste_rendite_pa,
        "start_alter": int(start_alter),
        "anspar_j": int(anspar_j),
        "entn_j": int(entn_j),
        "sparrate_real": float(sparrate_real),
        "rente_real": float(rente_real),
        "ziel_rest_real": float(ziel_rest_real),
    }


def _baue_2ziel_grid(
    ziel_1: str, basis_wert: float, start_alter: int, anspar_fix: int
) -> List[float]:
    """Erzeugt 5 saubere, praxisnahe Stuetzpunkte rund um den aktuellen Wert fuer Zielgroesse 1."""
    if ziel_1 == "sparrate":
        c = max(100.0, float(basis_wert))
        raw = [c * f for f in (0.5, 0.75, 1.0, 1.4, 1.8)]
        pts = sorted(set(max(50.0, round(v / 25.0) * 25.0) for v in raw))
        return pts
    if ziel_1 == "rente":
        c = max(400.0, float(basis_wert))
        raw = [c * f for f in (0.55, 0.75, 1.0, 1.3, 1.6)]
        pts = sorted(set(max(200.0, round(v / 50.0) * 50.0) for v in raw))
        return pts
    if ziel_1 == "rest":
        top = max(300_000.0, float(basis_wert) * 2.0)
        step = max(25_000.0, round((top / 4.0) / 25_000.0) * 25_000.0)
        return [float(k * step) for k in range(5)]
    if ziel_1 == "entnahme":
        c = max(10, min(55, int(round(basis_wert))))
        lo = max(10, c - 14)
        hi = min(60, max(lo + 16, c + 14))
        arr = np.linspace(lo, hi, 5)
        return sorted(set(float(int(round(v))) for v in arr))
    # anspar
    c = max(10, min(55, int(round(basis_wert))))
    lo = max(10, c - 10)
    hi = min(55, max(lo + 12, c + 8))
    arr = np.linspace(lo, hi, 5)
    return sorted(set(float(int(round(v))) for v in arr))


def berechne_det_schnellrechner_2ziele(
    ziel_1: str,
    ziel_2: str,
    x_grid_vals: Tuple[float, ...],
    feste_rendite_pa: float,
    start_alter: int,
    anspar_j: int,
    entn_j: int,
    sparrate_real: float,
    rente_real: float,
    ziel_rest_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
) -> Dict[str, Any]:
    """
    Loest ein Paar aus zwei Zielgroessen (ziel_1 auf X-Achse, ziel_2 auf Y-Achse) ueber alle 5 Strategien.
    Nutzt Warm-Start entlang der X-Kurve fuer hohe Geschwindigkeit bei exakter Verifikation.
    """
    x_vals = [float(x) for x in x_grid_vals]
    y_real_by_strat: Dict[str, List[Optional[float]]] = {s: [] for s in STRATEGIEN_REIHENFOLGE}
    y_nom_by_strat: Dict[str, List[Optional[float]]] = {s: [] for s in STRATEGIEN_REIHENFOLGE}
    best_per_x: List[str] = []
    warm_by_strat: Dict[str, Optional[float]] = {s: None for s in STRATEGIEN_REIHENFOLGE}

    for xv in x_vals:
        aj_c = int(round(xv)) if ziel_1 == "anspar" else int(anspar_j)
        ej_c = int(round(xv)) if ziel_1 == "entnahme" else int(entn_j)
        sp_c = float(xv) if ziel_1 == "sparrate" else float(sparrate_real)
        rt_c = float(xv) if ziel_1 == "rente" else float(rente_real)
        rs_c = float(xv) if ziel_1 == "rest" else float(ziel_rest_real)

        point_map: Dict[str, Dict[str, Any]] = {}
        prev_x = x_vals[len(best_per_x) - 1] if len(best_per_x) > 0 else None
        for s in STRATEGIEN_REIHENFOLGE:
            wg = warm_by_strat[s]
            if wg is not None and prev_x is not None and prev_x > 1e-6 and (ziel_1, ziel_2) in {("sparrate", "rente"), ("rente", "sparrate")}:
                wg = max(20.0, wg * (xv / prev_x))
            r_s = _loese_det_variable_fuer_strategie(
                s, ziel_2, feste_rendite_pa, start_alter, aj_c, ej_c,
                sp_c, rt_c, rs_c, makro, steuer, kosten, auszahlung,
                warm_guess=wg, n_bisect=7,
            )
            point_map[s] = r_s
            y_real_by_strat[s].append(r_s["wert_real"])
            y_nom_by_strat[s].append(r_s["wert_nom"])
            if r_s["erreichbar"] and r_s["wert_real"] is not None:
                warm_by_strat[s] = float(r_s["wert_real"])
        best_per_x.append(_waehle_bestes_produkt_aus_map(point_map, ziel_2))

    # Formatiere Vergleichstabellen
    m1 = SCHNELLRECHNER_VARS[ziel_1]
    m2 = SCHNELLRECHNER_VARS[ziel_2]
    rows_real = []
    rows_nom = []
    for i_x, xv in enumerate(x_vals):
        if ziel_1 == "anspar":
            x_lbl = f"{int(round(xv))} J. (ab Alter {int(start_alter) + int(round(xv))})"
        elif ziel_1 == "entnahme":
            x_lbl = f"{int(round(xv))} J. (bis Alter {int(start_alter) + int(anspar_j) + int(round(xv))})"
        else:
            x_lbl = _fmt_eur(xv)

        rr: Dict[str, Any] = {f"{m1['kurz']} ({m1['einheit_real']})": x_lbl}
        rn: Dict[str, Any] = {f"{m1['kurz']} ({m1['einheit_real']})": x_lbl}
        for s in STRATEGIEN_REIHENFOLGE:
            vr = y_real_by_strat[s][i_x]
            vn = y_nom_by_strat[s][i_x]
            if ziel_2 in ("rente", "sparrate", "rest"):
                rr[s] = round(vr) if vr is not None else None
                rn[s] = round(vn) if vn is not None else None
            else:
                rr[s] = round(vr, 1) if vr is not None else None
                rn[s] = round(vn, 1) if vn is not None else None
        rr["Bestes Produkt"] = best_per_x[i_x]
        rn["Bestes Produkt"] = best_per_x[i_x]
        rows_real.append(rr)
        rows_nom.append(rn)

    return {
        "ziel_1": ziel_1,
        "ziel_2": ziel_2,
        "x_vals": x_vals,
        "y_real_by_strat": y_real_by_strat,
        "y_nom_by_strat": y_nom_by_strat,
        "best_per_x": best_per_x,
        "df_real": pd.DataFrame(rows_real),
        "df_nom": pd.DataFrame(rows_nom),
        "feste_rendite_pa": feste_rendite_pa,
        "start_alter": int(start_alter),
        "anspar_j": int(anspar_j),
        "entn_j": int(entn_j),
        "sparrate_real": float(sparrate_real),
        "rente_real": float(rente_real),
        "ziel_rest_real": float(ziel_rest_real),
    }


def _generiere_bootstrap_pfade_kalibriert(
    kurse_m: pd.Series,
    anspar_jahre: int,
    entnahme_jahre: int,
    n_pfade: int,
    block_monate: int,
    seed: int,
    kalibrierung: BootstrapKalibrierung,
) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """
    Kapitalmarkt-realistischer Block-Bootstrap (Version 12):
    1. Stationary Circular Block Bootstrap (Politis & Romano 1994) ohne Randverzerrung (Edge-Bias)
       mit geometrisch verteilten Blocklaengen.
    2. Volatilitaets-Regime-Kopplung an Blocknaehten: erhaelt Krisen- und Volatilitaetscluster organisch
       ueber Blockgrenzen hinweg und bewahrt exakt die historische Regime-Haeufigkeit.
    3. Geschichtete Bayesianische Drift-Unsicherheit (Quasi-Monte-Carlo-Schichtung): verhindert
       Zufalls-Bias des Medians bei 50-200 Pfaden und bildet echte Unsicherheit ueber künftige Dekaden ab.
    4. Startbewertungs-Normalisierung (CAPE-Effekt): daempft die ersten 10 Jahre leicht staerker ab
       und klingt danach glatt auf das langfristige Gleichgewicht ab.
    5. Asymmetrischer Bewertungskorridor: bremst extreme Blasen (> +30 % Log-Abweichung ueber Trend),
       laesst tiefe Krisen und verlorene Jahrzehnte aber realistisch bestehen.
    6. Optionales USD/EUR-Wechselkursrisiko (mean-reverting OU-Prozess mit Krisen-Korrelation).
    7. Optionaler Sequence-of-Returns-Stresstest direkt zum Rentenbeginn.
    """
    m_vals = kurse_m.to_numpy()
    m_ret = m_vals[1:] / m_vals[:-1]
    log_ret = np.log(m_ret)
    n_hist = len(log_ret)
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12

    _m_idx_b = np.arange(n_tot_m + 1, dtype=np.int64)
    s_years = 2025 + (_m_idx_b // 12)
    s_months = 1 + (_m_idx_b % 12)
    rng = np.random.default_rng(seed)

    base_mu_m = float(np.mean(log_ret))
    base_sd_m = max(1e-6, float(np.std(log_ret)))
    target_mu_m = base_mu_m - np.log(1.0 + max(0.0, kalibrierung.drift_daempfung_pa)) / 12.0
    kappa_m = kalibrierung.mean_reversion_staerke_pa / 12.0
    p_new_block = 1.0 / max(1.0, float(block_monate))

    # Volatilitaets-Regime (6-Monats-Zirkular-Volatilitaet -> oberstes Quartil = Stress-Regime)
    ext_ret = np.concatenate([log_ret[-5:], log_ret])
    try:
        from numpy.lib.stride_tricks import sliding_window_view
        roll_vol = np.std(sliding_window_view(ext_ret, 6), axis=1)
    except Exception:
        roll_vol = np.array([float(np.std(ext_ret[k : k + 6])) for k in range(n_hist)], dtype=float)
    vol_thresh = float(np.percentile(roll_vol, 75))
    stress_mask = roll_vol >= vol_thresh
    stress_idx = np.flatnonzero(stress_mask)
    calm_idx = np.flatnonzero(~stress_mask)
    # Stationaere Uebergangswahrscheinlichkeiten (erhalten exakt p_stress = 25 %, p_calm = 75 %):
    # P(Stress -> Stress) = 0.40 => P(Calm -> Stress) = (0.25 - 0.25*0.40)/0.75 = 0.20 => P(Calm -> Calm) = 0.80
    # Verhindert unrealistische Doppel-Verkettung mehrjaehriger 36-Monats-Crashbloecke.
    p_stress_stay = 0.40
    p_calm_to_stress = 0.20
    hat_regime = bool(kalibrierung.regime_kopplung_aktiv and len(stress_idx) >= 6 and len(calm_idx) >= 6)

    # Geschichtete Bayesianische Drift-Ziehung (varianzreduziert, perfekt zentriert)
    if kalibrierung.drift_unsicherheit_pa > 0.0:
        sd_d = kalibrierung.drift_unsicherheit_pa
        if kalibrierung.geschichteter_drift:
            u_strat = (np.arange(n_pfade, dtype=float) + rng.random(n_pfade)) / float(n_pfade)
            rng.shuffle(u_strat)
            z_drift = _norm_ppf_approx(u_strat)
        else:
            z_drift = rng.normal(0.0, 1.0, size=n_pfade)
        drift_offsets_pa = np.clip(z_drift * sd_d, -2.2 * sd_d, 2.2 * sd_d)
    else:
        drift_offsets_pa = np.zeros(n_pfade, dtype=float)

    # Front-geladene Startbewertungs-Normalisierung (klingt ueber 10 Jahre linear auf 0 ab)
    val_drag_m = np.zeros(n_tot_m, dtype=float)
    if kalibrierung.startbewertung_normalisierung_pa > 0.0:
        n_norm = min(120, n_tot_m)
        t_norm = np.arange(n_norm, dtype=float)
        # Mittelwert ueber 10 Jahre entspricht 50 % des Start-Drags (im 1. Jahr voll, im 10. Jahr 0)
        val_drag_m[:n_norm] = (np.log(1.0 + kalibrierung.startbewertung_normalisierung_pa) / 12.0) * (1.0 - t_norm / 120.0)

    # Parameter fuer USD/EUR-Wechselkurs-OU-Prozess (Halbwertszeit ~6 Jahre, rho_eq_fx ~ -0,15)
    phi_fx = float(np.exp(-np.log(2.0) / 72.0))
    sigma_fx_m = max(0.0, kalibrierung.fx_vola_pa) / np.sqrt(12.0)
    rho_fx = -0.15
    rho_fx_orth = float(np.sqrt(1.0 - rho_fx * rho_fx))

    n_blocks_fix = int(np.ceil(n_tot_m / max(1, block_monate)))
    paths = np.empty((n_pfade, n_tot_m + 1), dtype=float)

    for idx in range(n_pfade):
        if kalibrierung.stationaerer_block_bootstrap:
            idx_seq = np.empty(n_tot_m, dtype=np.int64)
            u_jump = rng.random(n_tot_m)
            u_reg = rng.random(n_tot_m)
            pos = int(rng.integers(0, n_hist))
            idx_seq[0] = pos
            for t in range(1, n_tot_m):
                if u_jump[t] < p_new_block:
                    if hat_regime:
                        in_stress = bool(stress_mask[pos])
                        go_stress = (u_reg[t] < p_stress_stay) if in_stress else (u_reg[t] < p_calm_to_stress)
                        pool = stress_idx if go_stress else calm_idx
                        pos = int(pool[rng.integers(0, len(pool))])
                    else:
                        pos = int(rng.integers(0, n_hist))
                else:
                    pos = (pos + 1) % n_hist
                idx_seq[t] = pos
            raw_sampled = log_ret[idx_seq]
        else:
            if hat_regime:
                idx_list: List[np.ndarray] = []
                pos = int(rng.integers(0, n_hist))
                for _ in range(n_blocks_fix):
                    blk = (pos + np.arange(block_monate, dtype=np.int64)) % n_hist
                    idx_list.append(blk)
                    end_pos = int(blk[-1])
                    in_stress = bool(stress_mask[end_pos])
                    go_stress = (rng.random() < p_stress_stay) if in_stress else (rng.random() < p_calm_to_stress)
                    pool = stress_idx if go_stress else calm_idx
                    pos = int(pool[rng.integers(0, len(pool))])
                idx_seq = np.concatenate(idx_list)[:n_tot_m]
            else:
                starts = rng.integers(0, n_hist, size=n_blocks_fix)
                offsets = np.arange(block_monate, dtype=np.int64)
                idx_seq = ((starts[:, None] + offsets[None, :]) % n_hist).ravel()[:n_tot_m]
            raw_sampled = log_ret[idx_seq]

        path_mu_m = target_mu_m + float(drift_offsets_pa[idx]) / 12.0
        sampled_log = raw_sampled + (path_mu_m - base_mu_m) - val_drag_m

        # Optionaler Sequence-of-Returns-Stresstest direkt zu Rentenbeginn
        if kalibrierung.rentenstart_stresstest.startswith("-30 %") and n_anspar_m < n_tot_m:
            s_end = min(n_tot_m, n_anspar_m + 12)
            sampled_log[n_anspar_m:s_end] += np.log(0.70) / max(1, s_end - n_anspar_m)
        elif kalibrierung.rentenstart_stresstest.startswith("Verlorenes Jahrzehnt") and n_anspar_m < n_tot_m:
            s_end = min(n_tot_m, n_anspar_m + 120)
            sampled_log[n_anspar_m:s_end] -= np.log(1.055) / 12.0

        # Ausgewogener Bewertungskorridor (daempft extreme Blasen sanft, laesst Krisen realistisch bestehen)
        log_p = np.empty(n_tot_m + 1, dtype=float)
        log_p[0] = 0.0
        if kalibrierung.mean_reversion_aktiv:
            band = 0.35
            cum_val_drag = np.concatenate([[0.0], np.cumsum(val_drag_m)])
            for t in range(n_tot_m):
                trend_t = path_mu_m * t - cum_val_drag[t]
                dev = log_p[t] - trend_t
                if dev > band:
                    pull = 0.75 * kappa_m * (dev - band) + 0.10 * kappa_m * band
                elif dev < -band:
                    pull = 0.55 * kappa_m * (dev + band) - 0.10 * kappa_m * band
                else:
                    pull = 0.10 * kappa_m * dev
                log_p[t + 1] = log_p[t] + sampled_log[t] - pull
        else:
            log_p[1:] = np.cumsum(sampled_log)

        # Optionales USD/EUR-Wechselkursrisiko (mean-reverting OU-Prozess)
        if kalibrierung.fx_risiko_aktiv and sigma_fx_m > 0.0:
            z_eq = (raw_sampled - base_mu_m) / base_sd_m
            z_ind = rng.normal(0.0, 1.0, size=n_tot_m)
            fx_shocks = sigma_fx_m * (rho_fx * z_eq + rho_fx_orth * z_ind)
            log_fx = np.empty(n_tot_m + 1, dtype=float)
            log_fx[0] = 0.0
            for t in range(n_tot_m):
                log_fx[t + 1] = float(np.clip(phi_fx * log_fx[t] + fx_shocks[t], -0.55, 0.55))
            paths[idx, :] = 100.0 * np.exp(log_p + log_fx)
        else:
            paths[idx, :] = 100.0 * np.exp(log_p)

    return paths, s_years, s_months


def _berechne_pfad_diagnostik(
    paths: np.ndarray, inflation_pa: float, n_anspar_monate: Optional[int] = None, px_pct: float = 5.0
) -> Dict[str, float]:
    """Berechnet reale Marktdiagnostik inkl. Median- und Px-Pfad-Rendite sowie Rentenstart-Risiko."""
    _, n_pts = paths.shape
    n_m = n_pts - 1
    n_yrs = n_m / 12.0

    cagr_nom = (paths[:, -1] / paths[:, 0]) ** (1.0 / n_yrs) - 1.0
    cagr_real = (1.0 + cagr_nom) / (1.0 + inflation_pa) - 1.0
    q_px = float(np.clip(px_pct, 0.0, 50.0))

    m_log_ret = np.diff(np.log(np.maximum(1e-6, paths)), axis=1)
    vola_pa = np.std(m_log_ret, axis=1) * np.sqrt(12.0)

    running_max = np.maximum.accumulate(paths, axis=1)
    drawdowns = (paths / running_max) - 1.0
    max_dd = np.min(drawdowns, axis=1)  # negativ

    lost_decade_rate = 0.0
    if n_m >= 120:
        infl_10y = (1.0 + inflation_pa) ** 10.0
        ratios_10y = (paths[:, 120:] / paths[:, :-120]) / infl_10y
        lost_decade_rate = float(np.mean(ratios_10y < 1.0) * 100.0)

    # Sequence-of-Returns-Diagnostik: reale 10-Jahres-Rendite direkt ab Rentenbeginn
    sorr_10y_real_med = float(np.median(cagr_real) * 100.0)
    sorr_10y_real_p10 = float(np.percentile(cagr_real, 10) * 100.0)
    if n_anspar_monate is not None and n_anspar_monate < n_m:
        h_m = min(120, n_m - n_anspar_monate)
        h_y = h_m / 12.0
        if h_y >= 1.0:
            r_nom_s = (paths[:, n_anspar_monate + h_m] / paths[:, n_anspar_monate]) ** (1.0 / h_y) - 1.0
            r_real_s = (1.0 + r_nom_s) / (1.0 + inflation_pa) - 1.0
            sorr_10y_real_med = float(np.median(r_real_s) * 100.0)
            sorr_10y_real_p10 = float(np.percentile(r_real_s, 10) * 100.0)

    return {
        "cagr_nom_med": float(np.median(cagr_nom) * 100.0),
        "cagr_nom_p10": float(np.percentile(cagr_nom, 10) * 100.0),
        "cagr_nom_p90": float(np.percentile(cagr_nom, 90) * 100.0),
        "cagr_real_med": float(np.median(cagr_real) * 100.0),
        "cagr_real_p10": float(np.percentile(cagr_real, 10) * 100.0),
        "cagr_real_p90": float(np.percentile(cagr_real, 90) * 100.0),
        "px_pct": q_px,
        "cagr_nom_px": float(np.percentile(cagr_nom, q_px) * 100.0),
        "cagr_real_px": float(np.percentile(cagr_real, q_px) * 100.0),
        "vola_med": float(np.median(vola_pa) * 100.0),
        "max_dd_med": float(np.median(max_dd) * 100.0),
        "max_dd_p10": float(np.percentile(max_dd, 10) * 100.0),
        "lost_decade_pct": lost_decade_rate,
        "sorr_10y_real_med": sorr_10y_real_med,
        "sorr_10y_real_p10": sorr_10y_real_p10,
    }


def berechne_rollierende_analyse(
    kurse_m: pd.Series,
    anspar_jahre: int,
    entnahme_jahre: int,
    schritt_monate: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Dict[str, object]:
    m_vals = kurse_m.to_numpy()
    m_years = kurse_m.index.year.to_numpy()
    m_months = kurse_m.index.month.to_numpy()
    m_dates = kurse_m.index

    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    n_tot_yrs = anspar_jahre + entnahme_jahre

    max_w = len(m_vals) - n_tot_m
    if max_w <= 0:
        raise ValueError(
            f"Die historische Zeitreihe ({len(m_vals) // 12} Jahre) ist kürzer als Anspar- und Entnahmedauer ({n_tot_yrs} Jahre)."
        )

    indices = list(range(0, max_w, max(1, schritt_monate)))
    n_win = len(indices)

    pfade_real = {s: np.zeros((n_win, n_tot_yrs + 1)) for s in STRATEGIEN_REIHENFOLGE}
    pfade_nom = {s: np.zeros((n_win, n_tot_yrs + 1)) for s in STRATEGIEN_REIHENFOLGE}
    pleite_entn = {s: np.zeros((n_win, entnahme_jahre + 1), dtype=bool) for s in STRATEGIEN_REIHENFOLGE}
    yr_eig_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_eig_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_zul_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_zul_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_gzul_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_gzul_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_kzul_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_kzul_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_ers_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_ers_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_aus_r_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    yr_aus_n_m = {s: np.zeros((n_win, n_tot_yrs)) for s in STRATEGIEN_REIHENFOLGE}
    tot_eig_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_eig_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_zul_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_zul_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_gzul_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_gzul_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_kzul_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_kzul_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_ers_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_ers_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_aus_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_aus_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_rst_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_rst_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_ges_r_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    tot_ges_n_m = {s: np.zeros(n_win) for s in STRATEGIEN_REIHENFOLGE}
    rows = []

    for w_i, w in enumerate(indices):
        erg = simuliere_pfad(
            m_vals[w : w + n_tot_m + 1],
            m_years[w : w + n_tot_m + 1],
            m_months[w : w + n_tot_m + 1],
            n_anspar_monate=n_anspar_m,
            start_budget_real=start_budget_real,
            ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter,
            makro=makro, steuer=steuer, kosten=kosten,
            allokation=allokation,
            record_yearly_full=True,
            makro_seed_offset=w_i,
            makro_aktien_kopplung=True,
            auszahlung=auszahlung,
            record_yearly_cashflows=True,
        )
        best_val = max(v["gesamt_netto_real"] for v in erg.values())
        for s in STRATEGIEN_REIHENFOLGE:
            v = erg[s]
            pfade_real[s][w_i, :] = v["yr_netto_real"]
            pfade_nom[s][w_i, :] = v["yr_netto_nom"]
            yr_eig_r_m[s][w_i, :] = v["yr_eigen_real"]
            yr_eig_n_m[s][w_i, :] = v["yr_eigen_nom"]
            yr_zul_r_m[s][w_i, :] = v["yr_zulage_real"]
            yr_zul_n_m[s][w_i, :] = v["yr_zulage_nom"]
            yr_gzul_r_m[s][w_i, :] = v["yr_grundzulage_real"]
            yr_gzul_n_m[s][w_i, :] = v["yr_grundzulage_nom"]
            yr_kzul_r_m[s][w_i, :] = v["yr_kinderzulage_real"]
            yr_kzul_n_m[s][w_i, :] = v["yr_kinderzulage_nom"]
            yr_ers_r_m[s][w_i, :] = v["yr_erstattung_real"]
            yr_ers_n_m[s][w_i, :] = v["yr_erstattung_nom"]
            yr_aus_r_m[s][w_i, :] = v["yr_ausz_real"]
            yr_aus_n_m[s][w_i, :] = v["yr_ausz_nom"]
            tot_eig_r_m[s][w_i] = v["eigen_real"]
            tot_eig_n_m[s][w_i] = v["eigen_nom"]
            tot_zul_r_m[s][w_i] = v["zulagen_real"]
            tot_zul_n_m[s][w_i] = v["zulagen_nom"]
            tot_gzul_r_m[s][w_i] = v["grundzulagen_real"]
            tot_gzul_n_m[s][w_i] = v["grundzulagen_nom"]
            tot_kzul_r_m[s][w_i] = v["kinderzulagen_real"]
            tot_kzul_n_m[s][w_i] = v["kinderzulagen_nom"]
            tot_ers_r_m[s][w_i] = v["erstattung_real"]
            tot_ers_n_m[s][w_i] = v["erstattung_nom"]
            tot_aus_r_m[s][w_i] = v["kum_entn_real"]
            tot_aus_n_m[s][w_i] = v["kum_entn_nom"]
            tot_rst_r_m[s][w_i] = v["rest_netto_real"]
            tot_rst_n_m[s][w_i] = v["rest_netto_nom"]
            tot_ges_r_m[s][w_i] = v["gesamt_netto_real"]
            tot_ges_n_m[s][w_i] = v["gesamt_netto_nom"]
            em = v["erschoepft_monat"]
            if em is not None:
                pleite_entn[s][w_i, :] = (np.arange(entnahme_jahre + 1) * 12) > em
            rows.append({
                "Startdatum": m_dates[w],
                "Strategie": s,
                "Rentenbeg_Real": v["rentenbeg_netto_real"],
                "Rentenbeg_Nom": v["rentenbeg_netto_nom"],
                "Kum_Entn_Real": v["kum_entn_real"],
                "Kum_Entn_Nom": v["kum_entn_nom"],
                "Rest_Netto_Real": v["rest_netto_real"],
                "Rest_Netto_Nom": v["rest_netto_nom"],
                "Gesamt_Netto_Real": v["gesamt_netto_real"],
                "Gesamt_Netto_Nom": v["gesamt_netto_nom"],
                "Pleite": em is not None,
                "Gewinner": np.isclose(v["gesamt_netto_real"], best_val, rtol=1e-6),
                "Leibrente_Real": v["leibrente_real"] if v["leibrente_real"] is not None else np.nan,
                "Leibrente_Nom": v["leibrente_nom"] if v["leibrente_nom"] is not None else np.nan,
            })

    roh = pd.DataFrame(rows)

    def _agg_summary(is_real: bool) -> pd.DataFrame:
        g_col = "Gesamt_Netto_Real" if is_real else "Gesamt_Netto_Nom"
        e_col = "Kum_Entn_Real" if is_real else "Kum_Entn_Nom"
        rs_col = "Rest_Netto_Real" if is_real else "Rest_Netto_Nom"
        r_col = "Rentenbeg_Real" if is_real else "Rentenbeg_Nom"
        l_col = "Leibrente_Real" if is_real else "Leibrente_Nom"
        df_s = (
            roh.groupby("Strategie", sort=False)
            .agg(
                median_g=(g_col, "median"),
                mean_g=(g_col, "mean"),
                min_g=(g_col, "min"),
                p10_g=(g_col, lambda s: np.percentile(s, 10)),
                p90_g=(g_col, lambda s: np.percentile(s, 90)),
                max_g=(g_col, "max"),
                med_entn=(e_col, "median"),
                med_rest=(rs_col, "median"),
                pleite=("Pleite", lambda s: 100.0 * s.mean()),
                sieg=("Gewinner", lambda s: 100.0 * s.mean()),
                med_r=(r_col, "median"),
                med_l=(l_col, "median"),
            )
            .sort_values("median_g", ascending=False)
            .reset_index()
        )
        df_s.columns = [
            "Strategie",
            "Median Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "Mittelwert Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "Minimum Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "10. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "90. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "Maximum Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)",
            "Median kumulierte Netto-Auszahlungen (Euro)",
            "Median Netto-Endvermögen am Laufzeitende (Euro)",
            "Pleitewahrscheinlichkeit (Prozent)",
            "Siegquote über alle Zeitfenster (Prozent)",
            "Median Kapital zu Rentenbeginn nach Steuern (Euro)",
            "Median Start-Leibrente pro Monat nach Steuern (Euro)",
        ]
        for c in df_s.columns[1:]:
            df_s[c] = df_s[c].round(1 if "Prozent" in c else 0)
        return df_s

    pleite_kurve = pd.DataFrame(
        {s: 100.0 * pleite_entn[s].mean(axis=0) for s in STRATEGIEN_REIHENFOLGE},
        index=np.arange(0, entnahme_jahre + 1),
    )

    cf_summary_real: Dict[str, Dict[str, Any]] = {}
    cf_summary_nom: Dict[str, Dict[str, Any]] = {}
    for s in STRATEGIEN_REIHENFOLGE:
        cf_summary_real[s] = {
            "eigen": float(np.median(tot_eig_r_m[s])),
            "zulagen": float(np.median(tot_zul_r_m[s])),
            "grundzulagen": float(np.median(tot_gzul_r_m[s])),
            "kinderzulagen": float(np.median(tot_kzul_r_m[s])),
            "erstattung": float(np.median(tot_ers_r_m[s])),
            "kum_entn": float(np.median(tot_aus_r_m[s])),
            "rest_netto": float(np.median(tot_rst_r_m[s])),
            "gesamt_netto": float(np.median(tot_ges_r_m[s])),
            "yr_eigen": np.median(yr_eig_r_m[s], axis=0),
            "yr_zulage": np.median(yr_zul_r_m[s], axis=0),
            "yr_grundzulage": np.median(yr_gzul_r_m[s], axis=0),
            "yr_kinderzulage": np.median(yr_kzul_r_m[s], axis=0),
            "yr_erstattung": np.median(yr_ers_r_m[s], axis=0),
            "yr_ausz": np.median(yr_aus_r_m[s], axis=0),
            "yr_ausz_p10": np.percentile(yr_aus_r_m[s], 10, axis=0),
        }
        cf_summary_nom[s] = {
            "eigen": float(np.median(tot_eig_n_m[s])),
            "zulagen": float(np.median(tot_zul_n_m[s])),
            "grundzulagen": float(np.median(tot_gzul_n_m[s])),
            "kinderzulagen": float(np.median(tot_kzul_n_m[s])),
            "erstattung": float(np.median(tot_ers_n_m[s])),
            "kum_entn": float(np.median(tot_aus_n_m[s])),
            "rest_netto": float(np.median(tot_rst_n_m[s])),
            "gesamt_netto": float(np.median(tot_ges_n_m[s])),
            "yr_eigen": np.median(yr_eig_n_m[s], axis=0),
            "yr_zulage": np.median(yr_zul_n_m[s], axis=0),
            "yr_grundzulage": np.median(yr_gzul_n_m[s], axis=0),
            "yr_kinderzulage": np.median(yr_kzul_n_m[s], axis=0),
            "yr_erstattung": np.median(yr_ers_n_m[s], axis=0),
            "yr_ausz": np.median(yr_aus_n_m[s], axis=0),
            "yr_ausz_p10": np.percentile(yr_aus_n_m[s], 10, axis=0),
        }

    return {
        "roh": roh,
        "summary_real": _agg_summary(True),
        "summary_nom": _agg_summary(False),
        "pfade_real": pfade_real,
        "pfade_nom": pfade_nom,
        "cf_real": cf_summary_real,
        "cf_nom": cf_summary_nom,
        "pleite_kurve": pleite_kurve,
        "jahre_grid": np.arange(0, n_tot_yrs + 1),
        "anspar_jahre": anspar_jahre,
        "entnahme_jahre": entnahme_jahre,
        "n_fenster": n_win,
        "start_min": m_dates[indices[0]],
        "start_max": m_dates[indices[-1]],
    }


def berechne_bootstrap_analyse(
    kurse_m: pd.Series,
    start_alter: int,
    renten_alter: int,
    end_alter: int,
    n_pfade: int,
    block_monate: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    kalibrierung: BootstrapKalibrierung,
    seed: int = 42,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Dict[str, object]:
    anspar_j = renten_alter - start_alter
    entn_j = end_alter - renten_alter
    tot_j = anspar_j + entn_j
    n_anspar_m = anspar_j * 12

    paths, s_years, s_months = _generiere_bootstrap_pfade_kalibriert(
        kurse_m, anspar_j, entn_j, n_pfade, block_monate, seed, kalibrierung
    )

    alter_full = np.arange(start_alter, end_alter + 1)
    alter_entn = np.arange(renten_alter, end_alter + 1)

    pfade_real = {s: np.zeros((n_pfade, tot_j + 1)) for s in STRATEGIEN_REIHENFOLGE}
    pfade_nom = {s: np.zeros((n_pfade, tot_j + 1)) for s in STRATEGIEN_REIHENFOLGE}
    pleite_mat = {s: np.zeros((n_pfade, entn_j + 1), dtype=bool) for s in STRATEGIEN_REIHENFOLGE}
    gesamt_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    gesamt_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    entn_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    entn_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    rest_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    rest_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    rentenbeg_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    rentenbeg_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    lr_start_real = {s: np.full(n_pfade, np.nan) for s in STRATEGIEN_REIHENFOLGE}
    lr_start_nom = {s: np.full(n_pfade, np.nan) for s in STRATEGIEN_REIHENFOLGE}
    yr_eig_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_eig_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_zul_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_zul_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_gzul_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_gzul_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_kzul_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_kzul_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_ers_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_ers_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_aus_r_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    yr_aus_n_b = {s: np.zeros((n_pfade, tot_j)) for s in STRATEGIEN_REIHENFOLGE}
    eigen_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    eigen_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    zul_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    zul_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    gzul_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    gzul_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    kzul_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    kzul_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    ers_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    ers_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}

    for p_idx in range(n_pfade):
        erg = simuliere_pfad(
            paths[p_idx], s_years, s_months, n_anspar_monate=n_anspar_m,
            start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renten_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=allokation, record_yearly_full=True, makro_seed_offset=p_idx,
            makro_aktien_kopplung=kalibrierung.makro_aktien_kopplung, auszahlung=auszahlung,
            record_yearly_cashflows=True,
        )
        for s in STRATEGIEN_REIHENFOLGE:
            v = erg[s]
            pfade_real[s][p_idx, :] = v["yr_netto_real"]
            pfade_nom[s][p_idx, :] = v["yr_netto_nom"]
            gesamt_real_mat[s][p_idx] = v["gesamt_netto_real"]
            gesamt_nom_mat[s][p_idx] = v["gesamt_netto_nom"]
            entn_real_mat[s][p_idx] = v["kum_entn_real"]
            entn_nom_mat[s][p_idx] = v["kum_entn_nom"]
            rest_real_mat[s][p_idx] = v["rest_netto_real"]
            rest_nom_mat[s][p_idx] = v["rest_netto_nom"]
            rentenbeg_real_mat[s][p_idx] = v["rentenbeg_netto_real"]
            rentenbeg_nom_mat[s][p_idx] = v["rentenbeg_netto_nom"]
            yr_eig_r_b[s][p_idx, :] = v["yr_eigen_real"]
            yr_eig_n_b[s][p_idx, :] = v["yr_eigen_nom"]
            yr_zul_r_b[s][p_idx, :] = v["yr_zulage_real"]
            yr_zul_n_b[s][p_idx, :] = v["yr_zulage_nom"]
            yr_gzul_r_b[s][p_idx, :] = v["yr_grundzulage_real"]
            yr_gzul_n_b[s][p_idx, :] = v["yr_grundzulage_nom"]
            yr_kzul_r_b[s][p_idx, :] = v["yr_kinderzulage_real"]
            yr_kzul_n_b[s][p_idx, :] = v["yr_kinderzulage_nom"]
            yr_ers_r_b[s][p_idx, :] = v["yr_erstattung_real"]
            yr_ers_n_b[s][p_idx, :] = v["yr_erstattung_nom"]
            yr_aus_r_b[s][p_idx, :] = v["yr_ausz_real"]
            yr_aus_n_b[s][p_idx, :] = v["yr_ausz_nom"]
            eigen_real_mat[s][p_idx] = v["eigen_real"]
            eigen_nom_mat[s][p_idx] = v["eigen_nom"]
            zul_real_mat[s][p_idx] = v["zulagen_real"]
            zul_nom_mat[s][p_idx] = v["zulagen_nom"]
            gzul_real_mat[s][p_idx] = v["grundzulagen_real"]
            gzul_nom_mat[s][p_idx] = v["grundzulagen_nom"]
            kzul_real_mat[s][p_idx] = v["kinderzulagen_real"]
            kzul_nom_mat[s][p_idx] = v["kinderzulagen_nom"]
            ers_real_mat[s][p_idx] = v["erstattung_real"]
            ers_nom_mat[s][p_idx] = v["erstattung_nom"]
            em = v["erschoepft_monat"]
            if em is not None:
                pleite_mat[s][p_idx, :] = (np.arange(entn_j + 1) * 12) > em
            if v["leibrente_real"] is not None:
                lr_start_real[s][p_idx] = v["leibrente_real"]
                lr_start_nom[s][p_idx] = v["leibrente_nom"]

    pleite_df = pd.DataFrame(
        {s: 100.0 * pleite_mat[s].mean(axis=0) for s in STRATEGIEN_REIHENFOLGE},
        index=alter_entn,
    )
    pleite_df.index.name = "Lebensalter"

    def _build_boot_summary(is_real: bool) -> pd.DataFrame:
        g_map = gesamt_real_mat if is_real else gesamt_nom_mat
        e_map = entn_real_mat if is_real else entn_nom_mat
        rs_map = rest_real_mat if is_real else rest_nom_mat
        r_map = rentenbeg_real_mat if is_real else rentenbeg_nom_mat
        l_map = lr_start_real if is_real else lr_start_nom
        rows = []
        for s in STRATEGIEN_REIHENFOLGE:
            g = g_map[s]
            row = {
                "Strategie": s,
                "Median Kapital zu Rentenbeginn nach Steuern (Euro)": round(float(np.median(r_map[s]))),
                "Median Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.median(g))),
                "Mittelwert Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.mean(g))),
                "Minimum Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.min(g))),
                "10. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.percentile(g, 10))),
                "90. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.percentile(g, 90))),
                "Maximum Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)": round(float(np.max(g))),
                "Median kumulierte Netto-Auszahlungen (Euro)": round(float(np.median(e_map[s]))),
                "Median Netto-Endvermögen am Laufzeitende (Euro)": round(float(np.median(rs_map[s]))),
                "Pleitewahrscheinlichkeit bis Endalter (Prozent)": round(float(pleite_df.iloc[-1][s]), 1),
                "Median Start-Leibrente pro Monat nach Steuern (Euro)": (
                    round(float(np.nanmedian(l_map[s]))) if not np.all(np.isnan(l_map[s])) else None
                ),
            }
            if 85 in pleite_df.index:
                row["Pleitewahrscheinlichkeit bis Alter 85 (Prozent)"] = round(float(pleite_df.loc[85, s]), 1)
            rows.append(row)
        return (
            pd.DataFrame(rows)
            .sort_values("Median Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)", ascending=False)
            .reset_index(drop=True)
        )

    cf_boot_real: Dict[str, Dict[str, Any]] = {}
    cf_boot_nom: Dict[str, Dict[str, Any]] = {}
    for s in STRATEGIEN_REIHENFOLGE:
        cf_boot_real[s] = {
            "eigen": float(np.median(eigen_real_mat[s])),
            "zulagen": float(np.median(zul_real_mat[s])),
            "grundzulagen": float(np.median(gzul_real_mat[s])),
            "kinderzulagen": float(np.median(kzul_real_mat[s])),
            "erstattung": float(np.median(ers_real_mat[s])),
            "kum_entn": float(np.median(entn_real_mat[s])),
            "rest_netto": float(np.median(rest_real_mat[s])),
            "gesamt_netto": float(np.median(gesamt_real_mat[s])),
            "yr_eigen": np.median(yr_eig_r_b[s], axis=0),
            "yr_zulage": np.median(yr_zul_r_b[s], axis=0),
            "yr_grundzulage": np.median(yr_gzul_r_b[s], axis=0),
            "yr_kinderzulage": np.median(yr_kzul_r_b[s], axis=0),
            "yr_erstattung": np.median(yr_ers_r_b[s], axis=0),
            "yr_ausz": np.median(yr_aus_r_b[s], axis=0),
            "yr_ausz_p10": np.percentile(yr_aus_r_b[s], 10, axis=0),
        }
        cf_boot_nom[s] = {
            "eigen": float(np.median(eigen_nom_mat[s])),
            "zulagen": float(np.median(zul_nom_mat[s])),
            "grundzulagen": float(np.median(gzul_nom_mat[s])),
            "kinderzulagen": float(np.median(kzul_nom_mat[s])),
            "erstattung": float(np.median(ers_nom_mat[s])),
            "kum_entn": float(np.median(entn_nom_mat[s])),
            "rest_netto": float(np.median(rest_nom_mat[s])),
            "gesamt_netto": float(np.median(gesamt_nom_mat[s])),
            "yr_eigen": np.median(yr_eig_n_b[s], axis=0),
            "yr_zulage": np.median(yr_zul_n_b[s], axis=0),
            "yr_grundzulage": np.median(yr_gzul_n_b[s], axis=0),
            "yr_kinderzulage": np.median(yr_kzul_n_b[s], axis=0),
            "yr_erstattung": np.median(yr_ers_n_b[s], axis=0),
            "yr_ausz": np.median(yr_aus_n_b[s], axis=0),
            "yr_ausz_p10": np.percentile(yr_aus_n_b[s], 10, axis=0),
        }

    return {
        "summary_real": _build_boot_summary(True),
        "summary_nom": _build_boot_summary(False),
        "pfade_real": pfade_real,
        "pfade_nom": pfade_nom,
        "cf_real": cf_boot_real,
        "cf_nom": cf_boot_nom,
        "pleite_kurve": pleite_df,
        "alter_full": alter_full,
        "alter_entn": alter_entn,
        "anspar_jahre": anspar_j,
        "entnahme_jahre": entn_j,
        "start_alter": start_alter,
        "renten_alter": renten_alter,
        "end_alter": end_alter,
        "n_pfade": n_pfade,
        "diagnostik": _berechne_pfad_diagnostik(paths, makro.inflation_pa, n_anspar_monate=n_anspar_m),
    }


def berechne_sparraten_und_renten_rechner(
    methode: str,
    strategien: Sequence[str],
    aktuelle_sparrate_real: float,
    wunsch_rente_real: float,
    max_pleite_pct: float,
    kurse_m: pd.Series,
    anspar_jahre: int,
    entnahme_jahre: int,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    kalibrierung: BootstrapKalibrierung,
    block_monate: int = 36,
    n_boot_pfade: int = 120,
    seed: int = 42,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Dict[str, Any]:
    """
    Monotone Bisektion mit Worst-First-Abbruch ueber bis zu 100 Pfade (loest Pleitegrenzen ab 0 % in
    1-Prozent-Schritten auf) plus vollstaendige Netto-Kapitalstock-Verlaeufe (Median, 10. & 90. Perzentil)
    fuer alle Produkte in beiden Szenarien (Wunschrente vs. Aktuelle Sparrate).
    """
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    n_tot_yrs = anspar_jahre + entnahme_jahre
    max_pfade = 100

    if methode == "rollierend":
        m_vals = kurse_m.to_numpy()
        m_years = kurse_m.index.year.to_numpy()
        m_months = kurse_m.index.month.to_numpy()
        max_w = len(m_vals) - n_tot_m
        if max_w <= 0:
            raise ValueError(
                f"Für Methode A (Rollierende Startmonate) darf die Summe aus Anspardauer ({anspar_jahre} Jahre) "
                f"und Entnahmedauer ({entnahme_jahre} Jahre) die verfügbare Historie von {len(m_vals) // 12} Jahren nicht überschreiten."
            )
        idx_w = np.linspace(0, max_w - 1, min(max_pfade, max_w), dtype=int)
        pfade_raw = [
            (m_vals[w : w + n_tot_m + 1], m_years[w : w + n_tot_m + 1], m_months[w : w + n_tot_m + 1], int(i_w))
            for i_w, w in enumerate(idx_w)
        ]
        pfade = sorted(pfade_raw, key=lambda item: float(item[0][-1] / item[0][0]))
    else:
        n_gen = max(max_pfade, int(n_boot_pfade))
        paths_all, y_arr, mo_arr = _generiere_bootstrap_pfade_kalibriert(
            kurse_m, anspar_jahre, entnahme_jahre, n_gen, block_monate, seed, kalibrierung
        )
        order = np.argsort(paths_all[:, -1])
        idx_sel = order[np.linspace(0, paths_all.shape[0] - 1, min(max_pfade, paths_all.shape[0]), dtype=int)]
        pfade = [(paths_all[i], y_arr, mo_arr, int(i)) for i in idx_sel]

    n_p = len(pfade)
    max_fail = int(np.floor(n_p * (max_pleite_pct / 100.0) + 1e-9))
    kopplung_flag = kalibrierung.makro_aktien_kopplung if methode != "rollierend" else True

    infl_start = (1.0 + makro.inflation_pa) ** anspar_jahre
    infl_ende = (1.0 + makro.inflation_pa) ** (anspar_jahre + entnahme_jahre)
    spar_dyn_10 = (1.0 + makro.dynamik_sparrate_pa) ** min(10, anspar_jahre)
    spar_dyn_ende = (1.0 + makro.dynamik_sparrate_pa) ** anspar_jahre

    rows_real = []
    rows_nom = []
    raw_metrics: Dict[str, Dict[str, float]] = {}
    verlaeufe_req_real: Dict[str, Dict[str, np.ndarray]] = {}
    verlaeufe_req_nom: Dict[str, Dict[str, np.ndarray]] = {}
    verlaeufe_sich_real: Dict[str, Dict[str, np.ndarray]] = {}
    verlaeufe_sich_nom: Dict[str, Dict[str, np.ndarray]] = {}

    for s in strategien:
        def _eval_sparrate(sparrate: float, rente: float, known_safe: np.ndarray, known_fail: np.ndarray):
            fail_flags = known_fail.copy()
            safe_flags = known_safe.copy()
            fails = int(fail_flags.sum())
            if fails > max_fail:
                return False, fail_flags, safe_flags
            for idx_p, (p_arr, y_a, mo_a, seed_off) in enumerate(pfade):
                if safe_flags[idx_p] or fail_flags[idx_p]:
                    continue
                erg = simuliere_pfad(
                    p_arr, y_a, mo_a, n_anspar_monate=n_anspar_m,
                    start_budget_real=sparrate, ziel_entnahme_real=rente,
                    renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                    allokation=allokation, strategien_filter=[s], makro_seed_offset=seed_off,
                    makro_aktien_kopplung=kopplung_flag, auszahlung=auszahlung,
                )
                if (erg[s]["erschoepft_monat"] is not None) or (erg[s]["wunschrente_unterdeckt_monat"] is not None):
                    fail_flags[idx_p] = True
                    fails += 1
                    if fails > max_fail:
                        return False, fail_flags, safe_flags
                else:
                    safe_flags[idx_p] = True
            return True, fail_flags, safe_flags

        # Schneller Warm-Start auf dem kritischen Einzelpfad (spart >60 % der 100-Pfad-Iterationen)
        idx_crit = min(n_p - 1, max_fail)
        p_c, y_c, mo_c, off_c = pfade[idx_crit]

        def _eval_single_crit(sparrate: float, rente: float) -> bool:
            e_c = simuliere_pfad(
                p_c, y_c, mo_c, n_anspar_monate=n_anspar_m,
                start_budget_real=sparrate, ziel_entnahme_real=rente,
                renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                allokation=allokation, strategien_filter=[s], makro_seed_offset=off_c,
                makro_aktien_kopplung=kopplung_flag, auszahlung=auszahlung,
            )[s]
            return (e_c["erschoepft_monat"] is None) and (e_c["wunschrente_unterdeckt_monat"] is None)

        # 1. Benoetigte Start-Sparrate fuer Wunschrente (Warm-Start -> exakte 100-Pfad-Bisektion)
        ws_lo, ws_hi = 25.0, max(500.0, wunsch_rente_real * 0.45)
        while (not _eval_single_crit(ws_hi, wunsch_rente_real)) and ws_hi < 25000.0:
            ws_lo = ws_hi
            ws_hi *= 1.8
        for _ in range(7):
            ws_mid = 0.5 * (ws_lo + ws_hi)
            if _eval_single_crit(ws_mid, wunsch_rente_real):
                ws_hi = ws_mid
            else:
                ws_lo = ws_mid
        s_guess = max(50.0, ws_hi)

        k_safe_lo = np.zeros(n_p, dtype=bool)
        k_fail_hi = np.zeros(n_p, dtype=bool)
        lo_s = max(25.0, s_guess * 0.72)
        hi_s = min(25000.0, s_guess * 1.28)
        while True:
            ok_lo, ff_lo, sf_lo = _eval_sparrate(lo_s, wunsch_rente_real, k_safe_lo, k_fail_hi)
            if (not ok_lo) or lo_s <= 25.0:
                k_safe_lo |= sf_lo
                break
            hi_s = lo_s
            k_fail_hi |= ff_lo
            lo_s = max(25.0, lo_s * 0.65)
        while True:
            ok_hi, ff_hi, sf_hi = _eval_sparrate(hi_s, wunsch_rente_real, k_safe_lo, k_fail_hi)
            if ok_hi or hi_s >= 25000.0:
                k_fail_hi |= ff_hi
                break
            lo_s = hi_s
            k_safe_lo |= sf_hi
            hi_s = min(25000.0, hi_s * 1.55)
        for _ in range(6):
            mid = 0.5 * (lo_s + hi_s)
            ok, ff, sf = _eval_sparrate(mid, wunsch_rente_real, k_safe_lo, k_fail_hi)
            if ok:
                hi_s = mid
                k_fail_hi |= ff
            else:
                lo_s = mid
                k_safe_lo |= sf
        req_sparrate_real = float(hi_s)

        # 2. Sichere Monatsrente bei aktueller Sparrate (Warm-Start -> exakte 100-Pfad-Bisektion)
        wr_lo, wr_hi = 50.0, max(1500.0, aktuelle_sparrate_real * 6.0)
        while _eval_single_crit(aktuelle_sparrate_real, wr_hi) and wr_hi < 40000.0:
            wr_lo = wr_hi
            wr_hi *= 1.7
        for _ in range(7):
            wr_mid = 0.5 * (wr_lo + wr_hi)
            if _eval_single_crit(aktuelle_sparrate_real, wr_mid):
                wr_lo = wr_mid
            else:
                wr_hi = wr_mid
        r_guess = max(60.0, wr_lo)

        k_safe_hi_r = np.zeros(n_p, dtype=bool)
        k_fail_lo_r = np.zeros(n_p, dtype=bool)
        lo_r = max(50.0, r_guess * 0.72)
        hi_r = min(40000.0, r_guess * 1.28)
        while True:
            ok_hi_r, ff_hr, sf_hr = _eval_sparrate(aktuelle_sparrate_real, hi_r, k_safe_hi_r, k_fail_lo_r)
            if (not ok_hi_r) or hi_r >= 40000.0:
                k_safe_hi_r |= sf_hr
                break
            lo_r = hi_r
            k_fail_lo_r |= ff_hr
            hi_r = min(40000.0, hi_r * 1.55)
        while True:
            ok_lo_r, ff_lr, sf_lr = _eval_sparrate(aktuelle_sparrate_real, lo_r, k_safe_hi_r, k_fail_lo_r)
            if ok_lo_r or lo_r <= 50.0:
                k_fail_lo_r |= ff_lr
                break
            hi_r = lo_r
            k_safe_hi_r |= sf_lr
            lo_r = max(50.0, lo_r * 0.65)
        for _ in range(6):
            mid = 0.5 * (lo_r + hi_r)
            ok, ff, sf = _eval_sparrate(aktuelle_sparrate_real, mid, k_safe_hi_r, k_fail_lo_r)
            if ok:
                lo_r = mid
                k_fail_lo_r |= ff
            else:
                hi_r = mid
                k_safe_hi_r |= sf
        sichere_rente_real = float(lo_r)

        # 3. Kapitalstock-Verlaeufe fuer beide Szenarien aufzeichnen (41 geschichtete Quantil-Pfade)
        #    Das Stress-Perzentil entspricht exakt der gewaehlten max. Pleitewahrscheinlichkeit (z. B. P5, P15, P0).
        idx_curves = np.linspace(0, n_p - 1, min(41, n_p), dtype=int)
        n_c = len(idx_curves)
        pleite_q = float(np.clip(max_pleite_pct, 0.0, 50.0))

        def _record_curves(sparrate_c: float, rente_c: float) -> Tuple[Dict[str, np.ndarray], Dict[str, np.ndarray]]:
            mat_r = np.zeros((n_c, n_tot_yrs + 1), dtype=float)
            mat_n = np.zeros((n_c, n_tot_yrs + 1), dtype=float)
            for c_i, orig_i in enumerate(idx_curves):
                p_arr, y_a, mo_a, seed_off = pfade[int(orig_i)]
                e_p = simuliere_pfad(
                    p_arr, y_a, mo_a, n_anspar_monate=n_anspar_m,
                    start_budget_real=sparrate_c, ziel_entnahme_real=rente_c,
                    renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                    allokation=allokation, strategien_filter=[s], record_yearly_full=True,
                    makro_seed_offset=seed_off, makro_aktien_kopplung=kopplung_flag, auszahlung=auszahlung,
                )[s]
                mat_r[c_i, :] = e_p["yr_netto_real"]
                mat_n[c_i, :] = e_p["yr_netto_nom"]
            return (
                {
                    "p_pleite": np.percentile(mat_r, pleite_q, axis=0),
                    "p50": np.median(mat_r, axis=0),
                    "p90": np.percentile(mat_r, 90, axis=0),
                },
                {
                    "p_pleite": np.percentile(mat_n, pleite_q, axis=0),
                    "p50": np.median(mat_n, axis=0),
                    "p90": np.percentile(mat_n, 90, axis=0),
                },
            )

        verlaeufe_req_real[s], verlaeufe_req_nom[s] = _record_curves(req_sparrate_real, wunsch_rente_real)
        verlaeufe_sich_real[s], verlaeufe_sich_nom[s] = _record_curves(aktuelle_sparrate_real, sichere_rente_real)

        raw_metrics[s] = {
            "sichere_rente_real": sichere_rente_real,
            "sichere_rente_nom_start": sichere_rente_real * infl_start,
            "sichere_rente_nom_ende": sichere_rente_real * infl_ende,
            "req_sparrate_real": req_sparrate_real,
            "req_sparrate_nom_start": req_sparrate_real,
            "req_sparrate_nom_10": req_sparrate_real * spar_dyn_10,
            "req_sparrate_nom_ende": req_sparrate_real * spar_dyn_ende,
            "eigenaufwand_real": req_sparrate_real * 12 * anspar_jahre,
            "rb_med_req_real": float(verlaeufe_req_real[s]["p50"][anspar_jahre]),
            "rb_med_sich_real": float(verlaeufe_sich_real[s]["p50"][anspar_jahre]),
            "rb_med_req_nom": float(verlaeufe_req_nom[s]["p50"][anspar_jahre]),
            "rb_med_sich_nom": float(verlaeufe_sich_nom[s]["p50"][anspar_jahre]),
        }

        rows_real.append({
            "Strategie": s,
            "Sichere monatliche Netto-Rente bei aktueller Sparrate (Euro, real)": round(sichere_rente_real),
            "Erforderliche monatliche Start-Sparrate für Wunschrente (Euro, real)": round(req_sparrate_real),
            "Median Kapital zu Rentenbeginn bei Wunschrente (Euro, real)": round(raw_metrics[s]["rb_med_req_real"]),
            "Gesamter realer Eigenaufwand für Wunschrente (Euro, real)": round(raw_metrics[s]["eigenaufwand_real"]),
        })
        rows_nom.append({
            "Strategie": s,
            "Sichere monatliche Netto-Rente zu Rentenbeginn (Euro, nominal)": round(sichere_rente_real * infl_start),
            "Sichere monatliche Netto-Rente am Ende der Entnahme (Euro, nominal)": round(sichere_rente_real * infl_ende),
            "Erforderliche monatliche Sparrate zu Beginn (Euro, nominal)": round(req_sparrate_real),
            f"Erforderliche monatliche Sparrate nach {min(10, anspar_jahre)} Jahren (Euro, nominal)": round(req_sparrate_real * spar_dyn_10),
            "Erforderliche monatliche Sparrate im letzten Sparjahr (Euro, nominal)": round(req_sparrate_real * spar_dyn_ende),
        })

    return {
        "df_real": pd.DataFrame(rows_real),
        "df_nom": pd.DataFrame(rows_nom),
        "raw": raw_metrics,
        "jahre_grid": np.arange(0, n_tot_yrs + 1),
        "anspar_jahre": anspar_jahre,
        "entnahme_jahre": entnahme_jahre,
        "n_pfade": n_p,
        "max_pleite_pct": max_pleite_pct,
        "aktuelle_sparrate_real": aktuelle_sparrate_real,
        "wunsch_rente_real": wunsch_rente_real,
        "infl_start": infl_start,
        "verlaeufe_req_real": verlaeufe_req_real,
        "verlaeufe_req_nom": verlaeufe_req_nom,
        "verlaeufe_sich_real": verlaeufe_sich_real,
        "verlaeufe_sich_nom": verlaeufe_sich_nom,
        "markt_diagnostik": (
            _berechne_pfad_diagnostik(paths_all, makro.inflation_pa, n_anspar_monate=n_anspar_m, px_pct=max_pleite_pct)
            if methode != "rollierend"
            else None
        ),
    }


def berechne_dossier_sensitivitaeten(
    feste_rendite_pa: float,
    anspar_jahre: int,
    entnahme_jahre: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> Dict[str, Dict[str, List[Tuple[str, str, str, str]]]]:
    """
    Berechnet live fuer jedes Produkt deterministische Einzelparameter-Sensitivitaeten
    gegenueber dem freien ETF-Depot (und fuer das freie ETF-Depot gegenueber dem Hybrid-Modell).
    """
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    dates = pd.date_range("2026-01-01", periods=n_tot_m + 1, freq="MS")
    jahre_x = np.arange(n_tot_m + 1, dtype=float) / 12.0
    y_arr = dates.year.to_numpy()
    mo_arr = dates.month.to_numpy()
    p_base = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    base_all = simuliere_pfad(
        p_base, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
        renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo, auszahlung=auszahlung,
    )

    def _run_pair(
        strat: str,
        bench: str,
        r_pa: float = feste_rendite_pa,
        sb: float = start_budget_real,
        m_c: MakroParameter = makro,
        st_c: SteuerParameter = steuer,
        k_c: ProduktKosten = kosten,
        allo_c: PortfolioAllokation = reine_aktien_allo,
    ) -> Tuple[float, float]:
        pa_c = p_base if abs(r_pa - feste_rendite_pa) < 1e-12 else 100.0 * ((1.0 + r_pa) ** jahre_x)
        res = simuliere_pfad(
            pa_c, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=sb, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter, makro=m_c, steuer=st_c, kosten=k_c,
            allokation=allo_c, strategien_filter=[strat, bench], auszahlung=auszahlung,
        )
        d_real = res[strat]["gesamt_netto_real"] - res[bench]["gesamt_netto_real"]
        d_nom = res[strat]["gesamt_netto_nom"] - res[bench]["gesamt_netto_nom"]
        return d_real, d_nom

    def _fmt_diff(val: float) -> str:
        return f"{val:+,.0f} Euro".replace(",", ".")

    out: Dict[str, Dict[str, List[Tuple[str, str, str, str]]]] = {}
    gleitpfad_test = (
        allokation
        if abs(allokation.aktienquote_einzahl - allokation.aktienquote_auszahl) > 1e-6
        else PortfolioAllokation(1.0, 0.70, max(0.025, allokation.tagesgeld_zins_pa), 5, 5, True, True)
    )
    gp_label = (
        f"Aktiver Gleitpfad ({gleitpfad_test.aktienquote_einzahl * 100:.0f} % → {gleitpfad_test.aktienquote_auszahl * 100:.0f} % Aktien)"
    )

    specs_by_strat: Dict[str, Tuple[str, List[Tuple[str, str, Dict[str, Any], str]]]] = {
        "Hybrid (Altersvorsorgedepot und ETF)": (
            "Freies ETF-Depot",
            [
                (
                    "Grenzsteuersatz Ansparphase",
                    "Senkung auf 25 % statt aktuellem Satz",
                    dict(st_c=replace(steuer, steuersatz_anspar=0.25)),
                    "Je höher der Anspar-Steuersatz, desto stärker der Steuererstattungs-Hebel ins freie Depot.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 42 % statt aktuellem Alters-Tarif",
                    dict(st_c=replace(steuer, steuersatz_alter=0.42, progressiver_est_tarif=False)),
                    "Hohe Ruhestandssteuern belasten nur den geförderten Kern, der freie ETF-Teil bleibt davon unberührt.",
                ),
                (
                    "Depotgebühr Altersvorsorgedepot",
                    "Anstieg auf 0,80 % p.a. statt aktuellem Wert",
                    dict(k_c=replace(kosten, av_depotgebuehr_pa=0.0080)),
                    "Im Hybrid-Modell wirkt die AV-Gebühr nur auf den geförderten Teil – dadurch deutlich robuster als AV komplett.",
                ),
                (
                    "Basiszins Vorabpauschale",
                    "Anstieg auf 4,0 % statt aktuellem Wert",
                    dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.040)),
                    "Steigende Zinsen verteuern das reine ETF-Depot über die Vorabpauschale und stärken den steuerfreien AV-Kern.",
                ),
                (
                    "Feste Jahresrendite",
                    f"Reduktion um 2,0 Prozentpunkte auf {max(1.0, (feste_rendite_pa - 0.02) * 100):.1f} %".replace(".", ","),
                    dict(r_pa=max(0.01, feste_rendite_pa - 0.02)),
                    "Auch bei schwächerer Börse bleibt der Förder- und Zulagenvorsprung als Puffer erhalten.",
                ),
                (
                    "Umschichtung vor Rentenbeginn",
                    gp_label,
                    dict(allo_c=gleitpfad_test),
                    "Der AV-Kern schichtet steuerfrei um; im freien ETF-Teil reduziert Cashflow-Rebalancing unnötige FIFO-Steuern.",
                ),
            ],
        ),
        "Freies ETF-Depot": (
            "Hybrid (Altersvorsorgedepot und ETF)",
            [
                (
                    "Basiszins Vorabpauschale",
                    "Senkung auf 0,5 % (Niedrigzinsphase)",
                    dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.005)),
                    "Bei sehr niedrigem Basiszins entfällt die Vorabpauschale fast vollständig – der Abstand zu Mantellösungen schrumpft.",
                ),
                (
                    "Abgeltungssteuer (Steuerreform)",
                    "Anstieg auf 30,0 % statt aktuellem Satz",
                    dict(st_c=replace(steuer, abgeltungssteuer=0.30)),
                    "Höhere Kapitalertragsteuern treffen das freie Depot direkt bei Vorabpauschale, Umschichtung und Entnahme.",
                ),
                (
                    "Sparer-Pauschbetrag",
                    "Verdopplung auf 2.000 Euro (z. B. Verheiratete)",
                    dict(st_c=replace(steuer, sparer_pauschbetrag_pa=2000.0)),
                    "Ein höherer Freibetrag schützt Vorabpauschale, Tagesgeldzinsen und kleinere Entnahmen direkt vor Abgeltungssteuer.",
                ),
                (
                    "Jährliche ETF-Order-/Depotkosten",
                    "0,30 % Depotgebühr statt 0,00 %",
                    dict(k_c=replace(kosten, etf_depotgebuehr_pa=0.0030)),
                    "Der große Trumpf des freien Depots ist die Kostenfreiheit – teure Hausbank-Depots vernichten diesen Vorteil sofort.",
                ),
                (
                    "Umschichtung vor Rentenbeginn",
                    gp_label,
                    dict(allo_c=gleitpfad_test),
                    "Ohne steuerfreien Mantel lösen starke Umschichtungen aus Aktien in Tagesgeld vorgezogene FIFO-Steuern aus.",
                ),
                (
                    "Grenzsteuersatz Ansparphase (Vergleich)",
                    "Senkung auf 20 % (geringe Förderwirkung im Hybrid)",
                    dict(st_c=replace(steuer, steuersatz_anspar=0.20)),
                    "Bei niedrigem Steuersatz fällt die Steuererstattung im Altersvorsorgedepot kleiner aus; das freie Depot holt auf.",
                ),
            ],
        ),
        "Altersvorsorgedepot komplett": (
            "Freies ETF-Depot",
            [
                (
                    "Depotgebühr Altersvorsorgedepot",
                    "Anstieg auf 0,80 % p.a. statt aktuellem Wert",
                    dict(k_c=replace(kosten, av_depotgebuehr_pa=0.0080)),
                    "Kritischster Hebel: Da die Gebühr auf 100 % des Guthabens wirkt, frisst eine teure Gebühr den Steuervorteil rasch auf.",
                ),
                (
                    "Depotgebühr Altersvorsorgedepot",
                    "Senkung auf 0,10 % p.a. (Discount-Anbieter)",
                    dict(k_c=replace(kosten, av_depotgebuehr_pa=0.0010)),
                    "Bei sehr günstiger Depotgebühr wirkt der steuerfreie Zinseszins auch für ungeförderte Überzahlungen stark positiv.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 42 % statt aktuellem Alters-Tarif",
                    dict(st_c=replace(steuer, steuersatz_alter=0.42, progressiver_est_tarif=False)),
                    "Im geförderten Teil greift 100 % ESt, im ungeförderten die Hälfteregel – hohe Alterssteuern drücken das Netto deutlich.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 24 % (niedrigere Rentenprogression)",
                    dict(st_c=replace(steuer, steuersatz_alter=0.24, progressiver_est_tarif=False)),
                    "Große Steuersatz-Differenz zwischen Anspar- und Rentenphase ist der zentrale Renditeturbo des AV-Depots.",
                ),
                (
                    "Umschichtung vor Rentenbeginn",
                    gp_label,
                    dict(allo_c=gleitpfad_test),
                    "Umschichtungen im gesamten Guthaben bleiben komplett steuerfrei – ein klarer Vorteil gegenüber FIFO im freien Depot.",
                ),
                (
                    "Basiszins Vorabpauschale",
                    "Anstieg auf 4,0 % statt aktuellem Wert",
                    dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.040)),
                    "Höhere Zinsen belasten das freie ETF-Depot jedes Jahr per Vorabpauschale, während das AV-Depot verschont bleibt.",
                ),
            ],
        ),
        "Schicht 3 Nettopolice": (
            "Freies ETF-Depot",
            [
                (
                    "Laufende Guthabenkosten (Gamma)",
                    "Anstieg auf 0,50 % p.a. statt aktuellem Wert",
                    dict(k_c=replace(kosten, s3_netto_gamma_pa=0.0050)),
                    "Entscheidender Kipppunkt: Bereits 0,25–0,35 Prozentpunkte höhere Mantelgebühren zehren den 12/62-Steuervorteil auf.",
                ),
                (
                    "Laufende Guthabenkosten (Gamma)",
                    "Senkung auf 0,10 % p.a. (sehr günstiger Honorartarif)",
                    dict(k_c=replace(kosten, s3_netto_gamma_pa=0.0010)),
                    "Nur besonders schlanke Nettotarife schlagen ein kostenloses ETF-Depot nach Steuern dauerhaft.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 42 % statt aktuellem Alters-Tarif",
                    dict(st_c=replace(steuer, steuersatz_alter=0.42, progressiver_est_tarif=False)),
                    "Bei 42 % ESt im Alter beträgt die 12/62-Steuer 17,85 % auf den Gewinn – kaum günstiger als 18,46 % im freien ETF-Depot.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 24 % (moderate Rentenprogression)",
                    dict(st_c=replace(steuer, steuersatz_alter=0.24, progressiver_est_tarif=False)),
                    "Bei 24 % ESt sinkt die effektive Gewinnsteuer auf 10,20 % – hier spielt die Nettopolice ihren Steuerhebel voll aus.",
                ),
                (
                    "Umschichtung / Ablaufmanagement",
                    gp_label,
                    dict(allo_c=gleitpfad_test),
                    "Steuerfreies Ablaufmanagement spart gegenüber dem freien Depot vorgezogene FIFO-Steuern vor Rentenbeginn.",
                ),
                (
                    "Basiszins Vorabpauschale",
                    "Anstieg auf 4,0 % statt aktuellem Wert",
                    dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.040)),
                    "Die Befreiung von der Vorabpauschale wird wertvoller, je höher das langfristige Zinsniveau liegt.",
                ),
            ],
        ),
        "HARF22 Bruttopolice": (
            "Freies ETF-Depot",
            [
                (
                    "Laufende Beitragskosten (Beta)",
                    "Halbierung auf 5,50 % statt aktuellem Wert",
                    dict(k_c=replace(kosten, s3_brutto_beta_quote=0.055)),
                    "Die ~11 % laufenden Beitragskosten sind der größte Renditefresser der HARF22 – jeder Beitrag startet sofort reduziert.",
                ),
                (
                    "Abschlusskosten (Alpha)",
                    "Wegfall (0,00 %) wie bei einer Nettopolice",
                    dict(k_c=replace(kosten, s3_brutto_alpha_quote=0.0, s3_brutto_alpha_auf_dynamik=False)),
                    "Abschlusskosten über die ersten 5 Jahre (und auf jede Dynamik) nehmen dem Kapital genau die längsten Zinseszinsjahre.",
                ),
                (
                    "Kosten ab Rentenbeginn (Auszahlung)",
                    "Wegfall (0,00 % statt 1,50 %)",
                    dict(k_c=replace(kosten, s3_brutto_auszahlkosten_quote=0.0)),
                    "Die 1,50 % Rentenbezugskosten mindern jede Auszahlung zusätzlich zu den Ansparkosten.",
                ),
                (
                    "Günstiger ETF im HDI-Mantel (TER)",
                    "0,04 % (Amundi Prime Global) statt allgemeiner ETF-TER",
                    dict(k_c=replace(kosten, s3_brutto_ter_override_aktiv=True, s3_brutto_ter_pa=0.0004)),
                    "Ein ultragünstiger ETF im Mantel verbessert die Bilanz spürbar, kompensiert die Abschluss-/Beitragskosten aber nur teilweise.",
                ),
                (
                    "Steuersatz im Ruhestand",
                    "Pauschal 24 % statt aktuellem Alters-Tarif",
                    dict(st_c=replace(steuer, steuersatz_alter=0.24, progressiver_est_tarif=False)),
                    "Niedrige Steuern im Alter erhöhen den Wert der 12/62-Regel, reichen allein jedoch selten für die Aufholjagd gegen 11 % Beta.",
                ),
                (
                    "Umschichtung / Ablaufmanagement",
                    gp_label,
                    dict(allo_c=gleitpfad_test),
                    "Kostenloses, steuerfreies Ablaufmanagement ab 5 Jahre vor Rente mildert den Rückstand gegen FIFO-Verkäufe im freien Depot.",
                ),
            ],
        ),
    }

    for strat, (bench, spec_list) in specs_by_strat.items():
        base_d_real = base_all[strat]["gesamt_netto_real"] - base_all[bench]["gesamt_netto_real"]
        base_d_nom = base_all[strat]["gesamt_netto_nom"] - base_all[bench]["gesamt_netto_nom"]
        rows_real: List[Tuple[str, str, str, str]] = []
        rows_nom: List[Tuple[str, str, str, str]] = []
        for param_lbl, test_lbl, kw, einordnung in spec_list:
            d_r, d_n = _run_pair(strat, bench, **kw)
            chg_r = d_r - base_d_real
            chg_n = d_n - base_d_nom
            rows_real.append((
                param_lbl,
                test_lbl,
                f"Wirkung auf Abstand: {_fmt_diff(chg_r)} (neuer Abstand zu {bench}: {_fmt_diff(d_r)})",
                einordnung,
            ))
            rows_nom.append((
                param_lbl,
                test_lbl,
                f"Wirkung auf Abstand: {_fmt_diff(chg_n)} (neuer Abstand zu {bench}: {_fmt_diff(d_n)})",
                einordnung,
            ))
        out[strat] = {"real": rows_real, "nominal": rows_nom}
    return out


def berechne_leibrente_vs_entnahme_vergleich(
    produkt_name: str,
    feste_rendite_pa: float,
    anspar_jahre: int,
    renteneintritt_alter: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
    max_alter: int = 105,
) -> Dict[str, Any]:
    """
    Direktvergleich fuer ein Produkt ueber alle Lebensalter von Renteneintritt bis `max_alter`:
    1. Entnahmeplan (Kapital bleibt investiert)
    2. Lebenslange Leibrente ab Rentenbeginn
    3. Kombi-Strategie (Entnahmeplan bis Zielalter, danach Verrentung)
    Berechnet monatliche Kaufkraft, kumulierte Netto-Auszahlungen, Gesamtnutzen inkl.
    Restkapital/Rentengarantiezeit, Break-even-Alter und sterbetafelgewichteten Erwartungsnutzen.
    """
    entn_j = max(10, int(max_alter) - int(renteneintritt_alter))
    n_anspar_m = int(anspar_jahre) * 12
    n_entn_m = entn_j * 12
    n_tot_m = n_anspar_m + n_entn_m

    _m_d = np.arange(n_tot_m + 1, dtype=np.int64)
    jahre_x = _m_d / 12.0
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = 2026 + (_m_d // 12)
    mo_arr = 1 + (_m_d % 12)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    kombi_alt = max(int(renteneintritt_alter) + 1, min(int(max_alter) - 2, int(auszahlung.kombi_verrentung_alter)))
    modi_specs = [
        ("Entnahmeplan (Kapital bleibt investiert)", replace(auszahlung, modus="entnahmeplan")),
        ("Lebenslange Leibrente ab Rentenbeginn", replace(auszahlung, modus="leibrente")),
        (f"Kombi (Entnahmeplan bis Alter {kombi_alt}, dann Leibrente)", replace(auszahlung, modus="kombi", kombi_verrentung_alter=kombi_alt)),
    ]

    alter_jahre = np.arange(int(renteneintritt_alter), int(renteneintritt_alter) + entn_j + 1, dtype=int)
    _, surv_full, death_full = berechne_ueberlebenskurve(int(renteneintritt_alter), end_alter=int(renteneintritt_alter) + entn_j)
    # Normalisiere Sterbewahrscheinlichkeiten auf 100 % bis max_alter
    death_norm = death_full / max(1e-9, float(np.sum(death_full)))

    ergebnisse: Dict[str, Dict[str, Any]] = {}
    for lbl, ausz_m in modi_specs:
        e = simuliere_pfad(
            p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=reine_aktien_allo, strategien_filter=[produkt_name],
            record_monthly_full=True, auszahlung=ausz_m, record_monthly_cashflows=True,
        )[produkt_name]

        # Jahresraster (Alter Renteneintritt .. max_alter)
        kum_ausz_r = np.zeros(entn_j + 1, dtype=float)
        kum_ausz_n = np.zeros(entn_j + 1, dtype=float)
        mon_rente_r = np.zeros(entn_j + 1, dtype=float)
        mon_rente_n = np.zeros(entn_j + 1, dtype=float)
        rest_tod_r = np.zeros(entn_j + 1, dtype=float)
        rest_tod_n = np.zeros(entn_j + 1, dtype=float)

        m_ar = e["m_ausz_netto_real"]
        m_an = e["m_ausz_netto_nom"]
        m_gr = e["m_garantie_rest_real"]
        m_gn = e["m_garantie_rest_nom"]
        m_nr = e["m_netto_real"]
        m_nn = e["m_netto_nom"]

        # Jahr 0 (Renteneintritt)
        mon_rente_r[0] = float(m_ar[0]) if n_entn_m > 0 else 0.0
        mon_rente_n[0] = float(m_an[0]) if n_entn_m > 0 else 0.0
        rest_tod_r[0] = float(m_nr[n_anspar_m]) + (float(m_gr[0]) if n_entn_m > 0 else 0.0)
        rest_tod_n[0] = float(m_nn[n_anspar_m]) + (float(m_gn[0]) if n_entn_m > 0 else 0.0)

        for y_rel in range(1, entn_j + 1):
            m_end = y_rel * 12
            kum_ausz_r[y_rel] = float(np.sum(m_ar[:m_end]))
            kum_ausz_n[y_rel] = float(np.sum(m_an[:m_end]))
            # Mittlere Monatsrente im gerade abgelaufenen Altersjahr
            mon_rente_r[y_rel] = float(np.mean(m_ar[m_end - 12 : m_end]))
            mon_rente_n[y_rel] = float(np.mean(m_an[m_end - 12 : m_end]))
            # Vererbbares Kapital bei Tod am Jahresende = freies Netto-Restkapital + Rest-Garantiezeit
            rest_tod_r[y_rel] = float(m_nr[n_anspar_m + m_end]) + float(m_gr[m_end - 1])
            rest_tod_n[y_rel] = float(m_nn[n_anspar_m + m_end]) + float(m_gn[m_end - 1])

        ges_tod_r = kum_ausz_r + rest_tod_r
        ges_tod_n = kum_ausz_n + rest_tod_n

        # Sterbetafel-gewichteter Erwartungswert (ueber alle Sterbealter)
        ew_ausz_r = float(np.sum(death_norm * kum_ausz_r))
        ew_ausz_n = float(np.sum(death_norm * kum_ausz_n))
        ew_ges_r = float(np.sum(death_norm * ges_tod_r))
        ew_ges_n = float(np.sum(death_norm * ges_tod_n))

        ergebnisse[lbl] = {
            "kum_ausz_real": kum_ausz_r,
            "kum_ausz_nom": kum_ausz_n,
            "mon_rente_real": mon_rente_r,
            "mon_rente_nom": mon_rente_n,
            "rest_tod_real": rest_tod_r,
            "rest_tod_nom": rest_tod_n,
            "ges_tod_real": ges_tod_r,
            "ges_tod_nom": ges_tod_n,
            "ew_ausz_real": ew_ausz_r,
            "ew_ausz_nom": ew_ausz_n,
            "ew_ges_real": ew_ges_r,
            "ew_ges_nom": ew_ges_n,
            "start_rente_real": float(mon_rente_r[0]),
            "start_rente_nom": float(mon_rente_n[0]),
            "rente_85_real": float(mon_rente_r[min(entn_j, max(0, 85 - int(renteneintritt_alter)))]),
            "rente_85_nom": float(mon_rente_n[min(entn_j, max(0, 85 - int(renteneintritt_alter)))]),
            "rente_95_real": float(mon_rente_r[min(entn_j, max(0, 95 - int(renteneintritt_alter)))]),
            "rente_95_nom": float(mon_rente_n[min(entn_j, max(0, 95 - int(renteneintritt_alter)))]),
            "erschoepft_alter": (
                float(renteneintritt_alter + e["erschoepft_monat"] / 12.0)
                if e["erschoepft_monat"] is not None
                else None
            ),
            "verrentung_rf_eff": e["verrentung_rf_eff"],
            "verrentung_alter_eff": e["verrentung_alter_eff"],
        }

    # Break-even-Alter berechnen (ab wann Leibrente / Kombi den Entnahmeplan ueberholt)
    lbl_entn = modi_specs[0][0]
    lbl_lr = modi_specs[1][0]
    lbl_kombi = modi_specs[2][0]

    def _find_breakeven(arr_a: np.ndarray, arr_b: np.ndarray) -> Optional[int]:
        for k in range(1, len(alter_jahre)):
            if arr_a[k] > arr_b[k] * 1.002 + 500.0:
                return int(alter_jahre[k])
        return None

    be_lr_ausz_r = _find_breakeven(ergebnisse[lbl_lr]["kum_ausz_real"], ergebnisse[lbl_entn]["kum_ausz_real"])
    be_lr_ges_r = _find_breakeven(ergebnisse[lbl_lr]["ges_tod_real"], ergebnisse[lbl_entn]["ges_tod_real"])
    be_kb_ausz_r = _find_breakeven(ergebnisse[lbl_kombi]["kum_ausz_real"], ergebnisse[lbl_entn]["kum_ausz_real"])
    be_kb_ges_r = _find_breakeven(ergebnisse[lbl_kombi]["ges_tod_real"], ergebnisse[lbl_entn]["ges_tod_real"])

    be_lr_ausz_n = _find_breakeven(ergebnisse[lbl_lr]["kum_ausz_nom"], ergebnisse[lbl_entn]["kum_ausz_nom"])
    be_lr_ges_n = _find_breakeven(ergebnisse[lbl_lr]["ges_tod_nom"], ergebnisse[lbl_entn]["ges_tod_nom"])
    be_kb_ausz_n = _find_breakeven(ergebnisse[lbl_kombi]["kum_ausz_nom"], ergebnisse[lbl_entn]["kum_ausz_nom"])
    be_kb_ges_n = _find_breakeven(ergebnisse[lbl_kombi]["ges_tod_nom"], ergebnisse[lbl_entn]["ges_tod_nom"])

    return {
        "produkt": produkt_name,
        "alter_jahre": alter_jahre,
        "surv_prob": surv_full,
        "death_prob": death_norm,
        "renten_alter": int(renteneintritt_alter),
        "kombi_alter": kombi_alt,
        "lbl_entn": lbl_entn,
        "lbl_lr": lbl_lr,
        "lbl_kombi": lbl_kombi,
        "ergebnisse": ergebnisse,
        "breakeven_real": {
            "lr_ausz": be_lr_ausz_r,
            "lr_ges": be_lr_ges_r,
            "kombi_ausz": be_kb_ausz_r,
            "kombi_ges": be_kb_ges_r,
        },
        "breakeven_nom": {
            "lr_ausz": be_lr_ausz_n,
            "lr_ges": be_lr_ges_n,
            "kombi_ausz": be_kb_ausz_n,
            "kombi_ges": be_kb_ges_n,
        },
    }


def berechne_leibrente_produktvergleich(
    verrentungs_modus: str,
    feste_rendite_pa: float,
    anspar_jahre: int,
    renteneintritt_alter: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
    max_alter: int = 105,
) -> Dict[str, Any]:
    """
    Produktuebergreifender Direktvergleich der Leibrenten-Performance und des Netto-Kapitalstock-Verlaufs
    aller 5 Strategien bis `max_alter` fuer den gewaehlten Verrentungsmodus ("leibrente" oder "kombi").
    Das freie ETF-Depot laeuft mangels integrierter Verrentung als Entnahmeplan-Referenz mit.
    """
    entn_j = max(10, int(max_alter) - int(renteneintritt_alter))
    n_anspar_m = int(anspar_jahre) * 12
    n_entn_m = entn_j * 12
    n_tot_m = n_anspar_m + n_entn_m

    dates = pd.date_range("2026-01-01", periods=n_tot_m + 1, freq="MS")
    jahre_x = np.arange(n_tot_m + 1, dtype=float) / 12.0
    start_alter_eff = int(renteneintritt_alter) - int(anspar_jahre)
    alter_full_x = float(start_alter_eff) + jahre_x
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = dates.year.to_numpy()
    mo_arr = dates.month.to_numpy()
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    kombi_alt = max(int(renteneintritt_alter) + 1, min(int(max_alter) - 2, int(auszahlung.kombi_verrentung_alter)))
    modus_eff = "kombi" if verrentungs_modus == "kombi" else "leibrente"
    ausz_eff = replace(auszahlung, modus=modus_eff, kombi_verrentung_alter=kombi_alt)

    erg_all = simuliere_pfad(
        p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
        renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo, record_monthly_full=True,
        auszahlung=ausz_eff, record_monthly_cashflows=True,
        record_yearly_cashflows=True,
    )

    alter_jahre = np.arange(int(renteneintritt_alter), int(renteneintritt_alter) + entn_j + 1, dtype=int)
    _, surv_full, death_full = berechne_ueberlebenskurve(int(renteneintritt_alter), end_alter=int(renteneintritt_alter) + entn_j)
    death_norm = death_full / max(1e-9, float(np.sum(death_full)))

    strategien_daten: Dict[str, Dict[str, Any]] = {}
    for s in STRATEGIEN_REIHENFOLGE:
        e = erg_all[s]
        kum_ausz_r = np.zeros(entn_j + 1, dtype=float)
        kum_ausz_n = np.zeros(entn_j + 1, dtype=float)
        mon_rente_r = np.zeros(entn_j + 1, dtype=float)
        mon_rente_n = np.zeros(entn_j + 1, dtype=float)
        rest_tod_r = np.zeros(entn_j + 1, dtype=float)
        rest_tod_n = np.zeros(entn_j + 1, dtype=float)

        m_ar = e["m_ausz_netto_real"]
        m_an = e["m_ausz_netto_nom"]
        m_gr = e["m_garantie_rest_real"]
        m_gn = e["m_garantie_rest_nom"]
        m_nr = e["m_netto_real"]
        m_nn = e["m_netto_nom"]

        mon_rente_r[0] = float(m_ar[0]) if n_entn_m > 0 else 0.0
        mon_rente_n[0] = float(m_an[0]) if n_entn_m > 0 else 0.0
        rest_tod_r[0] = float(m_nr[n_anspar_m]) + (float(m_gr[0]) if n_entn_m > 0 else 0.0)
        rest_tod_n[0] = float(m_nn[n_anspar_m]) + (float(m_gn[0]) if n_entn_m > 0 else 0.0)

        for y_rel in range(1, entn_j + 1):
            m_end = y_rel * 12
            kum_ausz_r[y_rel] = float(np.sum(m_ar[:m_end]))
            kum_ausz_n[y_rel] = float(np.sum(m_an[:m_end]))
            mon_rente_r[y_rel] = float(np.mean(m_ar[m_end - 12 : m_end]))
            mon_rente_n[y_rel] = float(np.mean(m_an[m_end - 12 : m_end]))
            rest_tod_r[y_rel] = float(m_nr[n_anspar_m + m_end]) + float(m_gr[m_end - 1])
            rest_tod_n[y_rel] = float(m_nn[n_anspar_m + m_end]) + float(m_gn[m_end - 1])

        ges_tod_r = kum_ausz_r + rest_tod_r
        ges_tod_n = kum_ausz_n + rest_tod_n

        idx_85 = min(entn_j, max(0, 85 - int(renteneintritt_alter)))
        idx_90 = min(entn_j, max(0, 90 - int(renteneintritt_alter)))
        idx_100 = min(entn_j, max(0, 100 - int(renteneintritt_alter)))

        strategien_daten[s] = {
            "m_netto_real": m_nr,
            "m_netto_nom": m_nn,
            "kum_ausz_real": kum_ausz_r,
            "kum_ausz_nom": kum_ausz_n,
            "mon_rente_real": mon_rente_r,
            "mon_rente_nom": mon_rente_n,
            "ges_tod_real": ges_tod_r,
            "ges_tod_nom": ges_tod_n,
            "ew_ausz_real": float(np.sum(death_norm * kum_ausz_r)),
            "ew_ausz_nom": float(np.sum(death_norm * kum_ausz_n)),
            "ew_ges_real": float(np.sum(death_norm * ges_tod_r)),
            "ew_ges_nom": float(np.sum(death_norm * ges_tod_n)),
            "start_rente_real": float(mon_rente_r[0]),
            "start_rente_nom": float(mon_rente_n[0]),
            "rente_85_real": float(mon_rente_r[idx_85]),
            "rente_85_nom": float(mon_rente_n[idx_85]),
            "ausz_90_real": float(kum_ausz_r[idx_90]),
            "ausz_90_nom": float(kum_ausz_n[idx_90]),
            "ausz_100_real": float(kum_ausz_r[idx_100]),
            "ausz_100_nom": float(kum_ausz_n[idx_100]),
            "rb_netto_real": float(e["rentenbeg_netto_real"]),
            "rb_netto_nom": float(e["rentenbeg_netto_nom"]),
            "eigen_real": float(e["eigen_real"]),
            "eigen_nom": float(e["eigen_nom"]),
            "zulagen_real": float(e["zulagen_real"]),
            "zulagen_nom": float(e["zulagen_nom"]),
            "grundzulagen_real": float(e["grundzulagen_real"]),
            "grundzulagen_nom": float(e["grundzulagen_nom"]),
            "kinderzulagen_real": float(e["kinderzulagen_real"]),
            "kinderzulagen_nom": float(e["kinderzulagen_nom"]),
            "erstattung_real": float(e["erstattung_real"]),
            "erstattung_nom": float(e["erstattung_nom"]),
            "kum_entn_real": float(e["kum_entn_real"]),
            "kum_entn_nom": float(e["kum_entn_nom"]),
            "rest_netto_real": float(e["rest_netto_real"]),
            "rest_netto_nom": float(e["rest_netto_nom"]),
            "gesamt_netto_real": float(e["gesamt_netto_real"]),
            "gesamt_netto_nom": float(e["gesamt_netto_nom"]),
            "yr_eigen_real": e["yr_eigen_real"],
            "yr_eigen_nom": e["yr_eigen_nom"],
            "yr_zulage_real": e["yr_zulage_real"],
            "yr_zulage_nom": e["yr_zulage_nom"],
            "yr_grundzulage_real": e["yr_grundzulage_real"],
            "yr_grundzulage_nom": e["yr_grundzulage_nom"],
            "yr_kinderzulage_real": e["yr_kinderzulage_real"],
            "yr_kinderzulage_nom": e["yr_kinderzulage_nom"],
            "yr_erstattung_real": e["yr_erstattung_real"],
            "yr_erstattung_nom": e["yr_erstattung_nom"],
            "yr_ausz_real": e["yr_ausz_real"],
            "yr_ausz_nom": e["yr_ausz_nom"],
            "ist_verrentet": bool(e["ist_verrentet"]),
            "verrentung_alter_eff": e["verrentung_alter_eff"],
            "verrentung_rf_eff": e["verrentung_rf_eff"],
            "erschoepft_alter": (
                float(renteneintritt_alter + e["erschoepft_monat"] / 12.0)
                if e["erschoepft_monat"] is not None
                else None
            ),
        }

    return {
        "modus": modus_eff,
        "feste_rendite_pa": feste_rendite_pa,
        "anspar_jahre": int(anspar_jahre),
        "start_alter_eff": start_alter_eff,
        "renten_alter": int(renteneintritt_alter),
        "kombi_alter": kombi_alt,
        "max_alter": int(renteneintritt_alter) + entn_j,
        "alter_full_x": alter_full_x,
        "alter_jahre": alter_jahre,
        "surv_prob": surv_full,
        "leibrente_dynamik_pa": auszahlung.leibrente_dynamik_pa,
        "verrentungsquote": float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0)),
        "strategien": strategien_daten,
    }


def berechne_teilverrentung_tradeoff(
    produkt_name: str,
    verrentungs_modus: str,
    feste_rendite_pa: float,
    anspar_jahre: int,
    renteneintritt_alter: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    auszahlung: AuszahlungsOptionen,
    max_alter: int = 105,
) -> pd.DataFrame:
    """
    Vergleicht fuer ein verrentbares Produkt die Teil-Verrentungsquoten 0 %, 25 %, 50 %, 75 % und 100 %
    hinsichtlich lebenslang garantiertem Rentensockel, vererbbarem Restkapital bei Alter 90 sowie
    sterbetafelgewichtetem Erwartungsnutzen (real & nominal).
    """
    entn_j = max(10, int(max_alter) - int(renteneintritt_alter))
    n_anspar_m = int(anspar_jahre) * 12
    n_entn_m = entn_j * 12
    n_tot_m = n_anspar_m + n_entn_m

    _m_d = np.arange(n_tot_m + 1, dtype=np.int64)
    jahre_x = _m_d / 12.0
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = 2026 + (_m_d // 12)
    mo_arr = 1 + (_m_d % 12)
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    kombi_alt = max(int(renteneintritt_alter) + 1, min(int(max_alter) - 2, int(auszahlung.kombi_verrentung_alter)))
    modus_eff = "kombi" if verrentungs_modus == "kombi" else "leibrente"
    _, _, death_full = berechne_ueberlebenskurve(int(renteneintritt_alter), end_alter=int(renteneintritt_alter) + entn_j)
    death_norm = death_full / max(1e-9, float(np.sum(death_full)))
    idx_90 = min(entn_j, max(0, 90 - int(renteneintritt_alter)))

    # 100-%-Vollverrentung einmalig fuer exakten Sockel-Referenzwert berechnen
    ausz_100 = replace(auszahlung, modus=modus_eff, kombi_verrentung_alter=kombi_alt, verrentungsquote=1.0)
    e_100 = simuliere_pfad(
        p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
        renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo, strategien_filter=[produkt_name],
        record_monthly_full=True, auszahlung=ausz_100, record_monthly_cashflows=True,
    )[produkt_name]
    v_m_idx = int(e_100["verrentet_ab_m"]) if e_100["verrentet_ab_m"] is not None else 0
    # Fuer Hybrid ist der garantierte Sockel der AV-Leibrententeil (leibrente_real)
    if produkt_name == "Hybrid (Altersvorsorgedepot und ETF)":
        sockel_100_r = float(e_100["leibrente_real"] or 0.0)
        sockel_100_n = float(e_100["leibrente_nom"] or 0.0)
    else:
        sockel_100_r = float(e_100["m_ausz_netto_real"][min(n_entn_m - 1, v_m_idx)])
        sockel_100_n = float(e_100["m_ausz_netto_nom"][min(n_entn_m - 1, v_m_idx)])

    rows = []
    for q_pct in [0, 25, 50, 75, 100]:
        vq = q_pct / 100.0
        ausz_q = (
            replace(auszahlung, modus="entnahmeplan", verrentungsquote=0.0)
            if q_pct == 0
            else replace(auszahlung, modus=modus_eff, kombi_verrentung_alter=kombi_alt, verrentungsquote=vq)
        )
        e = simuliere_pfad(
            p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=reine_aktien_allo, strategien_filter=[produkt_name],
            record_monthly_full=True, auszahlung=ausz_q, record_monthly_cashflows=True,
        )[produkt_name]

        m_ar, m_an = e["m_ausz_netto_real"], e["m_ausz_netto_nom"]
        m_gr, m_gn = e["m_garantie_rest_real"], e["m_garantie_rest_nom"]
        m_nr, m_nn = e["m_netto_real"], e["m_netto_nom"]

        kum_r = np.zeros(entn_j + 1, dtype=float)
        kum_n = np.zeros(entn_j + 1, dtype=float)
        rest_r = np.zeros(entn_j + 1, dtype=float)
        rest_n = np.zeros(entn_j + 1, dtype=float)
        rest_r[0] = float(m_nr[n_anspar_m]) + float(m_gr[0])
        rest_n[0] = float(m_nn[n_anspar_m]) + float(m_gn[0])
        for y_rel in range(1, entn_j + 1):
            m_end = y_rel * 12
            kum_r[y_rel] = float(np.sum(m_ar[:m_end]))
            kum_n[y_rel] = float(np.sum(m_an[:m_end]))
            rest_r[y_rel] = float(m_nr[n_anspar_m + m_end]) + float(m_gr[m_end - 1])
            rest_n[y_rel] = float(m_nn[n_anspar_m + m_end]) + float(m_gn[m_end - 1])

        ew_ges_r = float(np.sum(death_norm * (kum_r + rest_r)))
        ew_ges_n = float(np.sum(death_norm * (kum_n + rest_n)))

        rows.append({
            "Quote_Label": f"{q_pct} % Verrentung",
            "Quote_Pct": q_pct,
            "Sockel_Real": sockel_100_r * vq,
            "Sockel_Nom": sockel_100_n * vq,
            "Rest90_Real": float(rest_r[idx_90]),
            "Rest90_Nom": float(rest_n[idx_90]),
            "Kum90_Real": float(kum_r[idx_90]),
            "Kum90_Nom": float(kum_n[idx_90]),
            "EW_Ges_Real": ew_ges_r,
            "EW_Ges_Nom": ew_ges_n,
        })
    return pd.DataFrame(rows)


def berechne_risiko_nutzen_vergleich(
    produkt_name: str,
    aktuelle_sparrate_real: float,
    wunsch_rente_real: float,
    max_pleite_pct: float,
    kurse_m: pd.Series,
    anspar_jahre: int,
    entnahme_jahre: int,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    kalibrierung: BootstrapKalibrierung,
    auszahlung: AuszahlungsOptionen,
    block_monate: int = 36,
    n_boot_pfade: int = 120,
    seed: int = 42,
) -> Dict[str, Any]:
    """
    Stochastischer Risiko-Nutzen-Vergleich (Block-Bootstrap) fuer ein verrentbares Produkt:
    Vergleicht direkt fuer identische Wunschrente & Laufzeit:
      1) Entnahmeplan (0 % verrentet, max. Pleitegrenze X %)
      2) Kombi-Leibrente (ab gewaehltem Kombi-Alter, mit gewaehlter Quote)
      3) Sofortige Leibrente ab Rentenbeginn (mit gewaehlter Quote)
      4) Referenz: Freies ETF-Depot (Entnahmeplan)
    Ermittelt jeweils benoetigte Start-Sparrate, sichere Monatsrente und Median-Nachlass am Laufzeitende.
    """
    n_anspar_m = int(anspar_jahre) * 12
    n_tot_m = (int(anspar_jahre) + int(entnahme_jahre)) * 12
    n_gen = max(60, min(100, int(n_boot_pfade)))
    paths_all, y_arr, mo_arr = _generiere_bootstrap_pfade_kalibriert(
        kurse_m, int(anspar_jahre), int(entnahme_jahre), n_gen, int(block_monate), int(seed), kalibrierung
    )
    order = np.argsort(paths_all[:, -1])
    n_use = min(45, paths_all.shape[0])
    idx_sel = order[np.linspace(0, paths_all.shape[0] - 1, n_use, dtype=int)]
    pfade = [(paths_all[i], y_arr, mo_arr, int(i)) for i in idx_sel]
    max_fail = int(np.floor(n_use * (max_pleite_pct / 100.0) + 1e-9))

    infl_start = (1.0 + makro.inflation_pa) ** int(anspar_jahre)
    kombi_alt = max(int(renteneintritt_alter) + 1, int(auszahlung.kombi_verrentung_alter))
    vq = float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0))
    vq_eff_lr = vq if vq > 0.01 else 1.0
    vq_lbl = f"{int(round(vq_eff_lr * 100))} %"

    szenarien = [
        (
            f"Entnahmeplan (max. {int(round(max_pleite_pct))} % Pleiterisiko)",
            produkt_name,
            replace(auszahlung, modus="entnahmeplan", verrentungsquote=0.0),
            f"Bis zu {int(round(max_pleite_pct))} % Pleite (Kapital bleibt voll investiert & vererbbar)",
        ),
        (
            f"Kombi-Leibrente ab Alter {kombi_alt} ({vq_lbl} verrentet)",
            produkt_name,
            replace(auszahlung, modus="kombi", kombi_verrentung_alter=kombi_alt, verrentungsquote=vq_eff_lr),
            (
                f"0 % Ausfall ab Alter {kombi_alt} (100 % verrentet)"
                if (vq_eff_lr >= 0.999 and produkt_name != "Hybrid (Altersvorsorgedepot und ETF)")
                else f"Garantierter Rentensockel ab Alter {kombi_alt} + investierter Rest"
            ),
        ),
        (
            f"Leibrente ab Alter {renteneintritt_alter} ({vq_lbl} verrentet)",
            produkt_name,
            replace(auszahlung, modus="leibrente", verrentungsquote=vq_eff_lr),
            (
                "0 % Ausfallrisiko ab Rentenbeginn (lebenslang garantiert)"
                if (vq_eff_lr >= 0.999 and produkt_name != "Hybrid (Altersvorsorgedepot und ETF)")
                else "Garantierter Rentensockel ab Rentenbeginn + investierter Rest"
            ),
        ),
        (
            f"Referenz: Freies ETF-Depot (max. {int(round(max_pleite_pct))} % Pleite)",
            "Freies ETF-Depot",
            replace(auszahlung, modus="entnahmeplan", verrentungsquote=0.0),
            f"Bis zu {int(round(max_pleite_pct))} % Pleite (0 % Verrentung, volle Liquidität)",
        ),
    ]

    ergebnisse = []
    for lbl, strat, ausz_s, risk_txt in szenarien:
        def _ok(sparrate_r: float, rente_r: float) -> bool:
            fails = 0
            for p_arr, y_a, mo_a, seed_off in pfade:
                e = simuliere_pfad(
                    p_arr, y_a, mo_a, n_anspar_monate=n_anspar_m,
                    start_budget_real=sparrate_r, ziel_entnahme_real=rente_r,
                    renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                    allokation=allokation, strategien_filter=[strat], makro_seed_offset=seed_off,
                    makro_aktien_kopplung=kalibrierung.makro_aktien_kopplung, auszahlung=ausz_s,
                )[strat]
                if (e["erschoepft_monat"] is not None) or (e["wunschrente_unterdeckt_monat"] is not None):
                    fails += 1
                    if fails > max_fail:
                        return False
            return True

        # 1. Benoetigte Start-Sparrate fuer Wunschrente
        lo_s, hi_s = 25.0, max(500.0, wunsch_rente_real * 0.50)
        while (not _ok(hi_s, wunsch_rente_real)) and hi_s < 25_000.0:
            lo_s = hi_s
            hi_s *= 1.8
        for _ in range(9):
            mid = 0.5 * (lo_s + hi_s)
            if _ok(mid, wunsch_rente_real):
                hi_s = mid
            else:
                lo_s = mid
        req_spar = float(hi_s)

        # 2. Moegliche sichere Monatsrente bei aktueller Sparrate
        lo_r, hi_r = 50.0, max(1500.0, aktuelle_sparrate_real * 5.0)
        while _ok(aktuelle_sparrate_real, hi_r) and hi_r < 40_000.0:
            lo_r = hi_r
            hi_r *= 1.8
        for _ in range(9):
            mid = 0.5 * (lo_r + hi_r)
            if _ok(aktuelle_sparrate_real, mid):
                lo_r = mid
            else:
                hi_r = mid
        sich_rente = float(lo_r)

        # 3. Median-Nachlass & Median-Gesamtnutzen bei benoetigter Sparrate (15 geschichtete Pfade)
        idx_m = np.linspace(0, n_use - 1, min(15, n_use), dtype=int)
        rest_r_list, rest_n_list, ges_r_list, ges_n_list = [], [], [], []
        for ii in idx_m:
            p_arr, y_a, mo_a, seed_off = pfade[int(ii)]
            e_m = simuliere_pfad(
                p_arr, y_a, mo_a, n_anspar_monate=n_anspar_m,
                start_budget_real=req_spar, ziel_entnahme_real=wunsch_rente_real,
                renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                allokation=allokation, strategien_filter=[strat], makro_seed_offset=seed_off,
                makro_aktien_kopplung=kalibrierung.makro_aktien_kopplung, auszahlung=ausz_s,
            )[strat]
            rest_r_list.append(e_m["rest_netto_real"])
            rest_n_list.append(e_m["rest_netto_nom"])
            ges_r_list.append(e_m["gesamt_netto_real"])
            ges_n_list.append(e_m["gesamt_netto_nom"])

        ergebnisse.append({
            "Form": lbl,
            "Strategie": strat,
            "Risiko_Profil": risk_txt,
            "Req_Sparrate_Real": req_spar,
            "Sichere_Rente_Real": sich_rente,
            "Sichere_Rente_Nom_Start": sich_rente * infl_start,
            "Med_Rest_Real": float(np.median(rest_r_list)),
            "Med_Rest_Nom": float(np.median(rest_n_list)),
            "Med_Gesamt_Real": float(np.median(ges_r_list)),
            "Med_Gesamt_Nom": float(np.median(ges_n_list)),
        })

    return {
        "produkt": produkt_name,
        "wunsch_rente_real": wunsch_rente_real,
        "aktuelle_sparrate_real": aktuelle_sparrate_real,
        "max_pleite_pct": max_pleite_pct,
        "anspar_jahre": int(anspar_jahre),
        "entnahme_jahre": int(entnahme_jahre),
        "kombi_alter": kombi_alt,
        "verrentungsquote_pct": int(round(vq_eff_lr * 100)),
        "df": pd.DataFrame(ergebnisse),
    }


# =============================================================================
# 6. UI-HILFSFUNKTIONEN & DARK-MODE-PLOTLY-VISUALISIERUNGEN
# =============================================================================

def _fmt_eur(val: float) -> str:
    return f"{val:,.0f} Euro".replace(",", ".")


def _fmt_eur2(val: float) -> str:
    return f"{val:,.2f} Euro".replace(",", "_").replace(".", ",").replace("_", ".")


def _fmt_pct(val_ratio: float, dec: int = 2) -> str:
    return f"{val_ratio * 100.0:.{dec}f} %".replace(".", ",")


def _fmt_num(val: float, dec: int = 1) -> str:
    return f"{val:,.{dec}f}".replace(",", "_").replace(".", ",").replace("_", ".")


def _fmt_delta_kurz(val: float) -> str:
    if abs(val) >= 1_000_000:
        return f"{val / 1_000_000:+.2f} Mio. Euro".replace(".", ",")
    if abs(val) >= 1_000:
        return f"{val / 1_000:+.0f} T Euro"
    return f"{val:+.0f} Euro"


def _fmt_slider_bound(val: float | int, unit: str, fmt: Optional[str]) -> str:
    if isinstance(val, int):
        s = f"{val:,}".replace(",", ".")
    elif fmt and "f" in fmt:
        try:
            s = (fmt % float(val)).replace(".", ",")
        except Exception:
            s = f"{float(val):.2f}".replace(".", ",")
    else:
        s = f"{float(val):g}".replace(".", ",")
    return f"{s} {unit}".strip()


def _render_fullwidth_label(container: Any, label: str, full_help: str) -> None:
    """Rendert die Regler-Ueberschrift ueber die volle Breite inklusive nativem Hover-Tooltip (?)."""
    md_fn = getattr(container, "markdown", st.markdown)
    try:
        has_help = "help" in inspect.signature(md_fn).parameters
    except (TypeError, ValueError):
        has_help = False

    if has_help:
        md_fn(
            f'<span class="sl-lbl-txt">{html.escape(label)}</span>',
            unsafe_allow_html=True,
            help=full_help,
        )
    else:
        esc_h = html.escape(full_help, quote=True)
        md_fn(
            f'<div class="sl-hdr-fb" title="{esc_h}">'
            f'<span>{html.escape(label)}</span>'
            f'<span class="sl-hdr-q" title="{esc_h}">?</span>'
            f'</div>',
            unsafe_allow_html=True,
        )


def _slider_mit_eingabe(
    label: str,
    min_value: float | int,
    max_value: float | int,
    value: float | int,
    step: float | int,
    key: str,
    help_text: str = "",
    exact_step: Optional[float | int] = None,
    unit: str = "",
    fmt: Optional[str] = None,
    disabled: bool = False,
    cols: Optional[Tuple[Any, Any]] = None,
    label_container: Optional[Any] = None,
    col_ratio: Tuple[float, float] = (2.15, 0.95),
) -> float | int:
    """
    Synchronisierter Schieberegler mit direkter exakter Zahleneingabe daneben:
    - Die Ueberschrift inkl. ausfuehrlichem ?-Hover-Tooltip (mit Intervallgrenzen) nutzt die
      volle Breite ueber Regler und Eingabefeld (kein unnoetiger Zeilenumbruch).
    - Die Eingabebox besitzt weder eigene Beschriftung noch eigenes ?-Symbol.
    - Aenderungen am Schieberegler oder im Eingabefeld werden bidirektional synchronisiert.
    """
    is_int = (
        isinstance(min_value, int)
        and isinstance(max_value, int)
        and isinstance(step, int)
        and (exact_step is None or isinstance(exact_step, int))
    )
    cast = int if is_int else float

    min_v = cast(min_value)
    max_v = cast(max_value)
    if max_v < min_v:
        max_v = min_v
    step_v = cast(step)
    ex_step_v = cast(exact_step if exact_step is not None else step)
    def_v = cast(max(min_v, min(max_v, value)))

    val_key = f"{key}__val"
    sl_key = f"{key}__sl"
    ni_key = f"{key}__ni"

    if val_key not in st.session_state:
        st.session_state[val_key] = def_v
    cur_v = cast(max(min_v, min(max_v, st.session_state[val_key])))
    st.session_state[val_key] = cur_v

    if sl_key not in st.session_state:
        st.session_state[sl_key] = cur_v
    else:
        sl_cur = cast(st.session_state[sl_key])
        if sl_cur < min_v or sl_cur > max_v:
            st.session_state[sl_key] = cur_v

    if ni_key not in st.session_state:
        st.session_state[ni_key] = cur_v
    else:
        ni_cur = cast(st.session_state[ni_key])
        if ni_cur < min_v or ni_cur > max_v:
            st.session_state[ni_key] = cur_v

    def _on_sl_change() -> None:
        v_new = cast(max(min_v, min(max_v, st.session_state[sl_key])))
        st.session_state[val_key] = v_new
        st.session_state[ni_key] = v_new

    def _on_ni_change() -> None:
        v_new = cast(max(min_v, min(max_v, st.session_state[ni_key])))
        st.session_state[val_key] = v_new
        st.session_state[sl_key] = v_new
        st.session_state[ni_key] = v_new

    min_s = _fmt_slider_bound(min_v, unit, fmt)
    max_s = _fmt_slider_bound(max_v, unit, fmt)
    step_s = _fmt_slider_bound(step_v, unit, fmt)
    ex_s = _fmt_slider_bound(ex_step_v, unit, fmt)
    bounds_line = f"Zulässiger Bereich: {min_s} bis {max_s} | Regler-Schritt: {step_s} | Exakte Eingabe: {ex_s}."
    full_help = f"{help_text.strip()}\n\n{bounds_line}" if help_text.strip() else bounds_line

    # Vollbreiten-Ueberschrift inkl. ?-Tooltip oberhalb von Regler + Eingabebox
    _render_fullwidth_label(label_container if label_container is not None else st, label, full_help)

    c_sl, c_ni = cols if cols is not None else st.columns(list(col_ratio))
    sl_kwargs: Dict[str, Any] = dict(
        label=label,
        min_value=min_v,
        max_value=max_v,
        step=step_v,
        key=sl_key,
        on_change=_on_sl_change,
        label_visibility="collapsed",
        disabled=disabled,
    )
    ni_kwargs: Dict[str, Any] = dict(
        label=f"{label} exakt",
        min_value=min_v,
        max_value=max_v,
        step=ex_step_v,
        key=ni_key,
        on_change=_on_ni_change,
        label_visibility="collapsed",
        disabled=disabled,
    )
    if fmt is not None:
        sl_kwargs["format"] = fmt
        ni_kwargs["format"] = fmt

    c_sl.slider(**sl_kwargs)
    c_ni.number_input(**ni_kwargs)
    return cast(st.session_state[val_key])


def _render_kpi_grid(cards: List[Tuple[str, str, str, bool]]) -> None:
    items_html = []
    for label, value, sub, is_winner in cards:
        cls = "kpi-card kpi-winner" if is_winner else "kpi-card"
        items_html.append(
            f'<div class="{cls}">'
            f'<div class="kpi-label">{label}</div>'
            f'<div class="kpi-value">{value}</div>'
            f'<div class="kpi-sub">{sub}</div>'
            f'</div>'
        )
    st.markdown(f'<div class="kpi-grid">{"".join(items_html)}</div>', unsafe_allow_html=True)


def render_doc_table(
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[str]] = None,
) -> None:
    """Rendert mehrzeilig umbrechende HTML-Tabellen fuer Erklaerungen (kein Abschneiden)."""
    colgroup = ""
    if col_widths:
        colgroup = "<colgroup>" + "".join(f'<col style="width:{w};">' for w in col_widths) + "</colgroup>"
    thead = "<thead><tr>" + "".join(f"<th>{html.escape(str(h))}</th>" for h in headers) + "</tr></thead>"
    body_rows = []
    for r in rows:
        tds = "".join(f"<td>{html.escape(str(cell))}</td>" for cell in r)
        body_rows.append(f"<tr>{tds}</tr>")
    tbody = "<tbody>" + "".join(body_rows) + "</tbody>"
    st.markdown(
        f'<div class="doc-table-wrap"><table class="doc-table">{colgroup}{thead}{tbody}</table></div>',
        unsafe_allow_html=True,
    )


def _base_plotly_layout(
    title_main: str,
    title_sub: str,
    x_title: str,
    y_title: str,
    height: int = 580,
    bottom_margin: int = 165,
    legend_y: float = -0.24,
) -> Dict[str, Any]:
    title_html = (
        f"<b>{title_main}</b>"
        f"<br><span style='font-size:12px;font-weight:normal;color:#94A3B8'>{title_sub}</span>"
    )
    return {
        "template": "plotly_dark",
        "separators": ",.",
        "title": {
            "text": title_html,
            "font": {
                "size": 15,
                "color": "#F8FAFC",
                "family": "Inter, Segoe UI, sans-serif",
            },
            "x": 0.0,
            "xanchor": "left",
            "y": 0.972,
            "yanchor": "top",
        },
        "font": {
            "family": "Inter, Segoe UI, sans-serif",
            "size": 12,
            "color": "#E2E8F0",
        },
        "paper_bgcolor": "#111827",
        "plot_bgcolor": "#0F172A",
        "height": height,
        "hovermode": "x unified",
        "hoverlabel": {
            "bgcolor": "#1E293B",
            "bordercolor": "#475569",
            "font": {"size": 12, "color": "#F8FAFC"},
        },
        "margin": {"l": 95, "r": 30, "t": 108, "b": bottom_margin},
        "xaxis": {
            "title": {
                "text": x_title,
                "font": {"size": 12, "color": "#CBD5E1"},
                "standoff": 14,
            },
            "showgrid": True,
            "gridcolor": "#1F2937",
            "gridwidth": 1,
            "zeroline": False,
            "linecolor": "#334155",
            "tickfont": {"color": "#CBD5E1"},
        },
        "yaxis": {
            "title": {
                "text": y_title,
                "font": {"size": 12, "color": "#CBD5E1"},
                "standoff": 10,
            },
            "showgrid": True,
            "gridcolor": "#1F2937",
            "gridwidth": 1,
            "zeroline": True,
            "zerolinecolor": "#475569",
            "linecolor": "#334155",
            "tickfont": {"color": "#CBD5E1"},
            "tickformat": ",.0f",
        },
        "legend": {
            "orientation": "h",
            "yanchor": "top",
            "y": legend_y,
            "xanchor": "left",
            "x": 0.0,
            "bgcolor": "#162032",
            "bordercolor": "#334155",
            "borderwidth": 1,
            "font": {"size": 11, "color": "#E2E8F0"},
            "tracegroupgap": 6,
        },
    }


def plot_deterministischer_verlauf_plotly(
    det_res: Dict[str, Dict], jahre_x: np.ndarray, anspar_jahre: int, feste_rendite_pa: float, is_real: bool,
    start_alter: int = 26,
) -> go.Figure:
    sort_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
    order = sorted(det_res.keys(), key=lambda k: det_res[k][sort_key], reverse=True)
    key_m = "m_netto_real" if is_real else "m_netto_nom"
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    alter_x = float(start_alter) + jahre_x
    renten_alt_x = float(start_alter + anspar_jahre)

    fig = go.Figure()
    fig.add_vrect(x0=float(alter_x[0]), x1=renten_alt_x, fillcolor="rgba(59, 130, 246, 0.09)", layer="below", line_width=0)
    fig.add_vrect(x0=renten_alt_x, x1=float(alter_x[-1]), fillcolor="rgba(245, 158, 11, 0.09)", layer="below", line_width=0)
    fig.add_vline(x=renten_alt_x, line_dash="dash", line_color="#94A3B8", line_width=1.3)

    fig.add_annotation(x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="bottom",
                       font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#1D4ED8", borderpad=4)
    fig.add_annotation(x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="bottom",
                       font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#B45309", borderpad=4)

    for s in order:
        fig.add_trace(go.Scatter(
            x=alter_x, y=det_res[s][key_m], mode="lines", name=s,
            line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.8 if "Hybrid" in s else 2.2),
            hovertemplate="%{y:,.0f} Euro",
        ))

    layout = _base_plotly_layout(
        title_main="Netto-Kapitalstock im Lebensverlauf bei fester Verzinsung",
        title_sub=f"Feste Jahresrendite: {feste_rendite_pa * 100:.2f} Prozent vor Produktkosten | Alter {start_alter} → {int(renten_alt_x)} → {int(round(alter_x[-1]))} | Darstellung: {unit_lbl}".replace(".", ","),
        x_title="Lebensalter (Jahre)",
        y_title=f"Netto-Kapitalstock ({unit_lbl})",
        height=560, bottom_margin=165, legend_y=-0.25,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    layout["xaxis"]["hoverformat"] = ".1f"
    fig.update_layout(**layout)
    return fig


def plot_vermoegenszerlegung_plotly(det_res: Dict[str, Dict], is_real: bool) -> go.Figure:
    """Eigenstaendiges Vollbreiten-Diagramm: Gesamtnutzen nach Steuern (Netto-Auszahlungen vs. Restkapital)."""
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    g_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
    order = sorted(det_res.keys(), key=lambda k: det_res[k][g_key], reverse=False)

    entn = [det_res[k]["kum_entn_real" if is_real else "kum_entn_nom"] for k in order]
    rest = [det_res[k]["rest_netto_real" if is_real else "rest_netto_nom"] for k in order]
    ges = [e + r for e, r in zip(entn, rest)]

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=order, x=entn, orientation="h", name="Kumulierte Netto-Auszahlungen (Rente)",
        marker_color="#38BDF8",
        hovertemplate="<b>%{y}</b><br>Kumulierte Netto-Auszahlungen: %{x:,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=order, x=rest, orientation="h", name="Netto-Restkapital am Laufzeitende",
        marker_color="#14B8A6",
        text=[f"  {_fmt_eur(g)}" for g in ges],
        textposition="outside",
        textfont=dict(size=11, color="#F8FAFC"),
        cliponaxis=False,
        hovertemplate="<b>%{y}</b><br>Netto-Restkapital am Ende: %{x:,.0f} Euro<extra></extra>",
    ))

    max_x = max(100_000.0, max(ges) * 1.24)
    layout = _base_plotly_layout(
        title_main="Zusammensetzung des Gesamtnutzens nach Steuern (Produktvergleich)",
        title_sub=f"Aufteilung in kumulierte Netto-Auszahlungen und verbleibendes Netto-Restkapital | Darstellung: {unit_lbl}",
        x_title=f"Euro ({unit_lbl})",
        y_title="",
        height=440, bottom_margin=125, legend_y=-0.27,
    )
    layout["barmode"] = "stack"
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 245
    layout["margin"]["r"] = 60
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["xaxis"]["range"] = [0, max_x]
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_abzugszerlegung_plotly(det_res: Dict[str, Dict], is_real: bool) -> go.Figure:
    """Eigenstaendiges Vollbreiten-Diagramm: Steuern und direkte Produktkosten je Strategie."""
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    g_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
    order = sorted(det_res.keys(), key=lambda k: det_res[k][g_key], reverse=False)

    dir_k = [det_res[k]["direkte_kosten_real" if is_real else "direkte_kosten_nom"] for k in order]
    vap_s = [det_res[k]["vap_steuer_real" if is_real else "vap_steuer_nom"] for k in order]
    ent_s = [det_res[k]["entn_steuer_real" if is_real else "entn_steuer_nom"] for k in order]
    lat_s = [det_res[k]["latente_reststeuer_real" if is_real else "latente_reststeuer_nom"] for k in order]
    tot_abz = [a + b + c + d for a, b, c, d in zip(dir_k, vap_s, ent_s, lat_s)]

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=order, x=dir_k, orientation="h", name="Direkte Kosten (Abschluss, Beitrag, Stück, Auszahlung)",
        marker_color="#FB7185",
        hovertemplate="<b>%{y}</b><br>Direkte Produktkosten: %{x:,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=order, x=vap_s, orientation="h", name="Laufende Steuern (Vorabpauschale und Zinsen)",
        marker_color="#A78BFA",
        hovertemplate="<b>%{y}</b><br>Laufende Steuern: %{x:,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=order, x=ent_s, orientation="h", name="Auszahlungssteuern",
        marker_color="#F59E0B",
        hovertemplate="<b>%{y}</b><br>Auszahlungssteuern: %{x:,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=order, x=lat_s, orientation="h", name="Latente Steuer auf Restkapital",
        marker_color="#64748B",
        text=[f"  {_fmt_eur(t)}" for t in tot_abz],
        textposition="outside",
        textfont=dict(size=11, color="#F8FAFC"),
        cliponaxis=False,
        hovertemplate="<b>%{y}</b><br>Latente Steuer auf Restkapital: %{x:,.0f} Euro<extra></extra>",
    ))

    max_x = max(50_000.0, max(tot_abz) * 1.24)
    layout = _base_plotly_layout(
        title_main="Steuern und direkte Produktkosten im Vergleich",
        title_sub=f"Ohne laufende prozentuale Guthabengebühren (TER/Gamma/Depotgebühr wirken direkt auf den Kurs) | Darstellung: {unit_lbl}",
        x_title=f"Euro ({unit_lbl})",
        y_title="",
        height=470, bottom_margin=155, legend_y=-0.27,
    )
    layout["barmode"] = "stack"
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 245
    layout["margin"]["r"] = 60
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["xaxis"]["range"] = [0, max_x]
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_tornado_einfluss_plotly(
    df_tornado: pd.DataFrame,
    produkt_a: str,
    is_real: bool,
    produkt_b: Optional[str] = None,
) -> go.Figure:
    unit_lbl = "real" if is_real else "nominal"
    col_l = "Delta_Real_Niedrig" if is_real else "Delta_Nom_Niedrig"
    col_h = "Delta_Real_Hoch" if is_real else "Delta_Nom_Hoch"
    col_nl = "Neu_Real_Niedrig" if is_real else "Neu_Nom_Niedrig"
    col_nh = "Neu_Real_Hoch" if is_real else "Neu_Nom_Hoch"
    basis_v = float(df_tornado["Basis_Real" if is_real else "Basis_Nom"].iloc[0])

    ist_vergleich = produkt_b is not None
    if ist_vergleich:
        title_m = f"Direkter Produktvergleich (Tornado): {produkt_a} minus {produkt_b}"
        basis_fmt = f"{basis_v:+,.0f} Euro".replace(",", ".")
        title_sub = (
            f"Aktueller Basis-Abstand: {basis_fmt} ({unit_lbl}) | "
            f"Positiv (+) stärkt {produkt_a} · Negativ (-) stärkt {produkt_b}"
        )
        x_title = f"Veränderung des Abstands ({produkt_a} minus {produkt_b}, Euro, {unit_lbl})"
        hover_neu_lbl = "Neuer Gesamtabstand (A minus B)"
        hover_neu_fmt = "%{customdata[3]:+,.0f} Euro"
    else:
        title_m = f"Einfluss-Analyse (Tornado): {produkt_a}"
        title_sub = (
            f"Aktuelles Gesamtergebnis (Auszahlungen + Restkapital): {_fmt_eur(basis_v)} ({unit_lbl}) | "
            f"Jede Variable wird einzeln im angegebenen Intervall variiert"
        )
        x_title = f"Veränderung gegenüber aktuellem Basisszenario (Euro, {unit_lbl})"
        hover_neu_lbl = "Neues Gesamtergebnis nach Steuern"
        hover_neu_fmt = "%{customdata[3]:,.0f} Euro"

    df_s = df_tornado.copy()
    # Sortiere nach groesster Gesamtwirkung (Spanne inkl. einseitiger Ausschlaege)
    df_s["Span"] = np.maximum(
        (df_s[col_h] - df_s[col_l]).abs(),
        np.maximum(df_s[col_l].abs(), df_s[col_h].abs()),
    )
    df_s = df_s.sort_values("Span", ascending=True)

    x_lo_vals = df_s[col_l].to_numpy()
    x_hi_vals = df_s[col_h].to_numpy()
    neu_lo_vals = df_s[col_nl].to_numpy()
    neu_hi_vals = df_s[col_nh].to_numpy()

    # Saubere Textlabels; bei gleichem Vorzeichen nur groesseres Ende aussen beschriften, kleineres innen/knapp
    txt_lo = []
    txt_hi = []
    for lbl_l, lbl_h, v_l, v_h in zip(df_s["Label_Niedrig"], df_s["Label_Hoch"], x_lo_vals, x_hi_vals):
        t_l = f"{lbl_l}: {_fmt_delta_kurz(v_l)}" if abs(v_l) >= 500 else f"{lbl_l}: 0 Euro"
        t_h = f"{lbl_h}: {_fmt_delta_kurz(v_h)}" if abs(v_h) >= 500 else f"{lbl_h}: 0 Euro"
        # Verhindere Label-Ueberlappung falls beide Balken auf derselben Seite liegen
        if (v_l * v_h > 0) and abs(v_l - v_h) < max(abs(v_l), abs(v_h)) * 0.45:
            if abs(v_l) <= abs(v_h):
                t_l = ""
            else:
                t_h = ""
        txt_lo.append(t_l)
        txt_hi.append(t_h)

    fig = go.Figure()
    fig.add_vline(x=0.0, line_color="#E2E8F0", line_width=1.6)

    fig.add_trace(go.Bar(
        y=df_s["Achse_Label"],
        x=x_lo_vals,
        orientation="h",
        name="Untere Intervallgrenze (niedrigerer Parameterwert)",
        marker=dict(color="rgba(96, 165, 250, 0.88)", line=dict(color="#93C5FD", width=0.8)),
        text=txt_lo,
        textposition="outside",
        textfont=dict(size=10.5, color="#BFDBFE"),
        cliponaxis=False,
        customdata=np.column_stack([df_s["Variable"], df_s["Label_Basis"], df_s["Label_Niedrig"], neu_lo_vals]),
        hovertemplate=(
            "<b>%{customdata[0]}</b><br>"
            "Aktuelle Basis: %{customdata[1]}<br>"
            "Getestete Untergrenze: %{customdata[2]}<br>"
            "Veränderung gegenüber Basis: %{x:+,.0f} Euro<br>"
            f"{hover_neu_lbl}: {hover_neu_fmt}<extra></extra>"
        ),
    ))
    fig.add_trace(go.Bar(
        y=df_s["Achse_Label"],
        x=x_hi_vals,
        orientation="h",
        name="Obere Intervallgrenze (höherer Parameterwert)",
        marker=dict(color="rgba(45, 212, 191, 0.88)", line=dict(color="#5EEAD4", width=0.8)),
        text=txt_hi,
        textposition="outside",
        textfont=dict(size=10.5, color="#99F6E4"),
        cliponaxis=False,
        customdata=np.column_stack([df_s["Variable"], df_s["Label_Basis"], df_s["Label_Hoch"], neu_hi_vals]),
        hovertemplate=(
            "<b>%{customdata[0]}</b><br>"
            "Aktuelle Basis: %{customdata[1]}<br>"
            "Getestete Obergrenze: %{customdata[2]}<br>"
            "Veränderung gegenüber Basis: %{x:+,.0f} Euro<br>"
            f"{hover_neu_lbl}: {hover_neu_fmt}<extra></extra>"
        ),
    ))

    min_x = float(min(0.0, x_lo_vals.min(), x_hi_vals.min()))
    max_x = float(max(0.0, x_lo_vals.max(), x_hi_vals.max()))
    span_x = max(10_000.0, max_x - min_x)

    n_rows = len(df_s)
    fig_height = max(520, 200 + 58 * n_rows)
    legend_y = -0.18 if n_rows >= 9 else -0.22

    layout = _base_plotly_layout(
        title_main=title_m,
        title_sub=title_sub,
        x_title=x_title,
        y_title="",
        height=fig_height, bottom_margin=140, legend_y=legend_y,
    )
    layout["barmode"] = "overlay"
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 295
    layout["margin"]["r"] = 55
    layout["xaxis"]["tickformat"] = "+,.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["xaxis"]["range"] = [min_x - span_x * 0.34, max_x + span_x * 0.34]
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_strategie_verteilung_vergleich_plotly(
    summary_df: pd.DataFrame, methode_label: str, unit_lbl: str
) -> go.Figure:
    col_med = "Median Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)"
    col_p10 = "10. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)"
    col_p90 = "90. Perzentil Gesamtauszahlungen plus Endvermögen nach Steuern (Euro)"
    col_entn = "Median kumulierte Netto-Auszahlungen (Euro)"
    col_rest = "Median Netto-Endvermögen am Laufzeitende (Euro)"

    df_s = summary_df.sort_values(col_med, ascending=True)
    y_lbls = df_s["Strategie"].tolist()
    p10 = df_s[col_p10].to_numpy()
    med = df_s[col_med].to_numpy()
    p90 = df_s[col_p90].to_numpy()
    m_entn = df_s[col_entn].to_numpy()
    m_rest = df_s[col_rest].to_numpy()
    pleite_col = [c for c in df_s.columns if "Pleitewahrscheinlichkeit" in c][0]
    pleiten = df_s[pleite_col].to_numpy()

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=y_lbls,
        x=p90 - p10,
        base=p10,
        orientation="h",
        name="Kernbereich (10. bis 90. Perzentil)",
        marker=dict(color="rgba(45, 212, 191, 0.22)", line=dict(color="#2DD4BF", width=1.5)),
        customdata=np.column_stack([p10, med, p90, m_entn, m_rest, pleiten]),
        hovertemplate=(
            "<b>%{y}</b><br>"
            "10. Perzentil (Pechpfad): %{customdata[0]:,.0f} Euro<br>"
            "<b>Median Gesamtnutzen nach Steuern: %{customdata[1]:,.0f} Euro</b><br>"
            "  davon Median Netto-Auszahlungen: %{customdata[3]:,.0f} Euro<br>"
            "  davon Median Netto-Endvermögen: %{customdata[4]:,.0f} Euro<br>"
            "90. Perzentil (Glückspfad): %{customdata[2]:,.0f} Euro<br>"
            "Pleitewahrscheinlichkeit: %{customdata[5]:.1f} Prozent<extra></extra>"
        ),
    ))
    fig.add_trace(go.Scatter(
        y=y_lbls,
        x=med,
        mode="markers+text",
        name="Median (kumulierte Netto-Auszahlungen plus Netto-Endvermögen)",
        marker=dict(color="#2DD4BF", size=12, line=dict(color="#0F172A", width=1.5)),
        text=[f"Median: {_fmt_eur(m)}" for m in med],
        textposition="top center",
        textfont=dict(size=10.5, color="#F8FAFC"),
        hoverinfo="skip",
    ))

    layout = _base_plotly_layout(
        title_main=f"{methode_label}: Vergleich der Schwankungsbreite aller Strategien",
        title_sub=f"Kennzahl = Kumulierte Netto-Auszahlungen plus Netto-Endvermögen am Laufzeitende ({unit_lbl}) | Balken = 10. bis 90. Perzentil",
        x_title=f"Gesamtauszahlungen nach Steuern plus Endvermögen nach Steuern (Euro, {unit_lbl})",
        y_title="",
        height=520, bottom_margin=145, legend_y=-0.24,
    )
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 235
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_fan_chart_plotly(
    pfad_matrix: np.ndarray,
    x_grid: np.ndarray,
    split_x: float,
    umschichtung_jahre: int,
    hat_umschichtung: bool,
    strategie: str,
    methode_label: str,
    wert_typ: str,
    x_label: str,
    y_skala: str = "Kernbereich (Zoom bis 95. Perzentil)",
    max_spaghetti: int = 45,
) -> go.Figure:
    n_pfade = pfad_matrix.shape[0]
    p_min = np.min(pfad_matrix, axis=0)
    p10 = np.percentile(pfad_matrix, 10, axis=0)
    p50 = np.median(pfad_matrix, axis=0)
    p_mean = np.mean(pfad_matrix, axis=0)
    p90 = np.percentile(pfad_matrix, 90, axis=0)
    p95 = np.percentile(pfad_matrix, 95, axis=0)
    p_max = np.max(pfad_matrix, axis=0)

    c_main = COLORS.get(strategie, "#2DD4BF")
    fig = go.Figure()

    u_start = max(float(x_grid[0]), split_x - float(umschichtung_jahre)) if (hat_umschichtung and umschichtung_jahre > 0) else split_x
    fig.add_vrect(x0=float(x_grid[0]), x1=u_start, fillcolor="rgba(59, 130, 246, 0.08)", layer="below", line_width=0)
    if u_start < split_x:
        fig.add_vrect(x0=u_start, x1=split_x, fillcolor="rgba(167, 139, 250, 0.13)", layer="below", line_width=0)
        fig.add_vline(x=u_start, line_dash="dot", line_color="#A78BFA", line_width=1.2)
    fig.add_vrect(x0=split_x, x1=float(x_grid[-1]), fillcolor="rgba(245, 158, 11, 0.08)", layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    fig.add_annotation(x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="bottom",
                       font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#1D4ED8", borderpad=4)
    if u_start < split_x:
        mid_u = (u_start + split_x) / 2.0
        x_frac = (mid_u - float(x_grid[0])) / max(1.0, float(x_grid[-1] - x_grid[0]))
        if 0.18 < x_frac < 0.82:
            fig.add_annotation(x=x_frac, y=1.02, xref="paper", yref="paper", text="<b>Umschichtung</b>",
                               showarrow=False, xanchor="center", yanchor="bottom",
                               font=dict(size=10.5, color="#DDD6FE"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#7C3AED", borderpad=4)
    fig.add_annotation(x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="bottom",
                       font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#B45309", borderpad=4)

    step = max(1, n_pfade // max_spaghetti)
    spag_x, spag_y = [], []
    for row in pfad_matrix[::step]:
        spag_x.extend(x_grid.tolist() + [None])
        spag_y.extend(row.tolist() + [None])
    fig.add_trace(go.Scatter(
        x=spag_x, y=spag_y, mode="lines",
        name=f"Einzelne Simulationen (Auswahl aus {n_pfade})",
        line=dict(color="rgba(148, 163, 184, 0.22)", width=1.0), hoverinfo="skip",
    ))

    fig.add_trace(go.Scatter(x=x_grid, y=p90, mode="lines", name=f"90. Perzentil (Ende: {_fmt_eur(p90[-1])})",
                             line=dict(color="#38BDF8", dash="dash", width=1.7), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p10, mode="lines", name=f"10. Perzentil (Ende: {_fmt_eur(p10[-1])})",
                             line=dict(color="#FB923C", dash="dash", width=1.7), fill="tonexty",
                             fillcolor="rgba(45, 212, 191, 0.11)", hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_max, mode="lines", name=f"Maximum (Ende: {_fmt_eur(p_max[-1])})",
                             line=dict(color="#4ADE80", dash="dot", width=1.5), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_mean, mode="lines", name=f"Mittelwert (Ende: {_fmt_eur(p_mean[-1])})",
                             line=dict(color="#FBBF24", dash="dashdot", width=2.2), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p50, mode="lines", name=f"Median (Ende: {_fmt_eur(p50[-1])})",
                             line=dict(color=c_main, dash="solid", width=3.0), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_min, mode="lines", name=f"Minimum (Ende: {_fmt_eur(p_min[-1])})",
                             line=dict(color="#FB7185", dash="dot", width=1.6), hovertemplate="%{y:,.0f} Euro"))

    layout = _base_plotly_layout(
        title_main=f"{methode_label}: Simulierte Kapitalstock-Zeitreihen",
        title_sub=f"Strategie: {strategie} | Darstellung: {wert_typ} | {n_pfade} Simulationen",
        x_title=x_label, y_title=f"Netto-Kapitalstock ({wert_typ})",
        height=660, bottom_margin=200, legend_y=-0.22,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    if y_skala.startswith("Logarithmisch"):
        layout["yaxis"]["type"] = "log"
    elif y_skala.startswith("Kernbereich"):
        y_cap = max(float(p95.max()), float(p_mean.max())) * 1.15
        layout["yaxis"]["range"] = [0, max(100_000.0, y_cap)]
    else:
        layout["yaxis"]["rangemode"] = "tozero"

    fig.update_layout(**layout)
    return fig


def plot_pleite_kurve_plotly(pleite_df: pd.DataFrame, x_label: str, titel_haupt: str, titel_unter: str) -> go.Figure:
    fig = go.Figure()
    for s in STRATEGIEN_REIHENFOLGE:
        if s in pleite_df.columns:
            fig.add_trace(go.Scatter(
                x=pleite_df.index, y=pleite_df[s].values, mode="lines",
                name=f"{s} ({pleite_df[s].iloc[-1]:.1f} Prozent am Ende)".replace(".", ","),
                line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.4),
                hovertemplate="%{y:.1f} Prozent",
            ))

    layout = _base_plotly_layout(
        title_main=titel_haupt, title_sub=titel_unter,
        x_title=x_label, y_title="Pleitewahrscheinlichkeit (Prozent)",
        height=550, bottom_margin=175, legend_y=-0.26,
    )
    layout["yaxis"]["tickformat"] = ".0f"
    layout["yaxis"]["ticksuffix"] = " %"
    layout["yaxis"]["range"] = [0, max(15.0, float(pleite_df.to_numpy().max()) * 1.16)]
    fig.update_layout(**layout)
    return fig


def plot_einzelprodukt_verlauf_plotly(
    produkt_name: str, res_produkt: Dict, res_benchmark: Dict,
    jahre_x: np.ndarray, anspar_jahre: int, feste_rendite_pa: float, is_real: bool,
    start_alter: int = 26,
) -> go.Figure:
    key_b = "m_brutto_real" if is_real else "m_brutto_nom"
    key_n = "m_netto_real" if is_real else "m_netto_nom"
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    c_main = COLORS.get(produkt_name, "#2DD4BF")
    alter_x = float(start_alter) + jahre_x
    renten_alt_x = float(start_alter + anspar_jahre)

    fig = go.Figure()
    fig.add_vrect(x0=float(alter_x[0]), x1=renten_alt_x, fillcolor="rgba(59, 130, 246, 0.08)", layer="below", line_width=0)
    fig.add_vrect(x0=renten_alt_x, x1=float(alter_x[-1]), fillcolor="rgba(245, 158, 11, 0.08)", layer="below", line_width=0)
    fig.add_vline(x=renten_alt_x, line_dash="dash", line_color="#94A3B8", line_width=1.3)

    fig.add_annotation(x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="bottom",
                       font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#1D4ED8", borderpad=4)
    fig.add_annotation(x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="bottom",
                       font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#B45309", borderpad=4)

    fig.add_trace(go.Scatter(x=alter_x, y=res_produkt[key_b], mode="lines",
                             name=f"{produkt_name} – Brutto vor Auszahlungssteuer",
                             line=dict(color=c_main, dash="dash", width=1.9), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=alter_x, y=res_produkt[key_n], mode="lines",
                             name=f"{produkt_name} – Netto nach latenten Steuern",
                             line=dict(color=c_main, dash="solid", width=2.8), fill="tonexty",
                             fillcolor="rgba(45, 212, 191, 0.10)", hovertemplate="%{y:,.0f} Euro"))
    if produkt_name != "Freies ETF-Depot":
        fig.add_trace(go.Scatter(x=alter_x, y=res_benchmark[key_n], mode="lines",
                                 name="Vergleich: Freies ETF-Depot (Netto)",
                                 line=dict(color="#94A3B8", dash="dot", width=2.1), hovertemplate="%{y:,.0f} Euro"))

    layout = _base_plotly_layout(
        title_main=f"Kapitalstock-Verlauf: {produkt_name}",
        title_sub=f"Feste Rendite: {feste_rendite_pa * 100:.2f} Prozent vor Produktkosten | Alter {start_alter} → {int(renten_alt_x)} → {int(round(alter_x[-1]))} | Darstellung: {unit_lbl}".replace(".", ","),
        x_title="Lebensalter (Jahre)", y_title=f"Kapitalstock ({unit_lbl})",
        height=540, bottom_margin=155, legend_y=-0.25,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def plot_sparraten_renten_vergleich_plotly(
    calc_res: Dict[str, Any], methode_label: str, is_real: bool
) -> go.Figure:
    """
    Zweispaltige Vergleichsgrafik fuer Sparraten- und Rentenrechner (deterministisch & stochastisch):
    Links: Zu erwartende monatliche Netto-Rente bei aktueller Sparrate (mit Referenzlinie Wunschrente).
    Rechts: Benoetigte monatliche Start-Sparrate fuer Wunschrente (mit Referenzlinie Aktuelle Sparrate).
    """
    raw = calc_res["raw"]
    order = sorted(raw.keys(), key=lambda s: raw[s]["sichere_rente_real"], reverse=False)
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal"
    ist_det = bool(calc_res.get("ist_deterministisch", False))

    rente_vals = [
        raw[s]["sichere_rente_real"] if is_real else raw[s]["sichere_rente_nom_start"]
        for s in order
    ]
    spar_vals = [
        raw[s]["req_sparrate_real"] if is_real else raw[s]["req_sparrate_nom_start"]
        for s in order
    ]
    ref_rente = calc_res["wunsch_rente_real"] if is_real else calc_res["wunsch_rente_real"] * calc_res["infl_start"]
    ref_spar = calc_res["aktuelle_sparrate_real"]
    bar_colors = [COLORS[s] for s in order]

    if ist_det:
        rest_v = calc_res["ziel_restkapital_real"] if is_real else calc_res["ziel_restkapital_nom"]
        kriterium_sub = f"Feste Rendite {_fmt_pct(calc_res['feste_rendite_pa'], 2)} p.a. | Ziel-Restkapital: {_fmt_eur(rest_v)}"
        left_title = "Zu erwartende Monatsrente (deterministisch)"
        right_sub = (
            f"Für {_fmt_eur(ref_rente)}/Monat Wunschrente "
            f"({'real' if is_real else 'nominal Start'}, Ziel-Rest {_fmt_eur(rest_v)})"
        )
    else:
        kriterium_sub = f"Max. {calc_res['max_pleite_pct']:.0f} % Pleitewahrscheinlichkeit (P{int(round(calc_res['max_pleite_pct']))})"
        left_title = "Zu erwartende sichere Monatsrente"
        right_sub = (
            f"Für {_fmt_eur(ref_rente)}/Monat Wunschrente "
            f"({'real' if is_real else 'nominal Start'}, max. {calc_res['max_pleite_pct']:.0f} % Pleite)"
        )

    fig = make_subplots(
        rows=1, cols=2,
        shared_yaxes=True,
        horizontal_spacing=0.12,
        subplot_titles=(
            (
                f"<b>{left_title}</b><br>"
                f"<span style='font-size:11.5px;color:#94A3B8'>Bei {_fmt_eur(calc_res['aktuelle_sparrate_real'])}/Monat Start-Sparrate "
                f"({'real' if is_real else 'nominal zu Rentenbeginn'})</span>"
            ),
            (
                f"<b>Benötigte monatliche Start-Sparrate</b><br>"
                f"<span style='font-size:11.5px;color:#94A3B8'>{right_sub}</span>"
            ),
        ),
    )

    fig.add_trace(
        go.Bar(
            y=order,
            x=rente_vals,
            orientation="h",
            marker=dict(color=bar_colors, line=dict(color="#0F172A", width=1.0)),
            text=[f"{_fmt_eur(v)}/M." for v in rente_vals],
            textposition="outside",
            textfont=dict(size=11, color="#F8FAFC"),
            cliponaxis=False,
            showlegend=False,
            hovertemplate="<b>%{y}</b><br>Monatliche Netto-Rente: %{x:,.0f} Euro<extra></extra>",
        ),
        row=1, col=1,
    )
    fig.add_trace(
        go.Bar(
            y=order,
            x=spar_vals,
            orientation="h",
            marker=dict(color=bar_colors, line=dict(color="#0F172A", width=1.0)),
            text=[f"{_fmt_eur(v)}/M." for v in spar_vals],
            textposition="outside",
            textfont=dict(size=11, color="#F8FAFC"),
            cliponaxis=False,
            showlegend=False,
            hovertemplate="<b>%{y}</b><br>Benötigte Start-Sparrate (heute): %{x:,.0f} Euro<extra></extra>",
        ),
        row=1, col=2,
    )

    max_r = max(max(rente_vals), ref_rente) * 1.28
    max_s = max(max(spar_vals), ref_spar) * 1.28

    pos_r = "top left" if ref_rente > max_r * 0.65 else "top right"
    pos_s = "top left" if ref_spar > max_s * 0.65 else "top right"

    fig.add_vline(
        x=ref_rente, line_dash="dash", line_color="#38BDF8", line_width=1.6, row=1, col=1,
        annotation_text=f"Wunschrente: {_fmt_eur(ref_rente)}",
        annotation_position=pos_r,
        annotation_font=dict(size=10.5, color="#7DD3FC"),
    )
    fig.add_vline(
        x=ref_spar, line_dash="dash", line_color="#FBBF24", line_width=1.6, row=1, col=2,
        annotation_text=f"Aktuelle Sparrate: {_fmt_eur(ref_spar)}",
        annotation_position=pos_s,
        annotation_font=dict(size=10.5, color="#FDE68A"),
    )

    fig.update_layout(
        template="plotly_dark",
        separators=",.",
        paper_bgcolor="#111827",
        plot_bgcolor="#0F172A",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#E2E8F0"),
        title=dict(
            text=(
                f"<b>{methode_label}: Zu erwartende Monatsrente und benötigte Sparrate im Produktvergleich</b>"
                f"<br><span style='font-size:12px;font-weight:normal;color:#94A3B8'>"
                f"{calc_res['anspar_jahre']} Jahre Einzahlung + {calc_res['entnahme_jahre']} Jahre Entnahme | "
                f"{kriterium_sub} | Darstellung: {unit_lbl}</span>"
            ),
            x=0.0, xanchor="left", y=0.965, yanchor="top",
            font=dict(size=15, color="#F8FAFC"),
        ),
        height=490,
        margin=dict(l=235, r=45, t=108, b=72),
        hoverlabel=dict(bgcolor="#1E293B", bordercolor="#475569", font=dict(size=12, color="#F8FAFC")),
    )
    for ann in fig.layout.annotations:
        if "Zu erwartende" in ann.text or "Benötigte" in ann.text:
            ann.yshift = 12
            ann.font.size = 12.5
            ann.font.color = "#F8FAFC"

    fig.update_xaxes(
        title_text=f"Euro pro Monat ({'real' if is_real else 'nominal Start'})",
        tickformat=",.0f", range=[0, max(500.0, max_r)],
        showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1,
    )
    fig.update_xaxes(
        title_text="Start-Sparrate Euro pro Monat (heute)",
        tickformat=",.0f", range=[0, max(300.0, max_s)],
        showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2,
    )
    fig.update_yaxes(tickfont=dict(color="#E2E8F0"))
    return fig


def _fmt_sr_val(var_key: str, val: Optional[float], start_alter: int = 26, renten_alter: int = 67) -> str:
    if val is None:
        return "nicht erreichbar"
    if var_key in ("rente", "sparrate"):
        return f"{_fmt_eur(val)}/M."
    if var_key == "rest":
        return _fmt_eur(val)
    if var_key == "entnahme":
        if val >= 64.9:
            return "≥ 65 J. (dauerhaft)"
        return f"{_fmt_num(val, 1)} J. (bis Alter {int(renten_alter) + int(round(val))})"
    # anspar
    a_i = int(round(val))
    return f"{a_i} J. (ab Alter {int(start_alter) + a_i})"


def plot_schnellrechner_1ziel_plotly(
    res_1: Dict[str, Any], is_real: bool, ref_linie_val: Optional[float] = None, ref_linie_lbl: str = ""
) -> go.Figure:
    """Horizontales Balkendiagramm fuer die 1 aufgeloeste Zielgroesse ueber alle 5 Produkte."""
    zv = res_1["ziel_var"]
    meta = SCHNELLRECHNER_VARS[zv]
    erg = res_1["ergebnisse"]
    order_asc = list(reversed(res_1["sorted_strats"]))
    einh = meta["einheit_real"] if is_real else meta["einheit_nom"]

    vals = []
    txts = []
    cols = []
    for s in order_asc:
        d = erg[s]
        v = d["wert_real"] if is_real else d["wert_nom"]
        vals.append(float(v) if v is not None else 0.0)
        txts.append("  " + _fmt_sr_val(zv, v, res_1["start_alter"], d["renten_alter_eff"]))
        cols.append(COLORS[s])

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=order_asc,
        x=vals,
        orientation="h",
        marker=dict(color=cols, line=dict(color="#0F172A", width=1.1)),
        text=txts,
        textposition="outside",
        textfont=dict(size=11, color="#F8FAFC"),
        cliponaxis=False,
        customdata=[erg[s]["status"] for s in order_asc],
        hovertemplate=f"<b>%{{y}}</b><br>{meta['kurz']}: %{{x:,.1f}} {einh}<br>%{{customdata}}<extra></extra>"
        if zv in ("entnahme", "anspar")
        else f"<b>%{{y}}</b><br>{meta['kurz']}: %{{x:,.0f}} {einh}<br>%{{customdata}}<extra></extra>",
    ))

    max_v = max(vals + ([ref_linie_val] if ref_linie_val is not None else [0.0]))
    if max_v <= 0.0:
        max_v = 100.0
    x_max = max_v * 1.34

    if ref_linie_val is not None and ref_linie_val > 0.0:
        pos_r = "top left" if ref_linie_val > x_max * 0.62 else "top right"
        fig.add_vline(
            x=ref_linie_val, line_dash="dash", line_color="#38BDF8", line_width=1.6,
            annotation_text=ref_linie_lbl,
            annotation_position=pos_r,
            annotation_font=dict(size=10.5, color="#7DD3FC"),
        )

    layout = _base_plotly_layout(
        title_main=f"Schnellrechner: Aufgelöst nach {meta['kurz']} (alle 5 Produkte)",
        title_sub=(
            f"Bestes Produkt: {res_1['best_strategie']} | Feste Rendite {_fmt_pct(res_1['feste_rendite_pa'], 2)} p.a. | "
            f"Einheit: {einh}"
        ),
        x_title=f"{meta['kurz']} ({einh})",
        y_title="",
        height=405, bottom_margin=72, legend_y=-0.25,
    )
    layout["showlegend"] = False
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 248
    layout["margin"]["r"] = 55
    layout["xaxis"]["range"] = [0, x_max]
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " J." if zv in ("entnahme", "anspar") else " €"
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_schnellrechner_2ziele_plotly(
    res_2: Dict[str, Any],
    chosen_x: float,
    chosen_y: Optional[float],
    chosen_strat: str,
    is_real: bool,
) -> go.Figure:
    """Trade-off-Kurve fuer 2 Zielgroessen (X = Zielgroesse 1, Y = aufgeloeste Zielgroesse 2) fuer alle 5 Produkte."""
    z1 = res_2["ziel_1"]
    z2 = res_2["ziel_2"]
    m1 = SCHNELLRECHNER_VARS[z1]
    m2 = SCHNELLRECHNER_VARS[z2]
    x_vals = res_2["x_vals"]
    y_map = res_2["y_real_by_strat"] if is_real else res_2["y_nom_by_strat"]
    e1 = m1["einheit_real"]
    e2 = m2["einheit_real"] if is_real else m2["einheit_nom"]

    fig = go.Figure()
    for s in STRATEGIEN_REIHENFOLGE:
        ys = y_map[s]
        xs_c, ys_c = [], []
        for xv, yv in zip(x_vals, ys):
            if yv is not None:
                xs_c.append(xv)
                ys_c.append(yv)
        if not xs_c:
            continue
        fig.add_trace(go.Scatter(
            x=xs_c,
            y=ys_c,
            mode="lines+markers",
            name=s,
            line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.8 if s == chosen_strat else 2.1),
            marker=dict(symbol=PLOTLY_MARKERS.get(s, "circle"), size=7.0, color=COLORS[s]),
            hovertemplate=(
                f"<b>{s}</b><br>{m1['kurz']}: %{{x:,.0f}} {e1}<br>"
                f"{m2['kurz']}: %{{y:,.1f}} {e2}<extra></extra>"
                if z2 in ("entnahme", "anspar")
                else f"<b>{s}</b><br>{m1['kurz']}: %{{x:,.0f}} {e1}<br>{m2['kurz']}: %{{y:,.0f}} {e2}<extra></extra>"
            ),
        ))

    if chosen_y is not None:
        fig.add_trace(go.Scatter(
            x=[chosen_x],
            y=[chosen_y],
            mode="markers",
            name=f"Gewählter Zielpunkt ({chosen_strat})",
            marker=dict(symbol="star", size=16, color="#FACC15", line=dict(color="#0F172A", width=1.6)),
            hovertemplate=(
                f"<b>Gewählter Zielpunkt ({chosen_strat})</b><br>"
                f"{m1['kurz']}: %{{x:,.0f}} {e1}<br>"
                f"{m2['kurz']}: %{{y:,.0f}} {e2}<extra></extra>"
            ),
        ))

    x_title = f"{m1['kurz']} ({e1})"
    if z1 == "anspar":
        x_title = f"Anspardauer in Jahren (Startalter {res_2['start_alter']} → Rentenbeginn)"
    elif z1 == "entnahme":
        x_title = f"Auszahlungsdauer / Rentenbezugszeit (Jahre ab Alter {res_2['start_alter'] + res_2['anspar_j']})"

    layout = _base_plotly_layout(
        title_main=f"Trade-off-Kurve: {m1['kurz']} vs. {m2['kurz']} (alle 5 Produkte)",
        title_sub=(
            f"Jeder Punkt auf einer Kurve erfüllt exakt deine 3 festen Vorgaben | "
            f"Feste Rendite {_fmt_pct(res_2['feste_rendite_pa'], 2)} p.a. | Stern = gewählter Übernahme-Punkt"
        ),
        x_title=x_title,
        y_title=f"{m2['kurz']} ({e2})",
        height=510, bottom_margin=175, legend_y=-0.27,
    )
    layout["hovermode"] = "closest"
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " J." if z1 in ("entnahme", "anspar") else " €"
    layout["yaxis"]["ticksuffix"] = " J." if z2 in ("entnahme", "anspar") else " €"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def plot_rechner_kapitalstock_verlauf_plotly(
    calc_res: Dict[str, Any],
    szenario_key: str,
    kurven_modus_key: str,
    methode_label: str,
    is_real: bool,
    start_alter: int = 26,
    umschichtung_jahre: int = 0,
    hat_umschichtung: bool = False,
) -> go.Figure:
    """
    Zeigt den Verlauf des Netto-Kapitalstocks aller 5 Produkte im Sparraten- & Rentenrechner
    ueber Lebensalter inkl. Umschichtungs-Phase (Median und/oder dynamisches Pleitegrenzen-Perzentil P{max_pleite}).
    """
    anspar_j = int(calc_res["anspar_jahre"])
    x_grid = float(start_alter) + np.asarray(calc_res["jahre_grid"], dtype=float)
    split_x = float(start_alter + anspar_j)
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    raw = calc_res["raw"]
    pleite_p = int(round(calc_res["max_pleite_pct"]))
    p_tag = f"P{pleite_p}" + (" (Worst-Case)" if pleite_p == 0 else " (Pleitegrenze)")
    wunsch_disp = calc_res["wunsch_rente_real"] if is_real else calc_res["wunsch_rente_real"] * calc_res["infl_start"]

    if szenario_key == "req":
        verlaeufe = calc_res["verlaeufe_req_real"] if is_real else calc_res["verlaeufe_req_nom"]
        szen_title = f"Kapitalstock-Verlauf im Wunschrente-Szenario ({_fmt_eur(wunsch_disp)}/M. {'real' if is_real else 'nominal Start'})"
        szen_sub = (
            f"Jedes Produkt wird mit seiner jeweils benötigten Start-Sparrate bespart | "
            f"Stress-Linie = {pleite_p}. Perzentil ({p_tag}) | Darstellung: {unit_lbl}"
        )
    else:
        verlaeufe = calc_res["verlaeufe_sich_real"] if is_real else calc_res["verlaeufe_sich_nom"]
        szen_title = f"Kapitalstock-Verlauf bei aktueller Sparrate ({_fmt_eur(calc_res['aktuelle_sparrate_real'])}/Monat Start)"
        szen_sub = (
            f"Jedes Produkt zahlt seine jeweils sichere Monatsrente aus | "
            f"Stress-Linie = {pleite_p}. Perzentil ({p_tag}) | Darstellung: {unit_lbl}"
        )

    fig = go.Figure()
    u_start = max(float(x_grid[0]), split_x - float(umschichtung_jahre)) if (hat_umschichtung and umschichtung_jahre > 0) else split_x
    fig.add_vrect(x0=float(x_grid[0]), x1=u_start, fillcolor="rgba(59, 130, 246, 0.08)", layer="below", line_width=0)
    if u_start < split_x:
        fig.add_vrect(x0=u_start, x1=split_x, fillcolor="rgba(167, 139, 250, 0.14)", layer="below", line_width=0)
        fig.add_vline(x=u_start, line_dash="dot", line_color="#A78BFA", line_width=1.2)
    fig.add_vrect(x0=split_x, x1=float(x_grid[-1]), fillcolor="rgba(245, 158, 11, 0.08)", layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    fig.add_annotation(
        x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
        showarrow=False, xanchor="left", yanchor="bottom",
        font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#1D4ED8", borderpad=4,
    )
    if u_start < split_x:
        mid_u = (u_start + split_x) / 2.0
        x_frac = (mid_u - float(x_grid[0])) / max(1.0, float(x_grid[-1] - x_grid[0]))
        if 0.16 < x_frac < 0.84:
            fig.add_annotation(
                x=x_frac, y=1.02, xref="paper", yref="paper", text="<b>Umschichtung</b>",
                showarrow=False, xanchor="center", yanchor="bottom",
                font=dict(size=10.5, color="#DDD6FE"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#7C3AED", borderpad=4,
            )
    fig.add_annotation(
        x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
        showarrow=False, xanchor="right", yanchor="bottom",
        font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#B45309", borderpad=4,
    )

    zeige_p50 = kurven_modus_key in ("both", "p50")
    zeige_p_stress = kurven_modus_key in ("both", "p_pleite")

    for s in STRATEGIEN_REIHENFOLGE:
        if s not in verlaeufe:
            continue
        lbl_extra = (
            f"Sparrate {_fmt_eur(raw[s]['req_sparrate_real'])}/M."
            if szenario_key == "req"
            else f"Rente {_fmt_eur(raw[s]['sichere_rente_real'] if is_real else raw[s]['sichere_rente_nom_start'])}/M."
        )
        if zeige_p50:
            fig.add_trace(go.Scatter(
                x=x_grid,
                y=verlaeufe[s]["p50"],
                mode="lines",
                name=f"{s} – Median ({lbl_extra})",
                line=dict(color=COLORS[s], dash="solid" if zeige_p_stress else PLOTLY_DASH[s], width=2.8 if "Hybrid" in s else 2.2),
                hovertemplate="%{y:,.0f} Euro",
            ))
        if zeige_p_stress:
            y_stress = verlaeufe[s].get("p_pleite", verlaeufe[s].get("p10"))
            fig.add_trace(go.Scatter(
                x=x_grid,
                y=y_stress,
                mode="lines",
                name=f"{s} – {p_tag}" + ("" if zeige_p50 else f" ({lbl_extra})"),
                line=dict(color=COLORS[s], dash="dot" if zeige_p50 else PLOTLY_DASH[s], width=1.9 if zeige_p50 else 2.5),
                opacity=0.82 if zeige_p50 else 1.0,
                hovertemplate="%{y:,.0f} Euro",
            ))

    beide_kurven = zeige_p50 and zeige_p_stress
    layout = _base_plotly_layout(
        title_main=f"{methode_label}: {szen_title}",
        title_sub=szen_sub,
        x_title="Lebensalter (Jahre)",
        y_title=f"Netto-Kapitalstock ({unit_lbl})",
        height=660 if beide_kurven else 590,
        bottom_margin=235 if beide_kurven else 185,
        legend_y=-0.22 if beide_kurven else -0.24,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def plot_leibrente_breakeven_plotly(cmp_data: Dict[str, Any], is_real: bool) -> go.Figure:
    """
    Zweispaltiger Direktvergleich Entnahmeplan vs. Leibrente vs. Kombi nach Lebensalter:
    Links: Kumulierte Netto-Auszahlungen bis zum jeweiligen Lebensalter.
    Rechts: Gesamtnutzen nach Steuern bei Tod im jeweiligen Alter (Auszahlungen + Restkapital/Garantiezeit).
    """
    alter = cmp_data["alter_jahre"]
    surv_pct = cmp_data["surv_prob"] * 100.0
    erg = cmp_data["ergebnisse"]
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    be = cmp_data["breakeven_real"] if is_real else cmp_data["breakeven_nom"]

    style_map = {
        cmp_data["lbl_entn"]: ("#F59E0B", "solid"),
        cmp_data["lbl_lr"]: ("#2DD4BF", "solid"),
        cmp_data["lbl_kombi"]: ("#60A5FA", "dash"),
    }

    fig = make_subplots(
        rows=1, cols=2,
        horizontal_spacing=0.10,
        subplot_titles=(
            f"<b>Kumulierte Netto-Auszahlungen bis Alter X</b><br><span style='font-size:11.5px;color:#94A3B8'>Ohne Nachlass / Restkapital ({unit_lbl})</span>",
            f"<b>Gesamtnutzen bei Tod im Alter X</b><br><span style='font-size:11.5px;color:#94A3B8'>Auszahlungen plus Restkapital bzw. Rest-Garantiezeit ({unit_lbl})</span>",
        ),
    )

    k_ausz = "kum_ausz_real" if is_real else "kum_ausz_nom"
    k_ges = "ges_tod_real" if is_real else "ges_tod_nom"

    for lbl, (col, dsh) in style_map.items():
        d = erg[lbl]
        fig.add_trace(
            go.Scatter(
                x=alter,
                y=d[k_ausz],
                mode="lines",
                name=lbl,
                legendgroup=lbl,
                line=dict(color=col, dash=dsh, width=2.7),
                customdata=surv_pct,
                hovertemplate="<b>" + lbl + "</b><br>Alter %{x} (Überlebensw.: %{customdata:.1f} %)<br>Kum. Netto-Auszahlungen: %{y:,.0f} Euro<extra></extra>",
            ),
            row=1, col=1,
        )
        fig.add_trace(
            go.Scatter(
                x=alter,
                y=d[k_ges],
                mode="lines",
                name=lbl,
                legendgroup=lbl,
                showlegend=False,
                line=dict(color=col, dash=dsh, width=2.7),
                customdata=surv_pct,
                hovertemplate="<b>" + lbl + "</b><br>Alter %{x} (Überlebensw.: %{customdata:.1f} %)<br>Gesamtnutzen inkl. Nachlass: %{y:,.0f} Euro<extra></extra>",
            ),
            row=1, col=2,
        )

    if be["lr_ausz"] is not None:
        fig.add_vline(
            x=be["lr_ausz"], line_dash="dot", line_color="#2DD4BF", line_width=1.4, row=1, col=1,
            annotation_text=f"Break-even Leibrente: Alter {be['lr_ausz']}",
            annotation_position="top left",
            annotation_font=dict(size=10.5, color="#5EEAD4"),
        )
    if be["lr_ges"] is not None:
        fig.add_vline(
            x=be["lr_ges"], line_dash="dot", line_color="#2DD4BF", line_width=1.4, row=1, col=2,
            annotation_text=f"Break-even inkl. Nachlass: Alter {be['lr_ges']}",
            annotation_position="top left",
            annotation_font=dict(size=10.5, color="#5EEAD4"),
        )

    fig.update_layout(
        template="plotly_dark",
        separators=",.",
        paper_bgcolor="#111827",
        plot_bgcolor="#0F172A",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#E2E8F0"),
        title=dict(
            text=(
                f"<b>Ewige Rente vs. Entnahmeplan ({cmp_data['produkt']})</b>"
                f"<br><span style='font-size:12px;font-weight:normal;color:#94A3B8'>"
                f"Ab welchem Lebensalter überholt die lebenslange Leibrente den Kapitalverzehr? | Darstellung: {unit_lbl}</span>"
            ),
            x=0.0, xanchor="left", y=0.965, yanchor="top",
            font=dict(size=15, color="#F8FAFC"),
        ),
        height=560,
        margin=dict(l=88, r=30, t=108, b=155),
        hoverlabel=dict(bgcolor="#1E293B", bordercolor="#475569", font=dict(size=12, color="#F8FAFC")),
        legend=dict(
            orientation="h", yanchor="top", y=-0.26, xanchor="left", x=0.0,
            bgcolor="#162032", bordercolor="#334155", borderwidth=1,
            font=dict(size=11, color="#E2E8F0"),
        ),
    )
    for ann in fig.layout.annotations:
        if "Kumulierte" in ann.text or "Gesamtnutzen" in ann.text:
            ann.yshift = 12
            ann.font.size = 12.5
            ann.font.color = "#F8FAFC"

    fig.update_xaxes(title_text="Erreichtes Lebensalter (Jahre)", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1)
    fig.update_xaxes(title_text="Sterbealter (Jahre)", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2)
    fig.update_yaxes(title_text="Euro", tickformat=",.0f", rangemode="tozero", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1)
    fig.update_yaxes(title_text="Euro", tickformat=",.0f", rangemode="tozero", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2)
    return fig


def plot_leibrente_kaufkraft_plotly(cmp_data: Dict[str, Any], is_real: bool) -> go.Figure:
    """Zeigt die monatliche Netto-Rente (Kaufkraft oder nominal) nach Lebensalter fuer alle 3 Auszahlungsformen."""
    alter = cmp_data["alter_jahre"]
    surv_pct = cmp_data["surv_prob"] * 100.0
    erg = cmp_data["ergebnisse"]
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_mon = "mon_rente_real" if is_real else "mon_rente_nom"

    style_map = {
        cmp_data["lbl_entn"]: ("#F59E0B", "solid"),
        cmp_data["lbl_lr"]: ("#2DD4BF", "solid"),
        cmp_data["lbl_kombi"]: ("#60A5FA", "dash"),
    }

    fig = go.Figure()
    for lbl, (col, dsh) in style_map.items():
        d = erg[lbl]
        fig.add_trace(
            go.Scatter(
                x=alter,
                y=d[k_mon],
                mode="lines",
                name=lbl,
                line=dict(color=col, dash=dsh, width=2.8),
                customdata=surv_pct,
                hovertemplate="%{y:,.0f} Euro/Monat (Überlebensw.: %{customdata:.1f} %)",
            )
        )

    fig.add_vline(
        x=cmp_data["kombi_alter"], line_dash="dot", line_color="#60A5FA", line_width=1.3,
        annotation_text=f"Kombi-Verrentung: Alter {cmp_data['kombi_alter']}",
        annotation_position="top right",
        annotation_font=dict(size=10.5, color="#93C5FD"),
    )

    layout = _base_plotly_layout(
        title_main=f"Monatliche Netto-Rente im Lebensverlauf ({cmp_data['produkt']})",
        title_sub=f"Entwicklung der monatlichen Netto-Zahlung bis Alter {int(alter[-1])} | Darstellung: {unit_lbl}",
        x_title="Lebensalter (Jahre)",
        y_title=f"Monatliche Netto-Rente ({unit_lbl})",
        height=470, bottom_margin=145, legend_y=-0.26,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def _leibrente_prod_label(strat: str, modus: str, kombi_alter: int) -> str:
    if strat == "Freies ETF-Depot":
        return "Freies ETF-Depot (Entnahmeplan-Ref.)"
    if strat == "Hybrid (Altersvorsorgedepot und ETF)":
        return (
            "Hybrid (AV-Leibrente + ETF-Entnahme)"
            if modus == "leibrente"
            else f"Hybrid (AV ab {kombi_alter} + ETF)"
        )
    return f"{strat} (Leibrente)" if modus == "leibrente" else f"{strat} (Kombi ab {kombi_alter})"


def plot_leibrente_produktvergleich_plotly(
    prod_cmp: Dict[str, Any], is_real: bool, mit_etf_ref: bool = True
) -> go.Figure:
    """
    Zweispaltiger Produktvergleich der Leibrenten-Performance ueber das Lebensalter (bis 105):
    Links: Kumulierte Netto-Auszahlungen je Produkt.
    Rechts: Monatliche Netto-Rente je Produkt (Kaufkraft oder nominal).
    """
    alter = prod_cmp["alter_jahre"]
    surv_pct = prod_cmp["surv_prob"] * 100.0
    strats_d = prod_cmp["strategien"]
    modus = prod_cmp["modus"]
    kombi_alt = prod_cmp["kombi_alter"]
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_ausz = "kum_ausz_real" if is_real else "kum_ausz_nom"
    k_mon = "mon_rente_real" if is_real else "mon_rente_nom"

    modus_txt = (
        f"Lebenslange Leibrente ab Alter {prod_cmp['renten_alter']}"
        if modus == "leibrente"
        else f"Kombi-Strategie (Entnahmeplan bis Alter {kombi_alt}, dann Leibrente)"
    )

    fig = make_subplots(
        rows=1, cols=2,
        horizontal_spacing=0.10,
        subplot_titles=(
            f"<b>Kumulierte Netto-Auszahlungen bis Alter X</b><br><span style='font-size:11.5px;color:#94A3B8'>Summe aller erhaltenen Renten nach Steuern ({unit_lbl})</span>",
            f"<b>Monatliche Netto-Rente im Lebensverlauf</b><br><span style='font-size:11.5px;color:#94A3B8'>Start-Leibrente und Dynamik ({_fmt_pct(prod_cmp['leibrente_dynamik_pa'], 1)} p.a., {unit_lbl})</span>",
        ),
    )

    aktive = [
        s for s in STRATEGIEN_REIHENFOLGE
        if mit_etf_ref or s != "Freies ETF-Depot"
    ]
    # Sortiere Legende nach kumulierten Auszahlungen bis Alter 95 (absteigend)
    idx_sort = min(len(alter) - 1, max(0, 95 - prod_cmp["renten_alter"]))
    aktive = sorted(aktive, key=lambda s: strats_d[s][k_ausz][idx_sort], reverse=True)

    for s in aktive:
        d = strats_d[s]
        lbl = _leibrente_prod_label(s, modus, kombi_alt)
        dash_s = "dot" if s == "Freies ETF-Depot" else PLOTLY_DASH[s]
        width_s = 2.0 if s == "Freies ETF-Depot" else (2.9 if "Nettopolice" in s or "Hybrid" in s else 2.4)
        fig.add_trace(
            go.Scatter(
                x=alter,
                y=d[k_ausz],
                mode="lines",
                name=lbl,
                legendgroup=s,
                line=dict(color=COLORS[s], dash=dash_s, width=width_s),
                customdata=np.column_stack([surv_pct, d[k_mon]]),
                hovertemplate=(
                    "<b>" + lbl + "</b><br>"
                    "Alter %{x} (Überlebensw.: %{customdata[0]:.1f} %)<br>"
                    "Kum. Netto-Auszahlungen: %{y:,.0f} Euro<br>"
                    "Monatliche Netto-Rente: %{customdata[1]:,.0f} Euro/M.<extra></extra>"
                ),
            ),
            row=1, col=1,
        )
        fig.add_trace(
            go.Scatter(
                x=alter,
                y=d[k_mon],
                mode="lines",
                name=lbl,
                legendgroup=s,
                showlegend=False,
                line=dict(color=COLORS[s], dash=dash_s, width=width_s),
                customdata=np.column_stack([surv_pct, d[k_ausz]]),
                hovertemplate=(
                    "<b>" + lbl + "</b><br>"
                    "Alter %{x} (Überlebensw.: %{customdata[0]:.1f} %)<br>"
                    "Monatliche Netto-Rente: %{y:,.0f} Euro/M.<br>"
                    "Kum. Netto-Auszahlungen: %{customdata[1]:,.0f} Euro<extra></extra>"
                ),
            ),
            row=1, col=2,
        )

    if modus == "kombi":
        for col_i in (1, 2):
            fig.add_vline(
                x=kombi_alt, line_dash="dot", line_color="#94A3B8", line_width=1.3, row=1, col=col_i,
                annotation_text=f"Verrentung: Alter {kombi_alt}",
                annotation_position="top right",
                annotation_font=dict(size=10.5, color="#CBD5E1"),
            )

    fig.update_layout(
        template="plotly_dark",
        separators=",.",
        paper_bgcolor="#111827",
        plot_bgcolor="#0F172A",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#E2E8F0"),
        title=dict(
            text=(
                f"<b>Performance der Leibrente im Produktvergleich ({modus_txt})</b>"
                f"<br><span style='font-size:12px;font-weight:normal;color:#94A3B8'>"
                f"Feste Rendite {_fmt_pct(prod_cmp['feste_rendite_pa'], 2)} p.a. | {prod_cmp['anspar_jahre']} J. Ansparphase | "
                f"Rentendynamik {_fmt_pct(prod_cmp['leibrente_dynamik_pa'], 1)} p.a. | Darstellung: {unit_lbl}</span>"
            ),
            x=0.0, xanchor="left", y=0.965, yanchor="top",
            font=dict(size=15, color="#F8FAFC"),
        ),
        height=575,
        margin=dict(l=88, r=30, t=108, b=180),
        hoverlabel=dict(bgcolor="#1E293B", bordercolor="#475569", font=dict(size=12, color="#F8FAFC")),
        legend=dict(
            orientation="h", yanchor="top", y=-0.28, xanchor="left", x=0.0,
            bgcolor="#162032", bordercolor="#334155", borderwidth=1,
            font=dict(size=11, color="#E2E8F0"),
        ),
    )
    for ann in fig.layout.annotations:
        if "Kumulierte" in ann.text or "Monatliche" in ann.text:
            ann.yshift = 12
            ann.font.size = 12.5
            ann.font.color = "#F8FAFC"

    fig.update_xaxes(title_text="Erreichtes Lebensalter (Jahre)", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1)
    fig.update_xaxes(title_text="Lebensalter (Jahre)", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2)
    fig.update_yaxes(title_text="Euro", tickformat=",.0f", rangemode="tozero", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1)
    fig.update_yaxes(title_text="Euro / Monat", tickformat=",.0f", rangemode="tozero", showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2)
    return fig


def plot_leibrente_kum_auszahlungen_plotly(
    prod_cmp: Dict[str, Any], is_real: bool, mit_etf_ref: bool = True
) -> go.Figure:
    """
    Eigenstaendiges Vollbreiten-Diagramm fuer Reiter 2 (Abschnitt 2.2):
    Kumulierte Netto-Auszahlungen je Produkt ueber das Lebensalter bis 105 (ohne doppelte Monatsrente).
    """
    alter = prod_cmp["alter_jahre"]
    surv_pct = prod_cmp["surv_prob"] * 100.0
    strats_d = prod_cmp["strategien"]
    modus = prod_cmp["modus"]
    kombi_alt = prod_cmp["kombi_alter"]
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_ausz = "kum_ausz_real" if is_real else "kum_ausz_nom"
    k_mon = "mon_rente_real" if is_real else "mon_rente_nom"

    modus_txt = (
        f"Lebenslange Leibrente ab Alter {prod_cmp['renten_alter']}"
        if modus == "leibrente"
        else f"Kombi-Rente (Entnahmeplan bis Alter {kombi_alt}, dann Leibrente)"
    )

    aktive = [s for s in STRATEGIEN_REIHENFOLGE if mit_etf_ref or s != "Freies ETF-Depot"]
    idx_sort = min(len(alter) - 1, max(0, 95 - prod_cmp["renten_alter"]))
    aktive = sorted(aktive, key=lambda s: strats_d[s][k_ausz][idx_sort], reverse=True)

    fig = go.Figure()
    for s in aktive:
        d = strats_d[s]
        lbl = _leibrente_prod_label(s, modus, kombi_alt)
        dash_s = "dot" if s == "Freies ETF-Depot" else PLOTLY_DASH[s]
        width_s = 2.0 if s == "Freies ETF-Depot" else (2.9 if "Nettopolice" in s or "Hybrid" in s else 2.4)
        fig.add_trace(go.Scatter(
            x=alter,
            y=d[k_ausz],
            mode="lines",
            name=lbl,
            line=dict(color=COLORS[s], dash=dash_s, width=width_s),
            customdata=np.column_stack([surv_pct, d[k_mon]]),
            hovertemplate=(
                "<b>" + lbl + "</b><br>"
                "Alter %{x} (Überlebensw.: %{customdata[0]:.1f} %)<br>"
                "Kum. Netto-Auszahlungen: %{y:,.0f} Euro<br>"
                "Monatsrente in diesem Alter: %{customdata[1]:,.0f} Euro/M.<extra></extra>"
            ),
        ))

    if modus == "kombi":
        fig.add_vline(
            x=kombi_alt, line_dash="dot", line_color="#60A5FA", line_width=1.4,
            annotation_text=f"Kombi-Verrentung: Alter {kombi_alt}",
            annotation_position="top right",
            annotation_font=dict(size=10.5, color="#93C5FD"),
        )

    layout = _base_plotly_layout(
        title_main=f"Kumulierte Netto-Auszahlungen im Produktvergleich ({modus_txt})",
        title_sub=(
            f"Summe aller bis zum jeweiligen Lebensalter ausgezahlten Netto-Renten (ohne Nachlass) | "
            f"Rentendynamik {_fmt_pct(prod_cmp['leibrente_dynamik_pa'], 1)} p.a. | Darstellung: {unit_lbl}"
        ),
        x_title="Erreichtes Lebensalter (Jahre)",
        y_title=f"Kumulierte Netto-Auszahlungen ({unit_lbl})",
        height=520, bottom_margin=175, legend_y=-0.26,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def plot_leibrente_kapitalstock_vergleich_plotly(
    prod_cmp: Dict[str, Any], is_real: bool
) -> go.Figure:
    """
    Zeigt den Verlauf des liquiden Netto-Kapitalstocks aller 5 Produkte ueber die gesamte Lebenszeit
    (Einzahlphase + Auszahlphase bis Alter 105) im gewaehlten Verrentungsmodus (Leibrente oder Kombi).
    Macht sichtbar, wann verrentetes Kapital in die lebenslange Rente uebergeht vs. frei weiterwaechst.
    """
    x_alt = prod_cmp["alter_full_x"]
    r_alt = float(prod_cmp["renten_alter"])
    k_alt = float(prod_cmp["kombi_alter"])
    modus = prod_cmp["modus"]
    strats_d = prod_cmp["strategien"]
    key_m = "m_netto_real" if is_real else "m_netto_nom"
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"

    fig = go.Figure()
    fig.add_vrect(x0=float(x_alt[0]), x1=r_alt, fillcolor="rgba(59, 130, 246, 0.08)", layer="below", line_width=0)
    fig.add_vrect(x0=r_alt, x1=float(x_alt[-1]), fillcolor="rgba(245, 158, 11, 0.08)", layer="below", line_width=0)
    fig.add_vline(x=r_alt, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    if modus == "kombi" and k_alt > r_alt:
        fig.add_vline(
            x=k_alt, line_dash="dot", line_color="#60A5FA", line_width=1.5,
            annotation_text=f"Verrentung: Alter {int(k_alt)}",
            annotation_position="top right",
            annotation_font=dict(size=10.5, color="#93C5FD"),
        )

    fig.add_annotation(
        x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
        showarrow=False, xanchor="left", yanchor="bottom",
        font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#1D4ED8", borderpad=4,
    )
    fig.add_annotation(
        x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase (bis Alter 105)</b>",
        showarrow=False, xanchor="right", yanchor="bottom",
        font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.88)", bordercolor="#B45309", borderpad=4,
    )

    order = sorted(STRATEGIEN_REIHENFOLGE, key=lambda s: strats_d[s]["rb_netto_real"], reverse=True)
    for s in order:
        lbl = _leibrente_prod_label(s, modus, int(k_alt))
        fig.add_trace(go.Scatter(
            x=x_alt,
            y=strats_d[s][key_m],
            mode="lines",
            name=lbl,
            line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.8 if "Hybrid" in s else 2.2),
            hovertemplate="%{y:,.0f} Euro",
        ))

    vq_pct_c = int(round(prod_cmp.get("verrentungsquote", 1.0) * 100.0))
    modus_sub = (
        f"Verrentung ({vq_pct_c} %) ab Alter {int(r_alt)}: Der verrentete Teil wird gegen eine lebenslange Rente getauscht "
        f"(kein Kursverlust!){'; freier ETF-Anteil bzw. Restkapital wächst weiter' if vq_pct_c < 100 else '; beim Hybrid-Modell wächst der freie ETF-Anteil weiter'}"
        if modus == "leibrente"
        else (
            f"Kombi-Modus ({vq_pct_c} % Verrentung): Bis Alter {int(k_alt)} bleibt das gesamte Kapital investiert, "
            f"am Stichtag erfolgt der Tausch des verrenteten Anteils in eine lebenslange Rente"
        )
    )
    layout = _base_plotly_layout(
        title_main="Verlauf des liquiden Netto-Kapitalstocks im Produktvergleich (Leibrenten-Szenario)",
        title_sub=f"{modus_sub} | Darstellung: {unit_lbl}",
        x_title="Lebensalter (Jahre)",
        y_title=f"Liquider Netto-Kapitalstock ({unit_lbl})",
        height=550, bottom_margin=170, legend_y=-0.24,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    layout["xaxis"]["hoverformat"] = ".1f"
    fig.update_layout(**layout)
    return fig


def plot_stochastik_kapitalstock_vergleich_plotly(
    pfade_dict: Dict[str, np.ndarray],
    x_grid: np.ndarray,
    split_x: float,
    umschichtung_jahre: int,
    hat_umschichtung: bool,
    kurven_modus_key: str,
    methode_label: str,
    wert_typ: str,
    x_label: str,
    y_skala: str = "Linear",
) -> go.Figure:
    """
    Produktuebergreifender Verlauf des Netto-Kapitalstocks fuer alle 5 Strategien in Methode A und Methode B
    (wahlweise Median, 10. Perzentil, 90. Perzentil oder Median + 10. Perzentil).
    """
    fig = go.Figure()

    u_start = max(float(x_grid[0]), split_x - float(umschichtung_jahre)) if (hat_umschichtung and umschichtung_jahre > 0) else split_x
    fig.add_vrect(x0=float(x_grid[0]), x1=u_start, fillcolor="rgba(59, 130, 246, 0.08)", layer="below", line_width=0)
    if u_start < split_x:
        fig.add_vrect(x0=u_start, x1=split_x, fillcolor="rgba(167, 139, 250, 0.13)", layer="below", line_width=0)
        fig.add_vline(x=u_start, line_dash="dot", line_color="#A78BFA", line_width=1.2)
    fig.add_vrect(x0=split_x, x1=float(x_grid[-1]), fillcolor="rgba(245, 158, 11, 0.08)", layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    fig.add_annotation(
        x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
        showarrow=False, xanchor="left", yanchor="bottom",
        font=dict(size=11, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#1D4ED8", borderpad=4,
    )
    if u_start < split_x:
        mid_u = (u_start + split_x) / 2.0
        x_frac = (mid_u - float(x_grid[0])) / max(1.0, float(x_grid[-1] - x_grid[0]))
        if 0.18 < x_frac < 0.82:
            fig.add_annotation(
                x=x_frac, y=1.02, xref="paper", yref="paper", text="<b>Umschichtung</b>",
                showarrow=False, xanchor="center", yanchor="bottom",
                font=dict(size=10.5, color="#DDD6FE"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#7C3AED", borderpad=4,
            )
    fig.add_annotation(
        x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
        showarrow=False, xanchor="right", yanchor="bottom",
        font=dict(size=11, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.90)", bordercolor="#B45309", borderpad=4,
    )

    zeige_p50 = kurven_modus_key in ("p50", "both")
    zeige_p10 = kurven_modus_key in ("p10", "both")
    zeige_p90 = kurven_modus_key == "p90"

    # Sortiere Strategien nach Median-Kapital bei Rentenbeginn (absteigend)
    split_idx = int(np.argmin(np.abs(x_grid - split_x)))
    order = sorted(
        [s for s in STRATEGIEN_REIHENFOLGE if s in pfade_dict],
        key=lambda s: float(np.median(pfade_dict[s][:, split_idx])),
        reverse=True,
    )

    for s in order:
        mat = pfade_dict[s]
        if zeige_p50:
            p50 = np.median(mat, axis=0)
            fig.add_trace(go.Scatter(
                x=x_grid,
                y=p50,
                mode="lines",
                name=f"{s} – Median" if zeige_p10 else s,
                line=dict(color=COLORS[s], dash="solid" if zeige_p10 else PLOTLY_DASH[s], width=2.8 if "Hybrid" in s else 2.2),
                hovertemplate="%{y:,.0f} Euro",
            ))
        if zeige_p10:
            p10 = np.percentile(mat, 10, axis=0)
            fig.add_trace(go.Scatter(
                x=x_grid,
                y=p10,
                mode="lines",
                name=f"{s} – P10 (Stress)" if zeige_p50 else f"{s} (10. Perzentil)",
                line=dict(color=COLORS[s], dash="dot" if zeige_p50 else PLOTLY_DASH[s], width=1.9 if zeige_p50 else 2.4),
                opacity=0.80 if zeige_p50 else 1.0,
                hovertemplate="%{y:,.0f} Euro",
            ))
        if zeige_p90:
            p90 = np.percentile(mat, 90, axis=0)
            fig.add_trace(go.Scatter(
                x=x_grid,
                y=p90,
                mode="lines",
                name=f"{s} (90. Perzentil)",
                line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.6 if "Hybrid" in s else 2.2),
                hovertemplate="%{y:,.0f} Euro",
            ))

    beide = zeige_p50 and zeige_p10
    sub_lbl = {
        "p50": "Median-Verlauf (50. Perzentil) aller fünf Produkte im direkten Vergleich",
        "both": "Durchgezogen = Median (P50) | Gepunktet = 10. Perzentil (Stresspfad)",
        "p10": "10. Perzentil (Stresspfad) aller fünf Produkte im direkten Vergleich",
        "p90": "90. Perzentil (Glückspfad) aller fünf Produkte im direkten Vergleich",
    }[kurven_modus_key]

    layout = _base_plotly_layout(
        title_main=f"{methode_label}: Netto-Kapitalstock-Verlauf zwischen allen Produkten",
        title_sub=f"{sub_lbl} | Darstellung: {wert_typ}",
        x_title=x_label,
        y_title=f"Netto-Kapitalstock ({wert_typ})",
        height=640 if beide else 570,
        bottom_margin=225 if beide else 175,
        legend_y=-0.22 if beide else -0.24,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    if y_skala.startswith("Logarithmisch"):
        layout["yaxis"]["type"] = "log"
    else:
        layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


def plot_teilverrentung_sockel_plotly(
    df_tv: pd.DataFrame, produkt_name: str, modus: str, kombi_alter: int, renten_alter: int, is_real: bool
) -> go.Figure:
    """Eigenstaendiges Vollbreiten-Diagramm: Garantierter lebenslanger Netto-Rentensockel je Verrentungsquote."""
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_s = "Sockel_Real" if is_real else "Sockel_Nom"
    x_lbls = df_tv["Quote_Label"].tolist()
    modus_lbl = f"ab Alter {renten_alter}" if modus == "leibrente" else f"Kombi ab Alter {kombi_alter}"

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=x_lbls,
        y=df_tv[k_s],
        name="Garantierter lebenslanger Rentensockel (€/Monat)",
        marker_color="#2DD4BF",
        text=[f"{_fmt_eur(v)}/M." for v in df_tv[k_s]],
        textposition="outside",
        textfont=dict(size=11.5, color="#F8FAFC"),
        cliponaxis=False,
        hovertemplate="<b>%{x}</b><br>Garantierter Netto-Sockel: %{y:,.0f} Euro/Monat<extra></extra>",
    ))

    max_s = max(500.0, float(df_tv[k_s].max()) * 1.24)
    layout = _base_plotly_layout(
        title_main=f"Teil-Verrentung – Garantierter Rentensockel ({produkt_name})",
        title_sub=f"Lebenslang garantierte monatliche Netto-Leibrente ({modus_lbl}) | Darstellung: {unit_lbl}",
        x_title="Gewählte Verrentungsquote",
        y_title=f"Netto-Rentensockel ({unit_lbl}, €/M.)",
        height=430, bottom_margin=95, legend_y=-0.24,
    )
    layout["showlegend"] = False
    layout["hovermode"] = "closest"
    layout["xaxis"]["showgrid"] = False
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["range"] = [0, max_s]
    fig.update_layout(**layout)
    return fig


def plot_teilverrentung_kapital_ew_plotly(
    df_tv: pd.DataFrame, produkt_name: str, modus: str, kombi_alter: int, renten_alter: int, is_real: bool
) -> go.Figure:
    """Eigenstaendiges Vollbreiten-Diagramm: Vererbbares Kapital bei Alter 90 & Sterbetafel-Erwartungsnutzen."""
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_r90 = "Rest90_Real" if is_real else "Rest90_Nom"
    k_ew = "EW_Ges_Real" if is_real else "EW_Ges_Nom"
    x_lbls = df_tv["Quote_Label"].tolist()
    modus_lbl = f"ab Alter {renten_alter}" if modus == "leibrente" else f"Kombi ab Alter {kombi_alter}"

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=x_lbls,
        y=df_tv[k_r90],
        name="Vererbbares Kapital bei Alter 90 (Restkapital + Rest-Garantiezeit)",
        marker_color="#F59E0B",
        text=[_fmt_eur(v) for v in df_tv[k_r90]],
        textposition="outside",
        textfont=dict(size=10.5, color="#FDE68A"),
        cliponaxis=False,
        hovertemplate="<b>%{x}</b><br>Vererbbares Kapital (Alter 90): %{y:,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        x=x_lbls,
        y=df_tv[k_ew],
        name="Erwartungsnutzen nach Sterbetafel (gewichtet über alle Sterbealter)",
        marker_color="#60A5FA",
        text=[_fmt_eur(v) for v in df_tv[k_ew]],
        textposition="outside",
        textfont=dict(size=10.5, color="#BFDBFE"),
        cliponaxis=False,
        hovertemplate="<b>%{x}</b><br>Sterbetafel-Erwartungsnutzen: %{y:,.0f} Euro<extra></extra>",
    ))

    max_y = max(100_000.0, float(max(df_tv[k_r90].max(), df_tv[k_ew].max())) * 1.24)
    layout = _base_plotly_layout(
        title_main=f"Teil-Verrentung – Nachlass & Erwartungsnutzen ({produkt_name})",
        title_sub=f"Kapitalerhalt bei Alter 90 vs. sterbetafelgewichteter Gesamtnutzen ({modus_lbl}) | Darstellung: {unit_lbl}",
        x_title="Gewählte Verrentungsquote",
        y_title=f"Euro ({unit_lbl})",
        height=470, bottom_margin=145, legend_y=-0.26,
    )
    layout["barmode"] = "group"
    layout["hovermode"] = "closest"
    layout["xaxis"]["showgrid"] = False
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["range"] = [0, max_y]
    fig.update_layout(**layout)
    return fig


def plot_risiko_nutzen_vergleich_plotly(rn_data: Dict[str, Any], is_real: bool) -> go.Figure:
    """
    Zweispaltige Grafik fuer den Risiko-Nutzen-Rechner (Tab 4):
    Links: Benoetigte monatliche Start-Sparrate fuer identische Wunschrente.
    Rechts: Medianes vererbbares Netto-Restvermoegen am Laufzeitende.
    """
    df = rn_data["df"]
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    k_rest = "Med_Rest_Real" if is_real else "Med_Rest_Nom"
    y_lbls = df["Form"].tolist()[::-1]
    spar_vals = df["Req_Sparrate_Real"].tolist()[::-1]
    rest_vals = df[k_rest].tolist()[::-1]
    bar_cols = ["#94A3B8", "#2DD4BF", "#60A5FA", "#F59E0B"]

    fig = make_subplots(
        rows=1, cols=2,
        shared_yaxes=True,
        horizontal_spacing=0.12,
        subplot_titles=(
            f"<b>Benötigte Start-Sparrate für {_fmt_eur(rn_data['wunsch_rente_real'])}/M.</b><br><span style='font-size:11.5px;color:#94A3B8'>Was kostet dich Sicherheit pro Monat? (heutige Kaufkraft)</span>",
            f"<b>Median-Restvermögen am Ende ({unit_lbl})</b><br><span style='font-size:11.5px;color:#94A3B8'>Vererbbares Kapital bei typischem Börsenverlauf</span>",
        ),
    )

    fig.add_trace(
        go.Bar(
            y=y_lbls,
            x=spar_vals,
            orientation="h",
            marker=dict(color=bar_cols, line=dict(color="#0F172A", width=1.0)),
            text=[f"{_fmt_eur(v)}/M." for v in spar_vals],
            textposition="outside",
            textfont=dict(size=11, color="#F8FAFC"),
            cliponaxis=False,
            showlegend=False,
            hovertemplate="<b>%{y}</b><br>Benötigte Start-Sparrate: %{x:,.0f} Euro/Monat<extra></extra>",
        ),
        row=1, col=1,
    )
    fig.add_trace(
        go.Bar(
            y=y_lbls,
            x=rest_vals,
            orientation="h",
            marker=dict(color=bar_cols, line=dict(color="#0F172A", width=1.0)),
            text=[_fmt_eur(v) for v in rest_vals],
            textposition="outside",
            textfont=dict(size=11, color="#F8FAFC"),
            cliponaxis=False,
            showlegend=False,
            hovertemplate="<b>%{y}</b><br>Median-Restvermögen am Ende: %{x:,.0f} Euro<extra></extra>",
        ),
        row=1, col=2,
    )

    max_s = max(300.0, max(spar_vals) * 1.32)
    max_r = max(50_000.0, max(rest_vals) * 1.34)

    fig.update_layout(
        template="plotly_dark",
        separators=",.",
        paper_bgcolor="#111827",
        plot_bgcolor="#0F172A",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#E2E8F0"),
        title=dict(
            text=(
                f"<b>Risiko-Nutzen-Vergleich ({rn_data['produkt']}): Entnahmeplan vs. Kombi vs. Leibrente</b>"
                f"<br><span style='font-size:12px;font-weight:normal;color:#94A3B8'>"
                f"Block-Bootstrap ({rn_data['anspar_jahre']} J. Einzahlung + {rn_data['entnahme_jahre']} J. Entnahme) | "
                f"Max. {rn_data['max_pleite_pct']:.0f} % Pleitegrenze | Darstellung: {unit_lbl}</span>"
            ),
            x=0.0, xanchor="left", y=0.965, yanchor="top",
            font=dict(size=15, color="#F8FAFC"),
        ),
        height=450,
        margin=dict(l=275, r=55, t=108, b=72),
        hoverlabel=dict(bgcolor="#1E293B", bordercolor="#475569", font=dict(size=12, color="#F8FAFC")),
    )
    for ann in fig.layout.annotations:
        ann.yshift = 12
        ann.font.size = 12.5
        ann.font.color = "#F8FAFC"

    fig.update_xaxes(title_text="Start-Sparrate Euro / Monat", tickformat=",.0f", range=[0, max_s], showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=1)
    fig.update_xaxes(title_text=f"Euro ({unit_lbl})", tickformat=",.0f", range=[0, max_r], showgrid=True, gridcolor="#1F2937", linecolor="#334155", row=1, col=2)
    fig.update_yaxes(tickfont=dict(color="#E2E8F0"))
    return fig


def _baue_cf_map_aus_det(det_like: Dict[str, Dict[str, Any]], is_real: bool) -> Dict[str, Dict[str, Any]]:
    """Normalisiert deterministische oder Leibrenten-Produktdaten in das einheitliche Rein/Raus-Format."""
    suf = "real" if is_real else "nom"
    out_m: Dict[str, Dict[str, Any]] = {}
    for s in STRATEGIEN_REIHENFOLGE:
        if s not in det_like:
            continue
        d = det_like[s]
        out_m[s] = {
            "eigen": float(d[f"eigen_{suf}"]),
            "zulagen": float(d[f"zulagen_{suf}"]),
            "grundzulagen": float(d.get(f"grundzulagen_{suf}", d[f"zulagen_{suf}"])),
            "kinderzulagen": float(d.get(f"kinderzulagen_{suf}", 0.0)),
            "erstattung": float(d[f"erstattung_{suf}"]),
            "kum_entn": float(d[f"kum_entn_{suf}"]),
            "rest_netto": float(d[f"rest_netto_{suf}"]),
            "gesamt_netto": float(d[f"gesamt_netto_{suf}"]),
            "yr_eigen": np.asarray(d[f"yr_eigen_{suf}"], dtype=float),
            "yr_zulage": np.asarray(d[f"yr_zulage_{suf}"], dtype=float),
            "yr_grundzulage": np.asarray(d.get(f"yr_grundzulage_{suf}", d[f"yr_zulage_{suf}"]), dtype=float),
            "yr_kinderzulage": np.asarray(d.get(f"yr_kinderzulage_{suf}", np.zeros_like(d[f"yr_zulage_{suf}"])), dtype=float),
            "yr_erstattung": np.asarray(d[f"yr_erstattung_{suf}"], dtype=float),
            "yr_ausz": np.asarray(d[f"yr_ausz_{suf}"], dtype=float),
            "yr_ausz_p10": None,
        }
    return out_m


def plot_monatliche_sparrate_und_rente_scatter_plotly(
    cf_map: Dict[str, Dict[str, Any]],
    x_ages: np.ndarray,
    start_alter: int,
    renten_alter: int,
    anspar_j: int,
    wunsch_rente_real: float,
    makro: MakroParameter,
    is_real: bool,
    kontext_titel: str,
    kontext_sub: str,
    kombi_alter: Optional[int] = None,
    umschichtung_jahre: int = 0,
    hat_umschichtung: bool = False,
    nutze_p10: bool = False,
    mit_etf_ref: bool = True,
    produkt_labels: Optional[Dict[str, str]] = None,
) -> go.Figure:
    """
    Einheitlicher Top-Scatterplot fuer alle Hauptreiter (direkt auf den ersten Blick):
    - X-Achse: Lebensalter (Jahre) ueber Anspar- und Auszahlphase.
    - Einzahlphase: Monatliche eigene Sparrate (identisch fuer alle 5 Produkte) sowie optional der
      monatliche Gesamtzufluss im AV-/Hybrid-Modell inkl. Zulagen & Steuererstattungen.
    - Auszahlphase: Fuer jedes Produkt die tatsaechlich ausgezahlte monatliche Netto-Rente als
      klar unterscheidbare Scatter-Linie (lines+markers) plus Referenzlinie fuer die Wunschrente.
      Macht sofort sichtbar, ob und wie lange jedes Produkt die Rente durchhaelt!
    """
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    split_x = float(renten_alter) + 0.5
    u_start = max(float(x_ages[0]) - 0.5, split_x - float(umschichtung_jahre)) if (hat_umschichtung and umschichtung_jahre > 0) else split_x

    fig = go.Figure()
    fig.add_vrect(x0=float(x_ages[0]) - 0.5, x1=u_start, fillcolor="rgba(59, 130, 246, 0.07)", layer="below", line_width=0)
    if u_start < split_x:
        fig.add_vrect(x0=u_start, x1=split_x, fillcolor="rgba(167, 139, 250, 0.13)", layer="below", line_width=0)
        fig.add_vline(x=u_start, line_dash="dot", line_color="#A78BFA", line_width=1.2)
    fig.add_vrect(x0=split_x, x1=float(x_ages[-1]) + 0.5, fillcolor="rgba(245, 158, 11, 0.07)", layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    if kombi_alter is not None and kombi_alter > renten_alter and kombi_alter < int(x_ages[-1]):
        fig.add_vline(
            x=float(kombi_alter) + 0.5, line_dash="dot", line_color="#60A5FA", line_width=1.4,
            annotation_text=f"Kombi-Verrentung: Alter {kombi_alter}",
            annotation_position="top right",
            annotation_font=dict(size=10.5, color="#93C5FD"),
        )

    # Phasen-Badges oberhalb der Plotflaeche (y=1.02) -> verdecken niemals Datenpunkte oder Rentenlinien
    fig.add_annotation(
        x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase (monatliche Sparrate)</b>",
        showarrow=False, xanchor="left", yanchor="bottom",
        font=dict(size=10.5, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.92)", bordercolor="#1D4ED8", borderpad=3,
    )
    if u_start < split_x:
        mid_u = (u_start + split_x) / 2.0
        x_frac = (mid_u - float(x_ages[0])) / max(1.0, float(x_ages[-1] - x_ages[0]))
        if 0.24 < x_frac < 0.72:
            fig.add_annotation(
                x=x_frac, y=1.02, xref="paper", yref="paper", text="<b>Umschichtung</b>",
                showarrow=False, xanchor="center", yanchor="bottom",
                font=dict(size=10.0, color="#DDD6FE"), bgcolor="rgba(15, 23, 42, 0.92)", bordercolor="#7C3AED", borderpad=3,
            )
    fig.add_annotation(
        x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase (monatliche Netto-Rente je Produkt)</b>",
        showarrow=False, xanchor="right", yanchor="bottom",
        font=dict(size=10.5, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.92)", bordercolor="#B45309", borderpad=3,
    )

    # --- EINZAHLPHASE: Eigene Sparrate (identisch fuer alle 5 Produkte) + optional AV/Hybrid-Zufluss ---
    x_ein = x_ages[:anspar_j]
    ref_s = next(iter(cf_map.keys()))
    m_eig_ein = (cf_map[ref_s]["yr_eigen"][:anspar_j]) / 12.0
    if len(x_ein) > 0:
        fig.add_trace(go.Scatter(
            x=x_ein,
            y=m_eig_ein,
            mode="lines+markers",
            name="Eigene Sparrate pro Monat (identisch für alle 5 Produkte)",
            line=dict(color="#3B82F6", width=2.8),
            marker=dict(symbol="circle", size=5.5, color="#3B82F6"),
            hovertemplate="Eigene Sparrate: %{y:,.0f} Euro/Monat",
        ))
        if "Hybrid (Altersvorsorgedepot und ETF)" in cf_map:
            fd_h = cf_map["Hybrid (Altersvorsorgedepot und ETF)"]
            m_foerd_h = (fd_h["yr_zulage"][:anspar_j] + fd_h["yr_erstattung"][:anspar_j]) / 12.0
            if float(np.max(m_foerd_h)) > 1.0:
                fig.add_trace(go.Scatter(
                    x=x_ein,
                    y=m_eig_ein + m_foerd_h,
                    mode="lines+markers",
                    name="AV / Hybrid Zufluss inkl. Zulagen & Steuererstattung",
                    line=dict(color="#F97316", dash="dot", width=2.0),
                    marker=dict(symbol="diamond-open", size=5.5, color="#F97316"),
                    hovertemplate="AV / Hybrid inkl. Förderung: %{y:,.0f} Euro/Monat",
                ))

    # --- AUSZAHLPHASE: Wunschrente-Ziel + ausgezahlte Monatsrente je Produkt als Scatterplot ---
    x_aus = x_ages[anspar_j:]
    if len(x_aus) > 0:
        # Ziel-Wunschrente (Referenzlinie)
        if is_real:
            y_ziel = np.full(len(x_aus), float(wunsch_rente_real), dtype=float)
        else:
            yrs_from_start = (x_aus - float(start_alter)) - 0.5
            y_ziel = float(wunsch_rente_real) * ((1.0 + makro.dynamik_entnahme_pa) ** yrs_from_start)
        fig.add_trace(go.Scatter(
            x=x_aus,
            y=y_ziel,
            mode="lines",
            name=f"Wunschrente (Ziel: {_fmt_eur(wunsch_rente_real)}/M. real)",
            line=dict(color="#94A3B8", dash="dash", width=1.6),
            hovertemplate="Wunschrente (Ziel): %{y:,.0f} Euro/Monat",
        ))

        aktive = [s for s in STRATEGIEN_REIHENFOLGE if s in cf_map and (mit_etf_ref or s != "Freies ETF-Depot")]
        for s in aktive:
            ds = cf_map[s]
            arr_src = ds["yr_ausz_p10"] if (nutze_p10 and ds.get("yr_ausz_p10") is not None) else ds["yr_ausz"]
            y_aus = arr_src[anspar_j:] / 12.0
            lbl_s = produkt_labels[s] if (produkt_labels and s in produkt_labels) else s
            fig.add_trace(go.Scatter(
                x=x_aus,
                y=y_aus,
                mode="lines+markers",
                name=f"Rente: {lbl_s}",
                line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.4 if "Hybrid" in s else 2.0),
                marker=dict(symbol=PLOTLY_MARKERS.get(s, "circle"), size=6.2, color=COLORS[s], line=dict(color="#0F172A", width=0.6)),
                hovertemplate=f"{lbl_s}: " + "%{y:,.0f} Euro/Monat",
            ))

    y_max_all = 0.0
    for tr in fig.data:
        if tr.y is not None and len(tr.y) > 0:
            try:
                y_max_all = max(y_max_all, float(np.nanmax(np.asarray(tr.y, dtype=float))))
            except Exception:
                pass

    layout = _base_plotly_layout(
        title_main=kontext_titel,
        title_sub=f"{kontext_sub} | Darstellung: {unit_lbl}",
        x_title="Lebensalter (Jahre)",
        y_title=f"Euro pro Monat ({unit_lbl})",
        height=595, bottom_margin=210, legend_y=-0.24,
    )
    layout["margin"]["t"] = 116
    layout["title"]["y"] = 0.975
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["range"] = [0.0, max(500.0, y_max_all * 1.15)]
    layout["xaxis"]["dtick"] = 5
    fig.update_layout(**layout)
    return fig


def plot_rein_raus_gesamtbilanz_plotly(
    cf_map: Dict[str, Dict[str, Any]],
    kontext_titel: str,
    kontext_sub: str,
    is_real: bool,
) -> go.Figure:
    """
    Eigenstaendiges Vollbreiten-Diagramm: Gesamtbilanz 'Was ging rein -> Was geht raus' fuer alle 5 Produkte.
    Kontraststarke, klar unterscheidbare Farben fuer alle Komponenten.
    """
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    order = sorted(cf_map.keys(), key=lambda s: cf_map[s]["gesamt_netto"], reverse=False)

    eig_v = [cf_map[s]["eigen"] for s in order]
    gzul_v = [cf_map[s].get("grundzulagen", cf_map[s]["zulagen"]) for s in order]
    kzul_v = [cf_map[s].get("kinderzulagen", 0.0) for s in order]
    ers_v = [cf_map[s]["erstattung"] for s in order]
    rein_v = [e + gz + kz + r for e, gz, kz, r in zip(eig_v, gzul_v, kzul_v, ers_v)]
    ges_v = [cf_map[s]["gesamt_netto"] for s in order]
    ent_v = [cf_map[s]["kum_entn"] for s in order]
    rst_v = [cf_map[s]["rest_netto"] for s in order]
    ert_v = [max(0.0, g - rn) for g, rn in zip(ges_v, rein_v)]
    bar_tot = [rn + er for rn, er in zip(rein_v, ert_v)]
    faktoren = [(g / e) if e > 1e-6 else 0.0 for g, e in zip(ges_v, eig_v)]
    hat_kinder = any(k > 1.0 for k in kzul_v)

    cdata = np.column_stack([eig_v, gzul_v, kzul_v, ers_v, rein_v, ent_v, rst_v, ges_v, faktoren])
    hover_tpl = (
        "<b>%{y}</b><br>"
        "Eigene Einzahlungen: %{customdata[0]:,.0f} Euro<br>"
        "Grundzulage: %{customdata[1]:,.0f} Euro<br>"
        + ("Kinderzulage: %{customdata[2]:,.0f} Euro<br>" if hat_kinder else "")
        + "Steuererstattungen: %{customdata[3]:,.0f} Euro<br>"
        "<i>Gesamt eingezahlt (Rein): %{customdata[4]:,.0f} Euro</i><br>"
        "Kum. Netto-Rente: %{customdata[5]:,.0f} Euro<br>"
        "Netto-Restkapital: %{customdata[6]:,.0f} Euro<br>"
        "<b>Gesamtnutzen (Raus): %{customdata[7]:,.0f} Euro (%{customdata[8]:.1f}× Eigenanteil)</b><extra></extra>"
    )

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=order, x=eig_v, orientation="h",
        name="Eigene Einzahlungen (Rein)",
        marker_color="#3B82F6", customdata=cdata, hovertemplate=hover_tpl,
    ))
    fig.add_trace(go.Bar(
        y=order, x=gzul_v, orientation="h",
        name="Grundzulage (Rein)",
        marker_color="#F97316", customdata=cdata, hovertemplate=hover_tpl,
    ))
    if hat_kinder:
        fig.add_trace(go.Bar(
            y=order, x=kzul_v, orientation="h",
            name="Kinderzulage (Rein)",
            marker_color="#EC4899", customdata=cdata, hovertemplate=hover_tpl,
        ))
    fig.add_trace(go.Bar(
        y=order, x=ers_v, orientation="h",
        name="Steuererstattungen (Rein)",
        marker_color="#A855F7", customdata=cdata, hovertemplate=hover_tpl,
    ))
    fig.add_trace(go.Bar(
        y=order, x=ert_v, orientation="h",
        name="Netto-Kapitalertrag (Börse nach Steuern & Kosten)",
        marker_color="#22C55E",
        text=[f"  {_fmt_eur(g)} ({f:.1f}×)" for g, f in zip(ges_v, faktoren)],
        textposition="outside",
        textfont=dict(size=10.5, color="#F8FAFC"),
        cliponaxis=False,
        customdata=cdata, hovertemplate=hover_tpl,
    ))
    fig.add_trace(go.Scatter(
        y=order, x=ent_v, mode="markers",
        name="Davon kumulierte Netto-Rente (Raus)",
        marker=dict(symbol="diamond", size=11, color="#FACC15", line=dict(color="#0F172A", width=1.6)),
        hovertemplate="<b>%{y}</b><br>Kumulierte Netto-Rente (Raus): %{x:,.0f} Euro<extra></extra>",
    ))

    max_x = max(100_000.0, max(bar_tot + ges_v) * 1.28)
    layout = _base_plotly_layout(
        title_main=kontext_titel,
        title_sub=f"{kontext_sub} | Faktor rechts = Gesamtnutzen / eigene Einzahlungen ({unit_lbl})",
        x_title=f"Gesamtbetrag in Euro ({unit_lbl})",
        y_title="",
        height=490, bottom_margin=165, legend_y=-0.27,
    )
    layout["barmode"] = "stack"
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 248
    layout["margin"]["r"] = 55
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["xaxis"]["range"] = [0, max_x]
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_einzelprodukt_cashflow_verlauf_plotly(
    fd: Dict[str, Any],
    fokus_produkt: str,
    x_years: np.ndarray,
    split_x: float,
    x_title: str,
    kontext_titel: str,
    kontext_sub: str,
    is_real: bool,
) -> go.Figure:
    """
    Eigenstaendiges Vollbreiten-Diagramm fuer EIN gewaehltes Produkt (Abschnitt 3.1):
    Zeigt pro Lebensalter, was reinging (Eigene Sparrate, Grundzulage, ggf. Kinderzulage,
    Steuererstattungen – mit identischem Farbschema wie in der Gesamtbilanz) und die Netto-Monatsrente.
    """
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    m_eig = fd["yr_eigen"] / 12.0
    m_gzul = fd.get("yr_grundzulage", fd["yr_zulage"]) / 12.0
    m_kzul = fd.get("yr_kinderzulage", np.zeros_like(m_eig)) / 12.0
    m_ers = fd["yr_erstattung"] / 12.0
    m_aus = fd["yr_ausz"] / 12.0
    m_aus_p10 = (fd["yr_ausz_p10"] / 12.0) if fd.get("yr_ausz_p10") is not None else None
    hat_kinder = bool(np.any(m_kzul > 0.1))
    hat_foerd = bool(np.any(m_gzul > 0.1) or np.any(m_ers > 0.1) or hat_kinder)

    fig = go.Figure()
    fig.add_vrect(x0=float(x_years[0]) - 0.5, x1=split_x, fillcolor="rgba(59, 130, 246, 0.07)", layer="below", line_width=0)
    fig.add_vrect(x0=split_x, x1=float(x_years[-1]) + 0.5, fillcolor="rgba(245, 158, 11, 0.07)", layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#94A3B8", line_width=1.4)

    fig.add_annotation(
        x=0.0, y=1.02, xref="paper", yref="paper", text="<b>Einzahlphase (Rein)</b>",
        showarrow=False, xanchor="left", yanchor="bottom",
        font=dict(size=10.5, color="#93C5FD"), bgcolor="rgba(15, 23, 42, 0.92)", bordercolor="#1D4ED8", borderpad=3,
    )
    fig.add_annotation(
        x=1.0, y=1.02, xref="paper", yref="paper", text="<b>Auszahlphase (Raus)</b>",
        showarrow=False, xanchor="right", yanchor="bottom",
        font=dict(size=10.5, color="#FCD34D"), bgcolor="rgba(15, 23, 42, 0.92)", bordercolor="#B45309", borderpad=3,
    )

    fig.add_trace(go.Bar(
        x=x_years, y=m_eig, name="Eigene Sparrate (Rein)",
        marker_color="#3B82F6",
        customdata=m_eig * 12.0,
        hovertemplate="Eigene Sparrate: %{y:,.0f} Euro/M. (%{customdata:,.0f} Euro/J.)",
    ))
    if hat_foerd:
        fig.add_trace(go.Bar(
            x=x_years, y=m_gzul, name="Grundzulage (Rein)",
            marker_color="#F97316",
            customdata=m_gzul * 12.0,
            hovertemplate="Grundzulage: %{y:,.0f} Euro/M. (%{customdata:,.0f} Euro/J.)",
        ))
        if hat_kinder:
            fig.add_trace(go.Bar(
                x=x_years, y=m_kzul, name="Kinderzulage (Rein)",
                marker_color="#EC4899",
                customdata=m_kzul * 12.0,
                hovertemplate="Kinderzulage: %{y:,.0f} Euro/M. (%{customdata:,.0f} Euro/J.)",
            ))
        fig.add_trace(go.Bar(
            x=x_years, y=m_ers, name="Steuererstattungen (Rein)",
            marker_color="#A855F7",
            customdata=m_ers * 12.0,
            hovertemplate="Steuererstattungen: %{y:,.0f} Euro/M. (%{customdata:,.0f} Euro/J.)",
        ))

    fig.add_trace(go.Bar(
        x=x_years, y=m_aus, name=f"Netto-Monatsrente ({fokus_produkt}, Raus)",
        marker_color="rgba(250, 204, 21, 0.82)",
        customdata=m_aus * 12.0,
        hovertemplate="Netto-Rente: %{y:,.0f} Euro/M. (%{customdata:,.0f} Euro/J.)",
    ))

    if m_aus_p10 is not None:
        mask_aus = x_years >= split_x
        if np.any(mask_aus):
            fig.add_trace(go.Scatter(
                x=x_years[mask_aus], y=m_aus_p10[mask_aus],
                mode="lines",
                name="Netto-Rente P10 (10. Perzentil – Stresspfad)",
                line=dict(color="#FB7185", dash="dot", width=2.4),
                hovertemplate="Stress-Rente (P10): %{y:,.0f} Euro/M.",
            ))

    m_ein_tot = m_eig + m_gzul + m_kzul + m_ers
    y_max_ep = max(float(np.max(m_ein_tot)) if len(m_ein_tot) else 0.0, float(np.max(m_aus)) if len(m_aus) else 0.0)
    layout = _base_plotly_layout(
        title_main=f"{kontext_titel}: {fokus_produkt}",
        title_sub=f"{kontext_sub} | Darstellung: {unit_lbl}",
        x_title=x_title,
        y_title=f"Monatliche Zahlung ({unit_lbl}, €/M.)",
        height=530, bottom_margin=165, legend_y=-0.27,
    )
    layout["margin"]["t"] = 114
    layout["title"]["y"] = 0.975
    layout["barmode"] = "stack"
    layout["bargap"] = 0.14
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["range"] = [0.0, max(500.0, y_max_ep * 1.14)]
    layout["xaxis"]["dtick"] = 5
    fig.update_layout(**layout)
    return fig


def render_ueberblick_gesamtbilanz_block(
    cf_map: Dict[str, Dict[str, Any]],
    x_ages: np.ndarray,
    start_alter: int,
    renten_alter: int,
    anspar_j: int,
    wunsch_rente_real: float,
    makro: MakroParameter,
    kontext_titel_scatter: str,
    kontext_titel_bilanz: str,
    kontext_sub: str,
    eckdaten_wert: str,
    eckdaten_sub: str,
    ausz_kurz_txt: str,
    is_real: bool,
    key_prefix: str,
    ist_median: bool = False,
    kombi_alter: Optional[int] = None,
    umschichtung_jahre: int = 0,
    hat_umschichtung: bool = False,
    mit_etf_ref: bool = True,
    produkt_labels: Optional[Dict[str, str]] = None,
) -> None:
    """
    Einheitlicher Abschnitt 1 fuer alle Hauptreiter (Auf einen Blick):
    1) 4 produktuebergreifende Eckdaten-Kacheln (Zeitraum/Alter, monatliche Sparrate fuer alle 5 Produkte,
       Ziel-Wunschrente & Auszahlungsform, bester Gesamtnutzen inkl. Hebelfaktor) – keine produktspezifische
       Foerder-Kachel und keine verwirrende Durchschnitts-Rentenspanne!
    2) Chart 1.1: Einheitlicher Scatterplot (Monatliche Sparrate + ausgezahlte Netto-Monatsrente je Produkt
       ueber das Lebensalter; in Block-Bootstrap umschaltbar zwischen Median P50 und Stresspfad P10).
    3) Chart 1.2: Gesamtbilanz 'Was ging rein -> Was geht raus' aller 5 Produkte + aufklappbare Kurzbilanz.
    """
    unit_short = "real" if is_real else "nominal"
    med_prefix = "Median " if ist_median else ""

    best_s = max(cf_map.keys(), key=lambda s: cf_map[s]["gesamt_netto"])
    d_best = cf_map[best_s]

    eig_tot = d_best["eigen"]
    m_eig_arr = d_best["yr_eigen"] / 12.0
    spar_start = float(m_eig_arr[0]) if len(m_eig_arr) > 0 else 0.0
    spar_ende = float(m_eig_arr[max(0, min(len(m_eig_arr) - 1, anspar_j - 1))]) if anspar_j > 0 else 0.0
    if abs(spar_ende - spar_start) < 2.0:
        spar_kpi_val = f"{_fmt_eur(spar_start)}/Monat"
    else:
        spar_kpi_val = f"{_fmt_eur(spar_start)} → {_fmt_eur(spar_ende)}/M."

    entn_j_eff = max(1, len(x_ages) - anspar_j)
    if is_real:
        ziel_kpi_val = f"{_fmt_eur(wunsch_rente_real)}/Monat"
        ziel_kpi_sub = f"{ausz_kurz_txt} (heutige Kaufkraft)"
    else:
        z_start_n = wunsch_rente_real * ((1.0 + makro.dynamik_entnahme_pa) ** anspar_j)
        z_ende_n = wunsch_rente_real * ((1.0 + makro.dynamik_entnahme_pa) ** (anspar_j + entn_j_eff))
        ziel_kpi_val = f"{_fmt_eur(z_start_n)} → {_fmt_eur(z_ende_n)}/M."
        ziel_kpi_sub = f"{ausz_kurz_txt} ({_fmt_eur(wunsch_rente_real)}/M. real)"

    ges_best = d_best["gesamt_netto"]
    faktor_best = (ges_best / eig_tot) if eig_tot > 1e-6 else 0.0

    _render_kpi_grid([
        (
            "Zeitraum & Lebensalter",
            eckdaten_wert,
            eckdaten_sub,
            False,
        ),
        (
            f"Rein: Monatliche Sparrate ({unit_short})",
            spar_kpi_val,
            f"Für alle 5 Produkte gleich | Gesamter Eigenaufwand: {_fmt_eur(eig_tot)}",
            False,
        ),
        (
            f"Ziel: Gewünschte Monatsrente ({unit_short})",
            ziel_kpi_val,
            ziel_kpi_sub,
            False,
        ),
        (
            f"Raus: Bester {med_prefix}Gesamtnutzen ({unit_short})",
            f"{_fmt_eur(ges_best)} ({_fmt_num(faktor_best, 1)}×)",
            f"Platz 1: {best_s} (Rente {_fmt_eur(d_best['kum_entn'])} + Rest {_fmt_eur(d_best['rest_netto'])})",
            True,
        ),
    ])

    st.markdown("### 1.1 Monatliche Einzahlung und ausgezahlte Netto-Monatsrente nach Produkt")
    st.markdown(
        _guide_html(
            "<b>Auf einen Blick:</b> Links in der Einzahlphase siehst du deine monatliche <b>Eigene Sparrate</b> "
            "(für alle 5 Produkte identisch) sowie ggf. den staatlichen Zuschlag bei AV-Depot/Hybrid. "
            "Rechts in der Auszahlphase zeigt jeder Punkt pro Lebensalter die <b>tatsächlich ausgezahlte Netto-Monatsrente je Produkt</b> – "
            "so erkennst du sofort, welches Produkt deine Wunschrente bis zum Endalter durchhält und welches vorher abbricht."
        ),
        unsafe_allow_html=True,
    )

    nutze_p10 = False
    hat_p10 = any(cf_map[s].get("yr_ausz_p10") is not None for s in cf_map)
    if hat_p10:
        scatter_perc = st.radio(
            "Pfad für ausgezahlte Monatsrente im Scatterplot",
            ["p50", "p10"],
            index=0,
            horizontal=True,
            format_func=lambda k: (
                "Typischer Verlauf (Median, P50)"
                if k == "p50"
                else "Stresspfad (10. Perzentil, P10 – schlechteste 10 % der Börsenpfade)"
            ),
            key=f"{key_prefix}_scatter_perc",
            help=(
                "Median (P50): Zeigt die typische monatliche Netto-Rente über alle simulierten Börsenpfade.\n"
                "Stresspfad (P10): Zeigt, ab welchem Alter einzelne Produkte in den schlechtesten 10 % der Börsenverläufe ihre Rente kürzen oder auf 0 Euro fallen."
            ),
        )
        nutze_p10 = (scatter_perc == "p10")

    titel_sc_eff = (
        f"{kontext_titel_scatter} (10. Perzentil – Stresspfad)"
        if nutze_p10
        else kontext_titel_scatter
    )
    st.plotly_chart(
        plot_monatliche_sparrate_und_rente_scatter_plotly(
            cf_map=cf_map,
            x_ages=x_ages,
            start_alter=start_alter,
            renten_alter=renten_alter,
            anspar_j=anspar_j,
            wunsch_rente_real=wunsch_rente_real,
            makro=makro,
            is_real=is_real,
            kontext_titel=titel_sc_eff,
            kontext_sub=kontext_sub,
            kombi_alter=kombi_alter,
            umschichtung_jahre=umschichtung_jahre,
            hat_umschichtung=hat_umschichtung,
            nutze_p10=nutze_p10,
            mit_etf_ref=mit_etf_ref,
            produkt_labels=produkt_labels,
        ),
        use_container_width=True, config=PLOTLY_CONFIG, theme=None,
    )

    st.markdown("### 1.2 Gesamtbilanz aller 5 Produkte: Was ging rein → Was geht raus")
    st.markdown(
        _guide_html(
            "<b>Herkunft des Gesamtnutzens:</b> Jeder Balken zerlegt das Endergebnis in <b>Eigene Einzahlungen (blau)</b>, "
            "<b>Grundzulage (orange)</b>, ggf. <b>Kinderzulage (pink)</b>, <b>Steuererstattungen (violett)</b> und "
            "<b>Netto-Kapitalertrag (grün)</b>. Die <b>gelbe Raute</b> markiert, wie viel davon als kumulierte Netto-Rente ausgezahlt wurde."
        ),
        unsafe_allow_html=True,
    )
    st.plotly_chart(
        plot_rein_raus_gesamtbilanz_plotly(cf_map, kontext_titel_bilanz, kontext_sub, is_real),
        use_container_width=True, config=PLOTLY_CONFIG, theme=None,
    )

    hat_kinder_any = any(cf_map[s].get("kinderzulagen", 0.0) > 1.0 for s in cf_map)
    with st.expander(f"Kurzbilanz-Tabelle: Was ging rein – Was geht raus für alle 5 Produkte ({unit_short})", expanded=False):
        bilanz_rows = []
        for s in sorted(cf_map.keys(), key=lambda k: cf_map[k]["gesamt_netto"], reverse=True):
            d_s = cf_map[s]
            gz_s = d_s.get("grundzulagen", d_s["zulagen"])
            kz_s = d_s.get("kinderzulagen", 0.0)
            rein_s = d_s["eigen"] + gz_s + kz_s + d_s["erstattung"]
            aus_sl = (d_s["yr_ausz"] / 12.0)[anspar_j:] if anspar_j < len(d_s["yr_ausz"]) else (d_s["yr_ausz"] / 12.0)
            rs0 = float(aus_sl[0]) if len(aus_sl) > 0 else 0.0
            rs_end = float(aus_sl[-1]) if len(aus_sl) > 0 else 0.0
            row_b: Dict[str, Any] = {
                "Produkt": s,
                f"Eigen eingezahlt ({unit_short})": round(d_s["eigen"]),
                f"Grundzulage ({unit_short})": round(gz_s),
            }
            if hat_kinder_any:
                row_b[f"Kinderzulage ({unit_short})"] = round(kz_s)
            row_b.update({
                f"Steuererstattungen ({unit_short})": round(d_s["erstattung"]),
                f"Start-Rente €/M. ({unit_short})": round(rs0),
                f"End-Rente €/M. ({unit_short})": round(rs_end),
                f"Kum. Netto-Rente ({unit_short})": round(d_s["kum_entn"]),
                f"Netto-Restkapital ({unit_short})": round(d_s["rest_netto"]),
                f"Netto-Kapitalertrag ({unit_short})": round(d_s["gesamt_netto"] - rein_s),
                "Faktor (Raus / Eigen)": round(d_s["gesamt_netto"] / max(1.0, d_s["eigen"]), 2),
            })
            bilanz_rows.append(row_b)
        st.dataframe(pd.DataFrame(bilanz_rows), use_container_width=True, hide_index=True)


def render_einzelprodukt_cashflow_block(
    fd: Dict[str, Any],
    fokus_produkt: str,
    x_years: np.ndarray,
    split_x: float,
    anspar_j: int,
    x_title: str,
    kontext_titel: str,
    kontext_sub: str,
    is_real: bool,
    ist_median: bool = False,
) -> None:
    """
    Zeigt im Einzelprodukt-Detailbereich (Abschnitt 3.1 aller Hauptreiter) die 4 fokussierten
    Cashflow-Kacheln (inkl. produktspezifischer Foerderung) sowie den Vollbreiten-Verlaufschart.
    """
    unit_short = "real" if is_real else "nominal"
    med_prefix = "Median " if ist_median else ""

    eig_tot = fd["eigen"]
    gzul_tot = fd.get("grundzulagen", fd["zulagen"])
    kzul_tot = fd.get("kinderzulagen", 0.0)
    ers_tot = fd["erstattung"]
    foerd_tot = gzul_tot + kzul_tot + ers_tot
    rein_tot = eig_tot + foerd_tot
    entn_tot = fd["kum_entn"]
    rest_tot = fd["rest_netto"]
    ges_tot = fd["gesamt_netto"]
    faktor_eig = (ges_tot / eig_tot) if eig_tot > 1e-6 else 0.0

    m_eig_arr = fd["yr_eigen"] / 12.0
    m_aus_arr = fd["yr_ausz"] / 12.0
    spar_start = float(m_eig_arr[0]) if len(m_eig_arr) > 0 else 0.0
    spar_ende = float(m_eig_arr[max(0, min(len(m_eig_arr) - 1, anspar_j - 1))]) if anspar_j > 0 else 0.0

    aus_slice = m_aus_arr[anspar_j:] if anspar_j < len(m_aus_arr) else m_aus_arr
    r_start = float(aus_slice[0]) if len(aus_slice) > 0 else 0.0
    r_mid = float(aus_slice[len(aus_slice) // 2]) if len(aus_slice) > 0 else 0.0
    r_end = float(aus_slice[-1]) if len(aus_slice) > 0 else 0.0

    if foerd_tot <= 1.0:
        foerd_sub = "Keine staatliche Förderung (reine Eigenleistung)"
    elif kzul_tot > 1.0:
        foerd_sub = f"Grundz.: {_fmt_eur(gzul_tot)} | Kinderz.: {_fmt_eur(kzul_tot)} | Erstatt.: {_fmt_eur(ers_tot)}"
    else:
        foerd_sub = f"Grundzulage: {_fmt_eur(gzul_tot)} | Steuererstattungen: {_fmt_eur(ers_tot)}"

    _render_kpi_grid([
        (
            f"Rein: Eigene Einzahlungen ({unit_short})",
            _fmt_eur(eig_tot),
            f"Sparrate: {_fmt_eur(spar_start)}/M. → Ende {_fmt_eur(spar_ende)}/M. ({anspar_j} J.)",
            False,
        ),
        (
            f"Rein: Zulagen + Steuererstattung ({unit_short})",
            _fmt_eur(foerd_tot),
            foerd_sub,
            False,
        ),
        (
            f"Raus: {med_prefix}Monatsrente ({unit_short})",
            f"Start {_fmt_eur(r_start)}/M.",
            f"Mitte: {_fmt_eur(r_mid)}/M. → Ende: {_fmt_eur(r_end)}/M.",
            False,
        ),
        (
            f"Raus: {med_prefix}Gesamtnutzen ({unit_short})",
            f"{_fmt_eur(ges_tot)} ({_fmt_num(faktor_eig, 1)}×)",
            f"Rente: {_fmt_eur(entn_tot)} + Rest: {_fmt_eur(rest_tot)} (Rein gesamt: {_fmt_eur(rein_tot)})",
            True,
        ),
    ])

    st.plotly_chart(
        plot_einzelprodukt_cashflow_verlauf_plotly(
            fd=fd,
            fokus_produkt=fokus_produkt,
            x_years=x_years,
            split_x=split_x,
            x_title=x_title,
            kontext_titel=kontext_titel,
            kontext_sub=kontext_sub,
            is_real=is_real,
        ),
        use_container_width=True, config=PLOTLY_CONFIG, theme=None,
    )


# =============================================================================
# 7. PRODUKT-DOSSIERS (TIEFENANALYSE STEUERN, LIVE-RECHENBEISPIELE & TEXTUMBRUCH)
# =============================================================================

def _step_html(titel: str, text: str) -> str:
    return f'<div class="step-card"><div class="step-title">{titel}</div>{text}</div>'


def _guide_html(text_body: str) -> str:
    return f'<div class="chart-guide">{text_body}</div>'


def _render_auszahlungs_konzeptkarten(renten_alter: int, kombi_alter: int) -> None:
    """Rendert 3 kompakte, allgemein verstaendliche Karten zu Entnahmeplan, Leibrente und Kombi-Rente."""
    ea_r = _fmt_pct(ertragsanteil_fuer_alter(int(renten_alter)), 0)
    ea_k = _fmt_pct(ertragsanteil_fuer_alter(int(kombi_alter)), 0)
    st.markdown(
        '<div class="concept-grid">'
        '<div class="concept-card c-amber">'
        '<div class="concept-title">1. Entnahmeplan (flexibel &amp; vererbbar)</div>'
        'Dein Geld bleibt im Ruhestand <b>weiter am Aktienmarkt investiert</b>. Du verkaufst jeden Monat nur so viel, '
        'wie du für deine Wunschrente brauchst.<br>'
        '<b>Vorteil:</b> Höchste Renditechance, volle Flexibilität und vererbbares Restkapital.<br>'
        '<b>Risiko:</b> Bei langen Börsencrashs oder sehr hohem Alter kann das Guthaben aufgebraucht sein.'
        '</div>'
        '<div class="concept-card">'
        f'<div class="concept-title">2. Leibrente / „ewige Rente“ (ab Alter {renten_alter})</div>'
        'Am Rentenbeginn tauschst du dein Guthaben (ganz oder teilweise) gegen eine <b>lebenslang garantierte Monatsrente</b> '
        'ein. Das Geld wechselt vom Aktien-ETF ins sichere Deckungsvermögen des Versicherers.<br>'
        f'<b>Vorteil:</b> 0 % Ausfallrisiko bis ins höchste Alter; bei Schicht 3 nur <b>{ea_r} Ertragsanteil</b> steuerpflichtig.<br>'
        '<b>Nachteil:</b> Geringere Rendite, verrentetes Kapital ist nach der Garantiezeit nicht mehr vererbbar.'
        '</div>'
        '<div class="concept-card c-blue">'
        f'<div class="concept-title">3. Kombi-Rente (Entnahme bis {kombi_alter}, dann Leibrente)</div>'
        f'Du startest im flexiblen Entnahmeplan und verrentest erst spät (z. B. mit <b>Alter {kombi_alter}</b>). '
        'Zusätzlich kannst du über die <b>Teil-Verrentungsquote (0–100 %)</b> nur einen Teil verrenten.<br>'
        f'<b>Doppelter Hebel:</b> Dein Kapital wächst länger am Aktienmarkt, der Rentenfaktor steigt im Alter deutlich '
        f'und der steuerpflichtige Ertragsanteil sinkt auf nur <b>{ea_k}</b>!'
        '</div>'
        '</div>',
        unsafe_allow_html=True,
    )


def _tax_box_html(titel: str, body: str) -> str:
    return f'<div class="tax-formula-box"><div class="step-title" style="color:#7DD3FC;">{titel}</div>{body}</div>'


def _render_two_col_cards(
    left_title: str,
    left_bullets: Sequence[str],
    right_title: str,
    right_bullets: Sequence[str],
    right_accent: str = "card-blue",
) -> None:
    l_li = "".join(f"<li>{b}</li>" for b in left_bullets)
    r_li = "".join(f"<li>{b}</li>" for b in right_bullets)
    st.markdown(
        f'<div class="dossier-grid">'
        f'<div class="dossier-card"><div class="dossier-card-title">{left_title}</div><ul>{l_li}</ul></div>'
        f'<div class="dossier-card {right_accent}"><div class="dossier-card-title">{right_title}</div><ul>{r_li}</ul></div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def _render_timeline(steps: Sequence[Tuple[str, str]]) -> None:
    items = []
    for idx, (head, body) in enumerate(steps, 1):
        items.append(
            f'<div class="timeline-step">'
            f'<div class="timeline-badge">{idx}</div>'
            f'<div class="timeline-body"><div class="timeline-head">{head}</div>{body}</div>'
            f'</div>'
        )
    st.markdown(f'<div class="timeline-wrap">{"".join(items)}</div>', unsafe_allow_html=True)


def _berechne_vap_beispiel_100k(makro: MakroParameter, steuer: SteuerParameter) -> Dict[str, float]:
    """Berechnet die jaehrliche Vorabpauschale (§ 18 InvStG) fuer 100.000 Euro Aktien-ETF-Bestand."""
    basisertrag = 100_000.0 * 0.70 * makro.basiszins_vorabpauschale_pa
    nach_tfs = basisertrag * (1.0 - steuer.teilfreistellung_depot)
    nach_pb = max(0.0, nach_tfs - steuer.sparer_pauschbetrag_pa)
    steuer_mit_pb = nach_pb * steuer.abgeltungssteuer
    steuer_ohne_pb = nach_tfs * steuer.abgeltungssteuer
    return {
        "basisertrag": basisertrag,
        "nach_tfs": nach_tfs,
        "nach_pb": nach_pb,
        "steuer_mit_pb": steuer_mit_pb,
        "steuer_ohne_pb": steuer_ohne_pb,
    }


def _render_dossier_verrentungs_abschnitt(
    produkt_name: str,
    renten_alter: int,
    rb_b: float,
    lr_str: str,
    ea_ratio: float,
    kosten: ProduktKosten,
    steuer: SteuerParameter,
    auszahlung: AuszahlungsOptionen,
    unit_short: str,
) -> None:
    """Erklaert in jedem Produkt-Dossier praezise, was am Tag der Verrentung mit Kapital, Kosten & Steuern passiert."""
    kombi_alt = max(renten_alter + 1, int(auszahlung.kombi_verrentung_alter))
    ea_kombi = ertragsanteil_fuer_alter(kombi_alt)
    vq_pct = int(round(float(np.clip(auszahlung.verrentungsquote, 0.0, 1.0)) * 100.0))

    st.markdown("### 5. Verrentung & ewige Rente: Was passiert am Tag der Verrentung mit deinem Geld?")
    st.caption("Basis-Wahl (Entnahmeplan / Leibrente / Kombi & Quote) unter Punkt 3 · Dynamik, Garantiezeit & Aktuarik unter Experten-Parameter → Punkt 5.")
    if produkt_name == "Freies ETF-Depot":
        st.markdown(
            _step_html(
                "Keine integrierte Leibrente – volle Kapitalmarktfreiheit",
                "Im freien ETF-Depot gibt es <b>keine automatische Verrentung</b>. Dein Kapital bleibt über die gesamte Auszahlphase "
                "im Kapitalmarkt (ETF + optional Tagesgeld) investiert und jederzeit vererbbar. Möchtest du dennoch eine lebenslange "
                "Leibrente, kannst du am Rentenbeginn oder später (z. B. mit 75) einen beliebigen Teil verkaufen (nach Abgeltungssteuer) "
                "und als Einmalbeitrag in eine externe <b>private Sofortrente</b> einzahlen (dann Ertragsanteil nach § 22 EStG).",
            ),
            unsafe_allow_html=True,
        )
        return

    if produkt_name == "Hybrid (Altersvorsorgedepot und ETF)":
        rf_base = kosten.av_rentenfaktor_10k
        rf_kombi = skaliere_rentenfaktor_nach_alter(rf_base, renten_alter, kombi_alt, auszahlung.altersanpassung_rf_aktiv)
        render_doc_table(
            ["Aspekt am Verrentungstag (Hybrid)", "Konkrete Wirkung bei deinen aktuellen Einstellungen"],
            [
                ("Was wird verrentet?", f"Nur der geförderte AV-Kern (bei aktiver Verrentungsquote: {vq_pct} % des AV-Kerns) wird gegen eine lebenslange Rente getauscht; dein freies ETF-Depot bleibt zu 100 % am Kapitalmarkt investiert und vererbbar."),
                ("Kapitalanlage in der Auszahlphase", "Der verrentete AV-Teil wechselt ins konservative Sicherungsvermögen des Verrentungspartners (0 % Kursrisiko); das freie ETF-Depot arbeitet parallel weiter im Aktien-/Tagesgeld-Mix."),
                ("Höhe & Rentenfaktor (67 vs. Kombi)", f"AV-Rentenfaktor bei Alter {renten_alter}: {_fmt_num(rf_base, 1)} € / 10.000 € (Start-Sockelrente netto: {lr_str}) → bei Kombi-Verrentung ab Alter {kombi_alt} aktuariell ca. {_fmt_num(rf_kombi, 1)} € / 10.000 €."),
                ("Steuer & Pleitewahrscheinlichkeit", "Die AV-Leibrente unterliegt zu 100 % der persönlichen ESt, fließt aber lebenslang (0 % Ausfall auf den Sockel). Eine ausgewiesene Pleitequote > 0 % im Hybrid-Kombi-Modus betrifft ausschließlich den freien ETF-Zusatzbedarf."),
            ],
            col_widths=["28%", "72%"],
        )
        return

    if produkt_name == "Altersvorsorgedepot komplett":
        rf_base = kosten.av_rentenfaktor_10k
        rf_kombi = skaliere_rentenfaktor_nach_alter(rf_base, renten_alter, kombi_alt, auszahlung.altersanpassung_rf_aktiv)
        render_doc_table(
            ["Aspekt am Verrentungstag (AV komplett)", "Konkrete Wirkung bei deinen aktuellen Einstellungen"],
            [
                ("Was passiert mit dem Kapital?", f"Bei 100 % Verrentung wird das gesamte Vertragsguthaben (brutto {_fmt_eur(rb_b)}, {unit_short}) an den Verrentungspartner übertragen; dein liquider Kapitalstock wird zu 0 Euro. Bei Teil-Verrentung ({vq_pct} %) wächst der Rest im Depot weiter."),
                ("Kapitalanlage in der Auszahlphase", "Der verrentete Betrag verlässt den Aktien-ETF und liegt im konservativen Sicherungsvermögen (Deckungsstock) des Versicherers – keine Börsenschwankungen mehr, aber geringere interne Verzinsung."),
                ("Rentenfaktor & Dynamik", f"Basis-Rentenfaktor (Alter {renten_alter}): {_fmt_num(rf_base, 1)} € / 10.000 € (Start-Leibrente netto: {lr_str}). Bei Kombi-Verrentung ab Alter {kombi_alt}: ca. {_fmt_num(rf_kombi, 1)} € / 10.000 €. Laufende Steigerung: {_fmt_pct(auszahlung.leibrente_dynamik_pa, 1)} p.a."),
                ("Steuer & Vererbbarkeit", f"Geförderter Rententeil: 100 % ESt. Ungeförderter Rententeil: nur Ertragsanteil (§ 22 EStG: {_fmt_pct(ea_ratio, 0)} bei Alter {renten_alter}, sinkt auf {_fmt_pct(ea_kombi, 0)} bei Alter {kombi_alt}!). Nach Ablauf der Rentengarantiezeit ({auszahlung.rentengarantiezeit_jahre} J.) verfällt der verrentete Teil im Todesfall."),
            ],
            col_widths=["28%", "72%"],
        )
        return

    if produkt_name == "Schicht 3 Nettopolice":
        rf_base = kosten.s3_netto_rentenfaktor_10k
        rf_kombi = skaliere_rentenfaktor_nach_alter(rf_base, renten_alter, kombi_alt, auszahlung.altersanpassung_rf_aktiv)
        render_doc_table(
            ["Aspekt am Verrentungstag (Nettopolice)", "Konkrete Wirkung bei deinen aktuellen Einstellungen"],
            [
                ("Was passiert mit dem Kapital & Kosten?", f"Der verrentete Anteil ({vq_pct} % von brutto {_fmt_eur(rb_b)}, {unit_short}) geht ins Sicherungsvermögen des Versicherers über; auf den verrenteten Teil entfallen die laufenden Stückkosten ({_fmt_eur(kosten.s3_netto_stueckkosten_pa)}/J.) und Gamma ({_fmt_pct(kosten.s3_netto_gamma_pa, 2)})."),
                ("Kapitalanlage in der Auszahlphase", "Klassische Leibrente: 100 % im Sicherungsvermögen (0 % Kursrisiko, Überschussbeteiligung als Rentendynamik). Bei Teil-Verrentung < 100 % bleibt der nicht verrentete Teil weiter im ETF investiert."),
                ("Rentenfaktor & Ertragsanteil-Sprung", f"Bei Alter {renten_alter}: Faktor {_fmt_num(rf_base, 1)} € / 10.000 € und Ertragsanteil {_fmt_pct(ea_ratio, 0)} (Start-Leibrente netto: {lr_str}). Bei Kombi-Verrentung ab Alter {kombi_alt}: Faktor steigt aktuariell auf ca. {_fmt_num(rf_kombi, 1)} € UND Ertragsanteil sinkt auf nur {_fmt_pct(ea_kombi, 0)}!"),
                ("Ausfallrisiko & Nachlass", f"Bei 100 % Verrentung sinkt die Pleitewahrscheinlichkeit auf 0,0 %. Im Todesfall zahlen Hinterbliebene keine ESt auf Restleistungen innerhalb der Rentengarantiezeit ({auszahlung.rentengarantiezeit_jahre} J.); danach endet die Zahlung."),
            ],
            col_widths=["28%", "72%"],
        )
        return

    # HARF22 Bruttopolice
    rf_base = kosten.s3_brutto_rentenfaktor_10k
    rf_kombi = skaliere_rentenfaktor_nach_alter(rf_base, renten_alter, kombi_alt, auszahlung.altersanpassung_rf_aktiv)
    render_doc_table(
        ["Aspekt am Verrentungstag (HARF22)", "Konkrete Wirkung bei deinen aktuellen Einstellungen"],
        [
            ("Was passiert mit dem Kapital & Kosten?", f"Der verrentete Anteil ({vq_pct} % von brutto {_fmt_eur(rb_b)}, {unit_short}) wird in eine lebenslange HDI-Rente umgewandelt. Die laufenden Guthabenkosten der Ansparphase ({_fmt_pct(kosten.s3_brutto_gamma_pa, 3)}) enden regulär; 1,50 % Rentenbezugskosten sind im garantierten Faktor bereits kalkuliert."),
            ("Kapitalanlage in der Auszahlphase", "Klassisch (100 % Sicherungsvermögen): garantierter Faktor 21,00 € (0,25 % Rechnungszins + Überschüsse). Achtung beim 50-%-fondsgebundenen Bezug (HDI-Musterangebot): garantierter Faktor halbiert sich auf 10,50 € und es greift anfangs die 12/62-Regel statt des Ertragsanteils."),
            ("Rentenfaktor & Kombi-Effekt", f"Bei Alter {renten_alter}: Faktor {_fmt_num(rf_base, 1)} € / 10.000 € und Ertragsanteil {_fmt_pct(ea_ratio, 0)} (Start-Leibrente netto: {lr_str}). Bei Kombi ab Alter {kombi_alt}: Faktor steigt auf ca. {_fmt_num(rf_kombi, 1)} € bei nur {_fmt_pct(ea_kombi, 0)} Ertragsanteil."),
            ("Ausfallrisiko & Nachlass", f"Bei 100 % Verrentung 0,0 % Ausfallrisiko; durch die hohen Ansparkosten (Alpha/Beta) liegt die Start-Leibrente im Produktvergleich aber spürbar unter Nettopolice und AV-Depot. Garantiezeit im Modell: {auszahlung.rentengarantiezeit_jahre} Jahre."),
        ],
        col_widths=["28%", "72%"],
    )


def render_produkt_detailseite(
    produkt_name: str,
    det_res: Dict[str, Dict],
    dossier_sens: Dict[str, Dict[str, List[Tuple[str, str, str, str]]]],
    jahre_x: np.ndarray,
    det_anspar_j: int,
    det_entn_j: int,
    feste_rendite_pa: float,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renten_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    is_real: bool,
    auszahlung: AuszahlungsOptionen = AuszahlungsOptionen(),
) -> None:
    r = det_res[produkt_name]
    r_etf = det_res["Freies ETF-Depot"]
    unit_short = "real" if is_real else "nominal"
    plan_txt = beschreibe_umschichtungsplan(allokation)

    # Live-Steuer- und Beispielwerte aus aktuellen Reglern & Simulation
    ea_ratio = ertragsanteil_fuer_alter(renten_alter)
    est_eff_alt_av = berechne_eff_est_satz_alter(steuer, 12.0 * ziel_entnahme_real * 0.85, False)
    est_eff_alt_s3 = berechne_eff_est_satz_alter(steuer, 12.0 * ziel_entnahme_real * 0.35, False)
    eff_etf_tax_r = (1.0 - steuer.teilfreistellung_depot) * steuer.abgeltungssteuer
    eff_s3_gewinn_tax_r = (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor * est_eff_alt_s3
    eff_av_ungef_tax_r = steuer.halbeinkuenfte_faktor * est_eff_alt_av
    eff_lr_s3_tax_r = ea_ratio * est_eff_alt_s3
    zuschlag_txt = (
        ("inkl. 5,5 % Soli" if steuer.soli_auf_est else "ohne Soli")
        + (f" + {_fmt_pct(steuer.kirchensteuer_satz, 0)} KiSt" if steuer.kirchensteuer_satz > 0 else ", ohne KiSt")
    )

    steuer_modus_kurz = (
        f"Progressiver ESt-Tarif (§ 32a EStG über {_fmt_eur(steuer.sonstiges_einkommen_alter_real)} sonstigem Alterseinkommen, {zuschlag_txt})"
        if steuer.progressiver_est_tarif
        else f"Pauschaler ESt-Satz von {_fmt_pct(steuer.eff_est_alter_flach, 1)} ({zuschlag_txt})"
    )

    # Echte simulierte Gewinnquoten & Topf-Anteile zu Rentenbeginn
    gq_etf = float(r.get("rb_etf_gewinnquote", 0.65))
    gq_avu = float(r.get("rb_avu_gewinnquote", 0.65))
    gq_s3 = float(r.get("rb_s3_gewinnquote", 0.65))
    av_gef_ant = float(r.get("rb_av_gef_anteil", 0.50))

    # Vorabpauschalen-Beispiel bei 100.000 Euro Bestand
    vap100 = _berechne_vap_beispiel_100k(makro, steuer)

    # Foerder-Beispiel Monat 1 / Jahr 1 (inkl. optionaler Kinderzulage, sofern ab Jahr 1 aktiv)
    av_eigen_m1 = min(150.0, start_budget_real)
    av_gzul_m1 = 45.0 * (av_eigen_m1 / 150.0)
    av_kzul_m1 = (
        ((int(makro.anzahl_kinder) * float(makro.kinderzulage_pa)) / 12.0) * (av_eigen_m1 / 150.0)
        if (int(makro.anzahl_kinder) > 0 and int(makro.kinderzulage_start_jahr) <= 1 and int(makro.kinderzulage_dauer_jahre) > 0)
        else 0.0
    )
    av_zulage_m1 = av_gzul_m1 + av_kzul_m1
    av_ersparnis_m1 = (av_eigen_m1 + av_zulage_m1) * steuer.eff_est_anspar
    av_erstattung_m1 = max(0.0, av_ersparnis_m1 - av_zulage_m1)
    rest_m1 = max(0.0, start_budget_real - av_eigen_m1)

    rb_b = r["rentenbeg_brutto_real"] if is_real else r["rentenbeg_brutto_nom"]
    rb_n = r["rentenbeg_netto_real"] if is_real else r["rentenbeg_netto_nom"]
    rb_b_real = r["rentenbeg_brutto_real"]
    gn = r["gesamt_netto_real"] if is_real else r["gesamt_netto_nom"]
    gn_etf = r_etf["gesamt_netto_real"] if is_real else r_etf["gesamt_netto_nom"]
    eigen_tot = r["eigen_real"] if is_real else r["eigen_nom"]
    dir_k_tot = r["direkte_kosten_real"] if is_real else r["direkte_kosten_nom"]
    vap_tot = r["vap_steuer_real"] if is_real else r["vap_steuer_nom"]
    entn_st_tot = r["entn_steuer_real"] if is_real else r["entn_steuer_nom"]
    kum_entn = r["kum_entn_real"] if is_real else r["kum_entn_nom"]
    rest_n = r["rest_netto_real"] if is_real else r["rest_netto_nom"]
    lr_val = r["leibrente_real"] if is_real else r["leibrente_nom"]
    lr_str = f"{_fmt_eur(lr_val)}/Monat" if lr_val is not None else "—"
    status_txt = (
        f"Stabil über volle {det_entn_j} Jahre"
        if r["erschoepft_monat"] is None
        else f"Erschöpft nach {_fmt_num(r['erschoepft_monat'] / 12.0, 1)} Jahren"
    )
    diff_etf_str = f"{(gn - gn_etf):+,.0f} Euro".replace(",", ".")

    st.subheader(f"Produkt-Dossier: {produkt_name}")

    _render_kpi_grid([
        (f"Kapital zu Rentenbeginn vor Steuern ({unit_short})", _fmt_eur(rb_b), f"Nach {det_anspar_j} Jahren bei {_fmt_pct(feste_rendite_pa, 2)} Rendite", False),
        (f"Kapital zu Rentenbeginn nach Steuern ({unit_short})", _fmt_eur(rb_n), "Sofortiger Liquidationswert", False),
        (f"Gesamtauszahlungen plus Endvermögen nach Steuern ({unit_short})", _fmt_eur(gn), f"Entnahmen {_fmt_eur(kum_entn)} + Rest {_fmt_eur(rest_n)}", produkt_name == "Hybrid (Altersvorsorgedepot und ETF)"),
        (
            f"Abstand zum freien ETF-Depot ({unit_short})" if produkt_name != "Freies ETF-Depot" else f"Eigener Netto-Aufwand ({unit_short})",
            diff_etf_str if produkt_name != "Freies ETF-Depot" else _fmt_eur(eigen_tot),
            status_txt if produkt_name != "Freies ETF-Depot" else f"Laufende & Auszahlungssteuern/Kosten: {_fmt_eur(vap_tot + entn_st_tot + dir_k_tot)}",
            False,
        ),
    ])

    st.plotly_chart(
        plot_einzelprodukt_verlauf_plotly(
            produkt_name, r, r_etf, jahre_x, det_anspar_j, feste_rendite_pa, is_real,
            start_alter=int(renten_alter) - int(det_anspar_j),
        ),
        use_container_width=True, config=PLOTLY_CONFIG, theme=None,
    )

    # =========================================================================
    # PRODUKT 1: HYBRID (ALTERSVORSORGEDEPOT UND ETF)
    # =========================================================================
    if produkt_name == "Hybrid (Altersvorsorgedepot und ETF)":
        st.markdown("### 1. Zielgruppe und optimaler Einsatzbereich")
        _render_two_col_cards(
            "Für wen geeignet?",
            [
                "<b>Angestellte und Förderberechtigte mit mittlerem bis hohem Einkommen:</b> Nutzen die volle Grundzulage plus Sonderausgabenabzug (Steuererstattung) im geförderten Kern.",
                "<b>Kosten- und flexibilitätsbewusste Langfristanleger:</b> Wollen staatliche Förderung mitnehmen, aber Überschüsse ohne Produktbindung und ohne Depotgebühren anlegen.",
                "<b>Sparer mit Sparraten oberhalb von 150 Euro pro Monat:</b> Ab diesem Betrag spielt die Aufteilung in geförderten Kern und freies Depot ihre volle Stärke aus.",
            ],
            "Wann besonders sinnvoll – und wann nicht?",
            [
                "<b>Sweet Spot:</b> Hoher Grenzsteuersatz im Erwerbsleben (z. B. 35–42 %), moderater Steuersatz im Ruhestand und günstige AV-Depotgebühr (unter 0,40 % p.a.).",
                "<b>Besonderer Vorteil bei Gleitpfad:</b> Der Sicherheitsbaustein lässt sich im AV-Kern steuerfrei umschichten, während der freie ETF-Teil flexibel vererbbar und jederzeit verfügbar bleibt.",
                "<b>Eher nicht geeignet:</b> Wer überhaupt keine Bindung bis zum Rentenalter akzeptiert, unter 150 Euro spart (dann deckungsgleich mit reinem AV-Depot) oder nicht zum förderberechtigten Personenkreis zählt.",
            ],
        )

        st.markdown(f"### 2. Live-Sensitivität gegenüber dem freien ETF-Depot ({unit_short})")
        st.caption("Zeigt, wie stark sich der Vorteil gegenüber dem freien ETF-Depot im deterministischen Modell verschiebt, wenn jeweils ein einzelner Parameter verändert wird.")
        render_doc_table(
            ["Parameter", "Getestete Variation", f"Auswirkung im aktuellen Szenario ({unit_short})", "Einordnung"],
            dossier_sens[produkt_name]["real" if is_real else "nominal"],
            col_widths=["20%", "22%", "28%", "30%"],
        )

        st.markdown("### 3. Tiefenanalyse Steuern: Regeln, Live-Rechenbeispiel und Optimierung")
        st.markdown("#### 3.1 Steuerliche Behandlung über den gesamten Lebenszyklus")
        render_doc_table(
            ["Phase / Thema", "Geförderter AV-Kern (bis 150 Euro/Monat)", "Freier ETF-Anteil (Überschuss + Steuererstattung)"],
            [
                ("Beiträge (Ansparphase)", f"Eigenbeitrag (bis 150 Euro/Monat) plus Grundzulage (bis 45 Euro/Monat) wirken als Sonderausgabenabzug. Das Finanzamt führt die Günstigerprüfung durch: Ist der Steuervorteil ({_fmt_pct(steuer.eff_est_anspar, 1)}) höher als die Zulage, wird die Differenz als Einkommensteuer-Erstattung ausgezahlt (anfangs ca. {_fmt_eur(av_erstattung_m1 * 12)}/Jahr).", "Einzahlung aus bereits versteuertem Nettoeinkommen; keine Zulagen und kein Sonderausgabenabzug."),
                ("Kapital & Erträge (Ansparphase)", "Vollständig nachgelagerte Besteuerung: keine jährliche Vorabpauschale, keine Abgeltungssteuer auf Dividenden oder Kursgewinne.", f"Jährliche Vorabpauschale (§ 18 InvStG) und Tagesgeldzinsen; {_fmt_pct(steuer.teilfreistellung_depot, 0)} Teilfreistellung auf Aktien-ETF und {_fmt_eur(steuer.sparer_pauschbetrag_pa)} Sparer-Pauschbetrag."),
                ("Umschichtung / Rebalancing", "Fondswechsel und Gleitpfad-Umschichtungen innerhalb des AV-Depots sind vollständig steuerfrei.", "Jeder ETF-Verkauf löst FIFO-Gewinnbesteuerung aus; Cashflow-Rebalancing über neue Sparraten und Steuererstattungen reduziert Verkäufe deutlich."),
                ("Renteneintritt & förderschädliche Kündigung", "Förderunschädlicher Abruf im Reformkonzept regulär ab Mindestalter (voraussichtlich Alter 65). Vorzeitige förderschädliche Kündigung erzwingt Rückzahlung aller Zulagen und Steuererstattungen plus volle Ertragsbesteuerung.", "Kein Mindestalter, keine Kündigungsabschläge, jederzeit freie Teil- oder Vollentnahme zum aktuellen Börsenkurs."),
                ("Auszahlung: Einmalauszahlung", "Im Reformkonzept voraussichtlich auf maximal 30 % zu Rentenbeginn begrenzt; voll einkommensteuerpflichtig (hohe Progressionsspitze nach § 32a EStG im Auszahlungsjahr beachten!).", f"Jederzeit 100 % möglich; Gewinne nach {_fmt_pct(steuer.teilfreistellung_depot, 0)} Teilfreistellung mit effektiv {_fmt_pct(eff_etf_tax_r, 2)} Abgeltungssteuer (FIFO) – keine ESt-Progression."),
                ("Auszahlung: Auszahlungsplan", f"Geplant mindestens bis Alter 85: 100 % der Auszahlung (Eigenbeiträge + Zulagen + Gewinne) unterliegen dem persönlichen ESt-Satz ({steuer_modus_kurz}, aktuell ca. {_fmt_pct(est_eff_alt_av, 1)}).", f"Beliebige monatliche Verkäufe; nur der Gewinnanteil jeder verkauften FIFO-Tranche wird mit effektiv {_fmt_pct(eff_etf_tax_r, 2)} besteuert (abzgl. Sparer-Pauschbetrag)."),
                ("Auszahlung: Lebenslange Leibrente", "Optional über Versicherer/Verrentungspartner; laufende Rente aus dem geförderten Kern wird zu 100 % nachgelagert besteuert (kein günstiger Ertragsanteil!).", "Nicht direkt integriert (nur über manuelle Einmalzahlung in eine private Sofortrente möglich)."),
                ("Immobilien-Entnahme (Wohnförderkonto)", "Falls § 92a EStG übernommen wird: förderunschädliche Entnahme für selbstgenutztes Wohneigentum möglich; entnommener Betrag wird auf fiktivem Wohnförderkonto (bisher 2 % p.a.) verzinst und im Alter voll versteuert (Einmalzahlung mit 30 % Abschlag).", "Uneingeschränkt und ohne Selbstnutzungspflicht als Eigenkapital (auch für vermietete Immobilien) nutzbar; nur realisierte Kursgewinne werden einmalig mit Abgeltungssteuer belastet."),
                ("Vererbung & Insolvenzschutz", "Wertpapiere als Sondervermögen; im Todesfall vererbbar (bei Auszahlung an Nicht-Ehegatten/Nicht-Kinder droht Rückforderung der Förderung).", "Sondervermögen (Bank-Insolvenzschutz); uneingeschränkt vererbbar nach Erbschaftsteuer-Freibeträgen (Erben übernehmen die Einstandskurse)."),
            ],
            col_widths=["22%", "39%", "39%"],
        )

        # Live-Rechenbeispiel 3.2 fuer Hybrid
        entn_bsp = 10_000.0
        av_teil = entn_bsp * av_gef_ant
        etf_teil = entn_bsp - av_teil
        st_av_bsp = av_teil * est_eff_alt_av
        etf_gew_bsp = etf_teil * gq_etf
        etf_stpfl_bsp = etf_gew_bsp * (1.0 - steuer.teilfreistellung_depot)
        st_etf_bsp = etf_stpfl_bsp * steuer.abgeltungssteuer
        st_ges_bsp = st_av_bsp + st_etf_bsp
        netto_ges_bsp = entn_bsp - st_ges_bsp
        est_einmal_30 = berechne_eff_est_satz_alter(steuer, max(1000.0, rb_b_real * av_gef_ant * 0.30), False)

        st.markdown("#### 3.2 Konkretes Live-Rechenbeispiel: So rechnet das Finanzamt bei deinen Einstellungen")
        st.markdown(
            _tax_box_html(
                "Ansparphase – Förderung im 1. Jahr & Vorabpauschale im freien ETF-Teil",
                f"<b>1) Geförderter AV-Kern (1. Jahr):</b> Eigenbeitrag <code>{_fmt_eur2(av_eigen_m1 * 12)}</code> + Grundzulage <code>{_fmt_eur2(av_zulage_m1 * 12)}</code> = "
                f"<b>{_fmt_eur2((av_eigen_m1 + av_zulage_m1) * 12)}</b> Sonderausgabenabzug. Bei {_fmt_pct(steuer.eff_est_anspar, 1)} Grenzsteuersatz ergibt sich eine "
                f"Gesamt-Steuerersparnis von <code>{_fmt_eur2(av_ersparnis_m1 * 12)}</code>. Nach Anrechnung der Zulage überweist das Finanzamt "
                f"<b>{_fmt_eur2(av_erstattung_m1 * 12)} Steuererstattung</b> im Monat {steuer.steuererstattung_monat} des Folgejahres direkt in dein freies ETF-Depot.<br>"
                f"<b>2) Freier ETF-Teil (Vorabpauschale § 18 InvStG bei 100.000 Euro Bestand):</b> "
                f"<code>100.000 € × 0,7 × {_fmt_pct(makro.basiszins_vorabpauschale_pa, 1)} Basiszins = {_fmt_eur(vap100['basisertrag'])}</code> Basisertrag → "
                f"nach {_fmt_pct(steuer.teilfreistellung_depot, 0)} Teilfreistellung <code>{_fmt_eur(vap100['nach_tfs'])}</code> steuerpflichtig → "
                f"nach {_fmt_eur(steuer.sparer_pauschbetrag_pa)} Sparer-Pauschbetrag fallen <b>{_fmt_eur2(vap100['steuer_mit_pb'])}/Jahr</b> an "
                f"(ohne freien Pauschbetrag: {_fmt_eur2(vap100['steuer_ohne_pb'])}/Jahr). Im AV-Kern beträgt die Vorabpauschale dagegen dauerhaft <b>0,00 Euro</b>.",
            ),
            unsafe_allow_html=True,
        )
        render_doc_table(
            ["Rechenschritt bei 10.000 Euro Brutto-Entnahme zu Rentenbeginn", f"AV-Kern ({_fmt_pct(av_gef_ant, 0)} Anteil)", f"Freier ETF-Teil ({_fmt_pct(1.0 - av_gef_ant, 0)} Anteil)", "Hybrid gesamt"],
            [
                ("1. Brutto-Entnahme aus dem Kapitalstock", _fmt_eur2(av_teil), _fmt_eur2(etf_teil), _fmt_eur2(entn_bsp)),
                ("2. Steuerfreier Kapitalrückfluss (eigene Einzahlungen)", "0,00 Euro (100 % nachgelagert)", f"{_fmt_eur2(etf_teil - etf_gew_bsp)} (Gewinnanteil {_fmt_pct(gq_etf, 1)})", _fmt_eur2(etf_teil - etf_gew_bsp)),
                ("3. Steuerpflichtige Basis nach Teilfreistellung", f"{_fmt_eur2(av_teil)} (keine TFS)", f"{_fmt_eur2(etf_stpfl_bsp)} (nach {_fmt_pct(steuer.teilfreistellung_depot, 0)} TFS)", _fmt_eur2(av_teil + etf_stpfl_bsp)),
                ("4. Anzuwendender Steuersatz (aktueller Regler)", f"{_fmt_pct(est_eff_alt_av, 1)} ESt (persönlich)", f"{_fmt_pct(steuer.abgeltungssteuer, 3)} Abgeltungssteuer", "Kombiniert (ohne Pauschbetrag)"),
                ("5. Steuerabzug an das Finanzamt", _fmt_eur2(st_av_bsp), _fmt_eur2(st_etf_bsp), _fmt_eur2(st_ges_bsp)),
                ("6. Netto-Auszahlung auf deinem Girokonto", _fmt_eur2(av_teil - st_av_bsp), _fmt_eur2(etf_teil - st_etf_bsp), f"{_fmt_eur2(netto_ges_bsp)} (effektiv {_fmt_pct(st_ges_bsp / entn_bsp, 1)} auf Auszahlung)"),
            ],
            col_widths=["31%", "23%", "23%", "23%"],
        )
        render_doc_table(
            ["Auszahlungsweg (Hybrid)", "Steuerliche Behandlung im AV-Kern", "Steuerliche Behandlung im freien ETF-Teil", "Effektive Wirkung bei deinen Daten"],
            [
                ("30 % Einmalauszahlung AV + Teilverkauf ETF", f"30 % des AV-Kerns ({_fmt_eur(rb_b_real * av_gef_ant * 0.30)} real) auf einen Schlag mit persönlicher ESt → Progressionsspitze auf ca. {_fmt_pct(est_einmal_30, 1)}!", f"Beliebiger Teilverkauf; Gewinnanteil nach {_fmt_pct(steuer.teilfreistellung_depot, 0)} TFS mit {_fmt_pct(eff_etf_tax_r, 2)} (keine Progression).", "Hohe Einmal-Entnahmen daher möglichst aus dem freien ETF-Teil bedienen, nicht aus dem AV-Kern."),
                ("Monatlicher Auszahlungsplan (Modell-Standard)", f"Laufend 100 % ESt-pflichtig (~{_fmt_pct(est_eff_alt_av, 1)}), streckt die Progression gleichmäßig über alle Rentenjahre.", f"Nur realisierte FIFO-Gewinne steuerpflichtig (~{_fmt_pct(eff_etf_tax_r, 2)} auf Gewinn); jährlicher Sparer-Pauschbetrag schützt zusätzlich.", f"Kombiniert im Rechenbeispiel nur {_fmt_pct(st_ges_bsp / entn_bsp, 1)} Steuer auf die gesamte Brutto-Entnahme."),
                ("Lebenslange Leibrente (AV-Kern)", "100 % der laufenden Rente unterliegt dem persönlichen ESt-Satz (kein Ertragsanteil!).", "Freies ETF-Depot bleibt als liquider, vererbbarer Kapitalpuffer neben der Leibrente bestehen.", "Sichert Grundbedarf über AV-Kern ab und bewahrt maximale Flexibilität über das freie Depot."),
            ],
            col_widths=["22%", "26%", "26%", "26%"],
        )

        st.markdown("#### 3.3 Steuer-Optimierungen & typische Steuerfallen")
        _render_two_col_cards(
            "Legale Steuer-Optimierungen in der Praxis",
            [
                "<b>Gestaffeltes Entsparen nach Progression:</b> In Jahren mit hohem sonstigen Einkommen (z. B. Abfindung, Übergangszeit) vorrangig aus dem freien ETF-Depot entnehmen (flache Abgeltungssteuer); in Jahren mit niedrigem Einkommen den AV-Kern im niedrigen § 32a-Bereich nutzen.",
                "<b>Steuererstattung konsequent reinvestieren:</b> Die jährliche Erstattung ins freie ETF-Depot ist der eigentliche Renditeturbo des Hybrid-Modells – wird sie verkonsumiert, schrumpft der Vorteil dramatisch.",
                "<b>ETF-Wechsel im freien Teil (FIFO-Optimierung):</b> Alle 7–10 Jahre auf einen anderen MSCI-World-ETF umschwenken, um im Alter zuerst jüngere, steuerärmere Anteile zu verkaufen.",
            ],
            "Typische Steuerfallen vermeiden",
            [
                "<b>30-%-Einmalentnahme aus dem AV-Kern im Jahr der letzten Gehaltszahlung:</b> Schiebt die Auszahlung direkt in den Spitzensteuersatz (42–45 %). Wenn überhaupt, erst im ersten vollen Kalenderjahr ohne Arbeitslohn entnehmen.",
                "<b>Förderschädliche Kündigung vor Rentenbeginn:</b> Erzwingt die komplette Rückzahlung aller Zulagen und Steuererstattungen der letzten Jahrzehnte auf einen Schlag.",
                "<b>Unnötige Überzahlung in teures AV-Depot:</b> Sobald die jährliche Fördergrenze ausgeschöpft ist, gehört jeder weitere Euro ins kostenlose freie Depot.",
            ],
            right_accent="card-amber",
        )

        st.markdown("### 4. Detaillierte Erklärung aller Kostenparameter")
        render_doc_table(
            ["Kostenparameter", "Aktueller Wert", "Wirkungsweise & Belastung"],
            [
                ("ETF-Fondskosten (TER)", f"{_fmt_pct(kosten.ter_pa, 2)} p.a.", "Wird täglich intern vom Fondsvermögen abgezogen – wirkt identisch auf den AV-Kern und das freie ETF-Depot."),
                ("Depotgebühr Altersvorsorgedepot", f"{_fmt_pct(kosten.av_depotgebuehr_pa, 2)} p.a.", "Laufende prozentuale Verwaltungsgebühr des AV-Anbieters; wirkt ausschließlich auf das geförderte Guthaben (nicht auf das freie Depot)."),
                ("Depotgebühr freies ETF-Depot", f"{_fmt_pct(kosten.etf_depotgebuehr_pa, 2)} p.a.", "Bei Direktbrokern regulär 0,00 %; reduziert bei höheren Werten die Rendite des freien Depot-Anteils."),
                ("Ordergebühr freies ETF-Depot", _fmt_pct(kosten.etf_ordergebuehr_quote, 2), f"Einmaliger Kaufabzug bei jeder Einzahlung und Wiederanlage im freien Depot. Kumulierte direkte Kosten im Szenario: {_fmt_eur(dir_k_tot)}."),
                ("Abschluss-, Beitrags- & Stückkosten", "0,00 % / 0 Euro", "Im reinen ETF-Hybrid-Modell fallen weder gezillmerte Provisionen noch laufende Beitragsabzüge an."),
            ],
            col_widths=["24%", "16%", "60%"],
        )

        _render_dossier_verrentungs_abschnitt(produkt_name, renten_alter, rb_b, lr_str, ea_ratio, kosten, steuer, auszahlung, unit_short)

        st.markdown("### 6. Schrittweiser Ablauf: Vom ersten bis zum letzten Euro")
        _render_timeline([
            ("Monat 1 – Erster Euro und Aufteilung", f"Von deiner Start-Sparrate ({_fmt_eur(start_budget_real)}) gehen <b>{_fmt_eur2(av_eigen_m1)}</b> ins Altersvorsorgedepot; der Staat legt anteilig <b>{_fmt_eur2(av_zulage_m1)}</b> Zulage drauf" + (f" (davon {_fmt_eur2(av_kzul_m1)} Kinderzulage)" if av_kzul_m1 > 0.01 else " (Grundzulage)") + f". Die verbleibenden <b>{_fmt_eur2(rest_m1)}</b> kaufst du direkt im kostenlosen ETF-Depot."),
            (f"Jahr 1 bis {det_anspar_j} – Steuererstattung & Zinseszins", f"Im Monat {steuer.steuererstattung_monat} des Folgejahres fließt die Einkommensteuer-Erstattung (anfangs ca. <b>{_fmt_eur(av_erstattung_m1 * 12)}/Jahr</b>) automatisch in dein freies ETF-Depot und arbeitet dort zusätzlich. Im freien Teil prüft die Depotbank am 1. Januar die Vorabpauschale; der AV-Kern wächst steuerfrei."),
            ("Vor Rentenbeginn – Gleitpfad & Umschichtung (Block-Bootstrap)", f"Aktiver Plan: {plan_txt} Der AV-Kern schichtet komplett steuerfrei um; im freien ETF-Depot lenkt Cashflow-Rebalancing neue Einzahlungen und Steuererstattungen zuerst ins Tagesgeld."),
            (f"Stichtag Rentenbeginn (Jahr {det_anspar_j}) – Kapitalstand", f"Im deterministischen Modell stehen brutto <b>{_fmt_eur(rb_b)}</b> beziehungsweise netto nach latenten Steuern <b>{_fmt_eur(rb_n)}</b> bereit (AV-Kern-Anteil: {_fmt_pct(av_gef_ant, 0)})."),
            (f"Auszahlphase (Jahr {det_anspar_j} bis {det_anspar_j + det_entn_j}) – Monatliche Rente", f"Jeden Monat werden netto <b>{_fmt_eur(ziel_entnahme_real)} (real)</b> entnommen – proportional aus dem AV-Kern (100 % ESt-pflichtig) und dem freien Depot (FIFO-Gewinne mit effektiv {_fmt_pct(eff_etf_tax_r, 2)} nach Sparer-Pauschbetrag). Kumulierte Auszahlungen: <b>{_fmt_eur(kum_entn)}</b>, Auszahlungssteuern: <b>{_fmt_eur(entn_st_tot)}</b>."),
            ("Letzter Euro & Nachlass", f"Am Ende der simulierten {det_entn_j} Entnahmejahre verbleibt ein Netto-Restvermögen von <b>{_fmt_eur(rest_n)}</b> ({status_txt})."),
        ])

        st.markdown("### 7. Modellgrenzen und Abweichungen zur Realität")
        render_doc_table(
            ["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"],
            [
                ("Entnahmereihenfolge im Alter", "Proportionale Entnahme aus beiden Töpfen ab Rentenbeginn.", "Zeitlich gestaffeltes Entsparen nach Einkommens- und Progressionsverlauf kann die Steuerlast in der Praxis weiter senken.", "Leicht zu vorsichtig"),
                ("Auszahlungsregeln ab 2027", "Vollständig flexible monatliche Entnahme bis zum Simulationsende.", "Im Reformkonzept sind Auszahlungsplan mindestens bis Alter 85 oder lebenslange Leibrente sowie maximal 30 Prozent Einmalentnahme vorgesehen.", "Im Modell flexibler"),
                ("Anpassung der Fördergrenzen", f"Fördergrenze steigt um {_fmt_pct(makro.dynamik_foerdergrenze_pa, 1)} pro Jahr.", "Politische Anpassungen über 30 bis 60 Jahre sind wahrscheinlich, aber nicht sicher planbar.", "Bei 0 Prozent konservativ"),
            ],
            col_widths=["22%", "26%", "34%", "18%"],
        )

    # =========================================================================
    # PRODUKT 2: FREIES ETF-DEPOT
    # =========================================================================
    elif produkt_name == "Freies ETF-Depot":
        st.markdown("### 1. Zielgruppe und optimaler Einsatzbereich")
        _render_two_col_cards(
            "Für wen geeignet?",
            [
                "<b>Selbstentscheider mit Wunsch nach maximaler Freiheit:</b> Jederzeit verfügbar ohne Bindung an Rentenalter, Anbieterregeln oder Verrentungspflichten.",
                "<b>Nicht-Förderberechtigte (z. B. Selbstständige außerhalb der gesetzlichen Rentenversicherung) und Vermögende:</b> Keine Einzahlungsobergrenzen, volle Vererbbarkeit.",
                "<b>Anleger mit hoher Kostensensibilität:</b> Null Abschluss-, Beitrags- oder Mantelgebühren; nur die reine ETF-TER.",
            ],
            "Wann besonders sinnvoll – und wann nicht?",
            [
                "<b>Sweet Spot:</b> Niedriges bis mittleres Zinsniveau (geringe Vorabpauschale), Buy-and-Hold ohne häufige Umschichtungen, hoher Sparer-Pauschbetrag (z. B. 2.000 Euro bei Verheirateten) oder geplante vorzeitige Entnahmen vor Alter 62/65.",
                "<b>Besonderer Vorteil:</b> In der Praxis über ETF-Wechsel alle 5–10 Jahre (FIFO-Steuerstundung) noch deutlich steueroptimierbar.",
                "<b>Eher nicht geeignet:</b> Wer sich selbst vor impulsivem Zugriff auf das Alterskapital schützen möchte, eine garantierte lebenslange Leibrente sucht oder staatliche Zulagen/Steuererstattungen im AV-Depot liegen lassen würde.",
            ],
        )

        st.markdown(f"### 2. Live-Sensitivität gegenüber dem Hybrid-Modell ({unit_short})")
        st.caption("Zeigt, welche Parameter den Abstand zwischen freiem ETF-Depot und dem Hybrid-Modell (Altersvorsorgedepot + ETF) am stärksten verändern.")
        render_doc_table(
            ["Parameter", "Getestete Variation", f"Auswirkung im aktuellen Szenario ({unit_short})", "Einordnung"],
            dossier_sens[produkt_name]["real" if is_real else "nominal"],
            col_widths=["20%", "22%", "28%", "30%"],
        )

        st.markdown("### 3. Tiefenanalyse Steuern: Regeln, Live-Rechenbeispiel und Optimierung")
        st.markdown("#### 3.1 Steuerliche Behandlung über den gesamten Lebenszyklus")
        render_doc_table(
            ["Phase / Thema", "Gesetzliche Regelung (Deutschland)", "Aktuelle Abbildung & Steuersätze im Modell"],
            [
                ("Beiträge (Ansparphase)", "Einzahlungen erfolgen aus versteuertem Nettoeinkommen; keine Zulagen und kein Sonderausgabenabzug.", "100 % der Sparrate (abzgl. optionaler Ordergebühr) kauft sofort ETF-Anteile bzw. Tagesgeld."),
                ("Kapital & Erträge (Ansparphase)", "Jährliche Vorabpauschale (§ 18 InvStG: 70 % × Basiszins × Jahresanfangswert, gedeckelt auf Wertzuwachs) sowie Abgeltungssteuer auf Tagesgeldzinsen.", f"Aktien-ETF erhält {_fmt_pct(steuer.teilfreistellung_depot, 0)} Teilfreistellung → effektiv {_fmt_pct(eff_etf_tax_r, 2)} Steuer; Tagesgeldzinsen {_fmt_pct(steuer.abgeltungssteuer, 3)}. Zuerst greift der Sparer-Pauschbetrag ({_fmt_eur(steuer.sparer_pauschbetrag_pa)}/Jahr)."),
                ("Umschichtung / Rebalancing", "Jeder Teilverkauf realisiert Kursgewinne nach dem FIFO-Prinzip (älteste Anteile zuerst) und löst sofort Abgeltungssteuer aus.", f"Bereits gezahlte Vorabpauschalen werden je Tranche exakt angerechnet (keine Doppelbesteuerung). Cashflow-Rebalancing ({'aktiv' if allokation.cashflow_rebalancing_etf else 'aus'}) vermeidet unnötige Verkäufe."),
                ("Renteneintritt & Abschläge", "Kein gesetzliches Mindestalter, keine Abschläge, keine Storno- oder Kündigungsgebühren.", "Volle Liquidität zu jedem Zeitpunkt – auch vor Alter 62 oder 65 ohne steuerliche Nachteile."),
                ("Auszahlung: Einmalauszahlung", "Jederzeit vollständig oder teilweise möglich; besteuert wird ausschließlich der verbleibende Gewinn oberhalb von Kaufkurs plus bereits versteuerter Vorabpauschalen.", f"Flacher Satz: effektiv {_fmt_pct(eff_etf_tax_r, 2)} auf den Gewinn – völlig unabhängig von der Höhe der Einmalentnahme (keine ESt-Progressionsspitze!)."),
                ("Auszahlung: Entnahmeplan", "Freie monatliche Anteilsverkäufe (FIFO); älteste Anteile mit dem höchsten Gewinnanteil werden zuerst verkauft, jüngere später.", f"Im Modell laufende Entnahme aus Tagesgeld & ETF entlang der Ziel-Aktienquote ({_fmt_pct(allokation.aktienquote_auszahl, 0)} in Methoden A/B); kumulierte laufende Steuern: {_fmt_eur(vap_tot)}, Verkaufssteuern: {_fmt_eur(entn_st_tot)}."),
                ("Auszahlung: Günstigerprüfung & Leibrente", "Liegt dein persönlicher ESt-Satz im Alter unter 25 %, kannst du über § 32d Abs. 6 EStG (Günstigerprüfung) den niedrigeren ESt-Satz statt der Abgeltungssteuer wählen. Eine integrierte Leibrente existiert nicht.", "Im Modell konservativ mit pauschaler Abgeltungssteuer gerechnet (bei geringer gesetzlicher Rente ist die Realität also sogar noch etwas günstiger)."),
                ("Vererbung & Schutz", "ETF-Anteile sind Sondervermögen (geschützt bei Bank-/Fondsinsolvenz); frei vererbbar nach Erbschaftsteuer-Freibeträgen.", "Kein spezieller Pfändungs-/Bürgergeldschutz; Erben übernehmen die historischen Einstandskurse (latente Steuer geht auf Erben über)."),
            ],
            col_widths=["22%", "39%", "39%"],
        )

        # Live-Rechenbeispiel 3.2 fuer Freies ETF-Depot
        entn_bsp = 10_000.0
        gew_bsp = entn_bsp * gq_etf
        stpfl_bsp = gew_bsp * (1.0 - steuer.teilfreistellung_depot)
        st_ohne_pb = stpfl_bsp * steuer.abgeltungssteuer
        st_mit_pb = max(0.0, stpfl_bsp - steuer.sparer_pauschbetrag_pa) * steuer.abgeltungssteuer
        est_guenst = berechne_eff_est_satz_alter(steuer, stpfl_bsp, False)
        guenst_satz = min(steuer.abgeltungssteuer, est_guenst) if steuer.progressiver_est_tarif else steuer.abgeltungssteuer

        st.markdown("#### 3.2 Konkretes Live-Rechenbeispiel: So rechnet das Finanzamt bei deinen Einstellungen")
        st.markdown(
            _tax_box_html(
                "Ansparphase – Jährliche Vorabpauschale (§ 18 InvStG) bei 100.000 Euro ETF-Bestand",
                f"Bei einem Basiszins von <b>{_fmt_pct(makro.basiszins_vorabpauschale_pa, 1)}</b> berechnet die Depotbank am 1. Januar den Basisertrag: "
                f"<code>100.000 € × 0,7 × {_fmt_pct(makro.basiszins_vorabpauschale_pa, 1)} = {_fmt_eur(vap100['basisertrag'])}</code> (gedeckelt auf den tatsächlichen Jahresgewinn; bei Verlustjahr = 0 Euro).<br>"
                f"Davon bleiben <b>{_fmt_pct(steuer.teilfreistellung_depot, 0)} steuerfrei</b> (Aktienfonds-Teilfreistellung) → steuerpflichtig sind <code>{_fmt_eur(vap100['nach_tfs'])}</code>. "
                f"Nach Abzug deines Sparer-Pauschbetrags (<code>{_fmt_eur(steuer.sparer_pauschbetrag_pa)}</code>) verbleiben <code>{_fmt_eur(vap100['nach_pb'])}</code> → "
                f"<b>{_fmt_eur2(vap100['steuer_mit_pb'])} Steuer pro Jahr</b> (ohne freien Pauschbetrag: {_fmt_eur2(vap100['steuer_ohne_pb'])}/Jahr). "
                f"<i>Wichtig:</i> Jede gezahlte Vorabpauschale wird beim späteren Verkauf voll vom steuerpflichtigen Gewinn abgezogen – es entsteht keine Doppelbesteuerung, sondern nur ein Zinseszins-Nachteil durch die vorgezogene Steuerzahlung.",
            ),
            unsafe_allow_html=True,
        )
        render_doc_table(
            ["Rechenschritt bei 10.000 Euro Brutto-Verkauf zu Rentenbeginn", "Ohne freien Pauschbetrag", f"Mit vollem Pauschbetrag ({_fmt_eur(steuer.sparer_pauschbetrag_pa)})"],
            [
                ("1. Brutto-Verkaufserlös (ETF-Anteile)", _fmt_eur2(entn_bsp), _fmt_eur2(entn_bsp)),
                ("2. Steuerfreie Anschaffungskosten + angerechnete Vorabpauschalen", f"{_fmt_eur2(entn_bsp - gew_bsp)} ({_fmt_pct(1.0 - gq_etf, 1)})", f"{_fmt_eur2(entn_bsp - gew_bsp)} ({_fmt_pct(1.0 - gq_etf, 1)})"),
                ("3. Verbleibender Kursgewinn (simulierter Durchschnitt zu Rentenbeginn)", f"{_fmt_eur2(gew_bsp)} ({_fmt_pct(gq_etf, 1)})", f"{_fmt_eur2(gew_bsp)} ({_fmt_pct(gq_etf, 1)})"),
                (f"4. Abzgl. Aktienfonds-Teilfreistellung ({_fmt_pct(steuer.teilfreistellung_depot, 0)})", f"-{_fmt_eur2(gew_bsp * steuer.teilfreistellung_depot)} → Basis {_fmt_eur2(stpfl_bsp)}", f"-{_fmt_eur2(gew_bsp * steuer.teilfreistellung_depot)} → nach Pauschbetrag {_fmt_eur2(max(0.0, stpfl_bsp - steuer.sparer_pauschbetrag_pa))}"),
                ("5. Abgeltungssteuer inkl. Soli (ggf. KiSt)", f"{_fmt_eur2(st_ohne_pb)} ({_fmt_pct(steuer.abgeltungssteuer, 3)})", f"{_fmt_eur2(st_mit_pb)} ({_fmt_pct(steuer.abgeltungssteuer, 3)})"),
                ("6. Netto-Auszahlung & effektive Steuerquote", f"{_fmt_eur2(entn_bsp - st_ohne_pb)} (eff. {_fmt_pct(st_ohne_pb / max(1.0, gew_bsp), 2)} auf Gewinn / {_fmt_pct(st_ohne_pb / entn_bsp, 1)} auf Verkauf)", f"{_fmt_eur2(entn_bsp - st_mit_pb)} (eff. {_fmt_pct(st_mit_pb / entn_bsp, 1)} auf Verkauf)"),
            ],
            col_widths=["38%", "31%", "31%"],
        )
        render_doc_table(
            ["Auszahlungsweg (Freies ETF-Depot)", "Steuermechanik", "Effektive Steuer bei deinen Daten", "Praxis-Bewertung"],
            [
                ("100 % Einmalauszahlung", "Flache Abgeltungssteuer auf den gesamten noch unversteuerten Gewinn (nach TFS & Pauschbetrag).", f"Maximal {_fmt_pct(eff_etf_tax_r, 2)} auf den Gewinn – keinerlei Progressionseffekt!", "Großer Vorteil gegenüber Schicht-1/AV-Modellen bei großen Einmalausgaben (z. B. Immobilienkauf, Schenkung)."),
                ("Monatlicher Entnahmeplan (FIFO)", "Älteste Anteile mit höchstem Gewinn werden zuerst verkauft; spätere Entnahmen treffen jüngere Anteile mit geringerer Steuerlast.", f"Im Durchschnitt zu Rentenbeginn ca. {_fmt_pct(st_ohne_pb / entn_bsp, 1)} auf die Brutto-Entnahme (sinkt im Zeitverlauf).", "Sehr hohe Kontrolle; bei kleinem Einkommen greift ggf. Günstigerprüfung (§ 32d Abs. 6 EStG → bis ca. " + _fmt_pct(guenst_satz * (1.0 - steuer.teilfreistellung_depot), 1) + " auf Gewinn)."),
                ("Nicht-Veranlagungsbescheinigung (NV)", "Falls Gesamteinkommen im Alter unter dem Grundfreibetrag (12.348 Euro real) liegt.", "0,00 % Steuer auf Kapitalerträge (auch oberhalb des Sparer-Pauschbetrags).", "Besonders attraktiv bei vorgezogenem Ruhestand (Privatier-Phase vor Start der gesetzlichen Rente)."),
            ],
            col_widths=["22%", "28%", "24%", "26%"],
        )

        st.markdown("#### 3.3 Steuer-Optimierungen & typische Steuerfallen")
        _render_two_col_cards(
            "Legale Steuer-Optimierungen in der Praxis",
            [
                "<b>FIFO-Umgehung (3×10-Jahres-Strategie / Teildepotübertrag):</b> Alle 5–10 Jahre einen neuen MSCI-World-ETF (andere ISIN) besparen oder älteste Anteile kostenlos auf ein Zweitdepot übertragen – so verkaufst du im Alter zuerst die jüngsten Anteile und stundest Steuern jahrelang.",
                "<b>Sparer-Pauschbetrag jedes Jahr ausschöpfen:</b> Solange die Vorabpauschale unter 1.000 Euro (Verheiratete 2.000 Euro) liegt, am Jahresende gezielt Gewinne realisieren und sofort wieder anlegen, um die steuerliche Kostenbasis anzuheben.",
                "<b>Günstigerprüfung (§ 32d Abs. 6 EStG) nutzen:</b> Im Ruhestand oder bei Sabbaticals prüfen, ob der persönliche ESt-Satz unter 25 % liegt – dann erstattet das Finanzamt die Differenz zur Abgeltungssteuer.",
            ],
            "Typische Steuerfallen vermeiden",
            [
                "<b>Großes Umschichten kurz vor Rentenbeginn auf einen Schlag:</b> Der Verkauf von 30 % oder 50 % Aktien-ETF auf einmal realisiert die ältesten, gewinnreichsten Tranchen (FIFO) und kostet dauerhaft Zinseszins – besser über Cashflow-Rebalancing steuern.",
                "<b>Vergessener Freistellungsauftrag:</b> Ohne erteilten Freistellungsauftrag zieht die Bank ab dem 1. Euro Vorabpauschale und Tagesgeldzinsen automatisch 26,375 % (bzw. inkl. KiSt bis ~28 %) ab.",
                "<b>Häufiges Hin-und-Her-Wechseln von ETFs:</b> Jeder Komplettwechsel in der Ansparphase entspricht einer sofortigen Vollversteuerung aller aufgelaufenen Kursgewinne.",
            ],
            right_accent="card-amber",
        )

        st.markdown("### 4. Detaillierte Erklärung aller Kostenparameter")
        render_doc_table(
            ["Kostenparameter", "Aktueller Wert", "Wirkungsweise & Belastung"],
            [
                ("ETF-Fondskosten (TER)", f"{_fmt_pct(kosten.ter_pa, 2)} p.a.", "Einzige unvermeidbare Produktgebühr bei modernen Direktbrokern; wird laufend im Fondskurs berücksichtigt."),
                ("Depotgebühr freies ETF-Depot", f"{_fmt_pct(kosten.etf_depotgebuehr_pa, 2)} p.a.", "Bei Neobrokern/Direktbanken in der Regel 0,00 %; bei Filialbanken teils 0,10–0,40 % p.a."),
                ("Ordergebühr (Sparplan/Kauf)", _fmt_pct(kosten.etf_ordergebuehr_quote, 2), f"Prozentualer Abzug pro Kauforder (bei kostenlosen ETF-Sparplänen 0,00 %). Kumulierte direkte Orderkosten im Szenario: {_fmt_eur(dir_k_tot)}."),
                ("Abschluss-, Verwaltungs- & Auszahlkosten", "0,00 % / 0 Euro", "Keine Abschlussprovision, keine Beitragskosten, keine Stückkosten und keine Entnahmegebühr (abgesehen von geringen Börsen-Spreads)."),
            ],
            col_widths=["24%", "16%", "60%"],
        )

        _render_dossier_verrentungs_abschnitt(produkt_name, renten_alter, rb_b, lr_str, ea_ratio, kosten, steuer, auszahlung, unit_short)

        st.markdown("### 6. Schrittweiser Ablauf: Vom ersten bis zum letzten Euro")
        _render_timeline([
            ("Monat 1 – Erster Kauf als FIFO-Tranche", f"Deine Start-Sparrate von <b>{_fmt_eur(start_budget_real)}</b> kauft (nach {_fmt_pct(kosten.etf_ordergebuehr_quote, 2)} Ordergebühr) direkt MSCI-World-Anteile zum aktuellen Kurs und wird als eigene steuerliche Kauf-Tranche gespeichert."),
            ("Jeder 1. Januar – Vorabpauschale & Freibetrag", f"Zu Jahresbeginn wird der Sparer-Pauschbetrag ({_fmt_eur(steuer.sparer_pauschbetrag_pa)}) zurückgesetzt. Übersteigt die Vorabpauschale (nach {_fmt_pct(steuer.teilfreistellung_depot, 0)} Teilfreistellung) den Freibetrag, wird die Steuer automatisch aus Tagesgeld oder minimalem Anteilsverkauf beglichen und dem Einstandskurs gutgeschrieben."),
            ("Vor Rentenbeginn – Gleitpfad & Cashflow-Rebalancing (Block-Bootstrap)", f"Aktiver Plan: {plan_txt} Neue Sparraten fließen vorrangig in den Tagesgeld-Puffer; nur darüber hinausgehende Umschichtungen verkaufen älteste ETF-Tranchen nach FIFO."),
            (f"Stichtag Rentenbeginn (Jahr {det_anspar_j}) – Verfügbares Vermögen", f"Im deterministischen Szenario stehen brutto <b>{_fmt_eur(rb_b)}</b> und sofort liquidierbar nach Steuern <b>{_fmt_eur(rb_n)}</b> zur Verfügung (durchschnittlicher unversteuerter Gewinnanteil: {_fmt_pct(gq_etf, 1)})."),
            (f"Auszahlphase (Jahr {det_anspar_j} bis {det_anspar_j + det_entn_j}) – Flexibles Entsparen", f"Monatlich werden <b>{_fmt_eur(ziel_entnahme_real)} netto (real)</b> aus Tagesgeld und FIFO-ETF-Verkäufen entnommen. Kumulierte Auszahlungen: <b>{_fmt_eur(kum_entn)}</b>, gezahlte laufende Steuern: <b>{_fmt_eur(vap_tot)}</b>, Verkaufssteuern: <b>{_fmt_eur(entn_st_tot)}</b>."),
            ("Letzter Euro & Nachlass", f"Nach {det_entn_j} Jahren verbleiben <b>{_fmt_eur(rest_n)}</b> netto ({status_txt}). Restanteile bleiben unbegrenzt im Eigentum und gehen im Todesfall vollständig an die Erben über."),
        ])

        st.markdown("### 7. Modellgrenzen und Abweichungen zur Realität")
        render_doc_table(
            ["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"],
            [
                ("Keine FIFO-Optimierung über mehrere ETFs", "Alle Käufe liegen in einem einzigen Wertpapier ohne Teildepotübertrag.", "In der Praxis lassen sich über ETF-Wechsel alle 5 bis 10 Jahre oder Teildepotüberträge jüngere, steuerärmere Tranchen zuerst verkaufen.", "Leicht zu vorsichtig für das freie Depot"),
                ("Kirchensteuer auf Kapitalerträge", f"Aktuell {_fmt_pct(steuer.abgeltungssteuer, 3)} eingestellt (im Seitenmenü anpassbar).", "Mit Kirchensteuer steigt die Abgeltungssteuer auf rund 27,82 beziehungsweise 27,99 Prozent.", "Ohne Anpassung leicht zu optimistisch"),
                ("Günstigerprüfung im Alter (§ 32d Abs. 6 EStG)", "Immer pauschaler Abgeltungssteuersatz angesetzt.", "Liegt der persönliche ESt-Satz im Alter unter 25 %, lässt sich die Kapitalertragsteuer per Steuererklärung senken.", "Bei sehr geringer Rente leicht zu vorsichtig"),
            ],
            col_widths=["22%", "26%", "34%", "18%"],
        )

    # =========================================================================
    # PRODUKT 3: ALTERSVORSORGEDEPOT KOMPLETT
    # =========================================================================
    elif produkt_name == "Altersvorsorgedepot komplett":
        st.markdown("### 1. Zielgruppe und optimaler Einsatzbereich")
        _render_two_col_cards(
            "Für wen geeignet?",
            [
                "<b>Disziplinierte Langfrist-Sparer mit Wunsch nach einer Ein-Depot-Lösung:</b> Förderung, Steuererstattung und gesamtes Alterskapital laufen gebündelt in einem steuerfreien Depot.",
                "<b>Anleger mit aktivem Umschichtungs- oder Gleitpfad-Bedarf:</b> Alle Fondswechsel und die Risiko-Reduktion vor Rentenbeginn bleiben zu 100 % steuerfrei.",
                "<b>Sparer mit hoher Erwerbs- und niedriger Ruhestands-Steuerlast:</b> Profitieren maximal von der Steuerstundung über 25 bis 45 Jahre.",
            ],
            "Wann besonders sinnvoll – und wann nicht?",
            [
                "<b>Sweet Spot:</b> Sehr niedrige AV-Depotgebühr (ideal 0,00–0,25 % p.a.), hohes Zinsniveau (hohe Vorabpauschale im freien Depot) und ein deutlicher Steuersatz-Rückgang im Alter.",
                "<b>Wichtiger Kosten-Kipppunkt:</b> Anders als im Hybrid-Modell belastet die AV-Depotgebühr hier <i>das gesamte</i> Vermögen – ab ca. 0,45–0,60 % p.a. verliert der ungeförderte Teil oft gegen das kostenlose ETF-Depot.",
                "<b>Eher nicht geeignet:</b> Wenn hohe jährliche Sparraten an gesetzliche Einzahlungsobergrenzen stoßen, vorzeitiger Kapitalzugriff geplant ist oder Anbieter teure Depotgebühren verlangen.",
            ],
        )

        st.markdown(f"### 2. Live-Sensitivität gegenüber dem freien ETF-Depot ({unit_short})")
        st.caption("Zeigt die wichtigsten Stellschrauben, an denen sich entscheidet, ob das komplette Altersvorsorgedepot das freie ETF-Depot schlägt.")
        render_doc_table(
            ["Parameter", "Getestete Variation", f"Auswirkung im aktuellen Szenario ({unit_short})", "Einordnung"],
            dossier_sens[produkt_name]["real" if is_real else "nominal"],
            col_widths=["20%", "22%", "28%", "30%"],
        )

        st.markdown("### 3. Tiefenanalyse Steuern: Regeln, Live-Rechenbeispiel und Optimierung")
        st.markdown("#### 3.1 Steuerliche Behandlung über den gesamten Lebenszyklus")
        render_doc_table(
            ["Phase / Thema", "Geförderter Topf (bis 150 Euro/Monat + Zulage)", "Ungeförderter Topf (Überzahlungen + Steuererstattung)"],
            [
                ("Beiträge (Ansparphase)", f"Sonderausgabenabzug bis zur Fördergrenze (150 Euro/Monat plus 45 Euro Zulage); Günstigerprüfung führt bei {_fmt_pct(steuer.eff_est_anspar, 1)} Grenzsteuersatz anfangs zu ca. {_fmt_eur(av_erstattung_m1 * 12)}/Jahr Steuererstattung im Monat {steuer.steuererstattung_monat}.", "Einzahlung aus versteuertem Netto (einschließlich wiederangelegter Steuererstattung); keine erneute Steuerförderung."),
                ("Kapital & Erträge (Ansparphase)", "Vollständig steuerfrei während der Ansparphase: keine Vorabpauschale, keine Abgeltungssteuer auf Dividenden oder Gewinne.", "Ebenfalls steuerfreie Thesaurierung innerhalb des Altersvorsorgedepots ohne Vorabpauschale."),
                ("Umschichtung / Rebalancing", "100 % steuerfrei – ideal für Gleitpfad-Umschichtungen in Geldmarkt-/Rentenbausteine vor Rentenbeginn.", "100 % steuerfrei – kein FIFO-Steuereffekt beim Umschichten."),
                ("Renteneintritt & förderschädliche Kündigung", "Förderunschädlicher Bezug im Reformkonzept regulär ab Mindestalter (voraussichtlich Alter 65). Vorzeitige förderschädliche Kündigung führt zur Rückforderung aller Zulagen & Steuervorteile plus Besteuerung der Erträge.", "Bei Entnahme vor Erfüllung der 12/62-Voraussetzungen entfällt die Hälfteregel (volle Ertragsbesteuerung)."),
                ("Auszahlung: Einmalauszahlung", "Im Reformkonzept voraussichtlich auf maximal 30 % begrenzt; voll einkommensteuerpflichtig (Progressionsspitze!).", "Gewinnanteil nach Hälfteregel (50 % des Gewinns zum persönlichen ESt-Satz bei 12/62-Erfüllung; Detailregelung ab 2027 noch offen)."),
                ("Auszahlung: Auszahlungsplan", f"Geplant bis mindestens Alter 85: 100 % der Auszahlung mit persönlichem ESt-Satz ({steuer_modus_kurz}, aktuell ca. {_fmt_pct(est_eff_alt_av, 1)}).", f"Im Modell nach Hälfteregel: 50 % des Gewinnanteils mit persönlichem ESt-Satz (effektiv ca. {_fmt_pct(eff_av_ungef_tax_r, 2)} auf den Gewinn; keine 15-%-Schicht-3-Teilfreistellung!)."),
                ("Auszahlung: Lebenslange Leibrente", f"Bei Verrentung (Rentenfaktor {_fmt_num(kosten.av_rentenfaktor_10k, 1)} Euro/10.000 Euro): geförderter Rententeil zu 100 % einkommensteuerpflichtig. Modell-Start-Leibrente (gesamt): {lr_str}.", f"Ungeförderter Rententeil wird bei Leibrente günstig nach Ertragsanteil (§ 22 EStG, {_fmt_pct(ea_ratio, 0)} bei Alter {renten_alter}) besteuert."),
                ("Immobilien-Entnahme (Wohnförderkonto)", "Falls § 92a EStG übernommen wird: förderunschädliche Entnahme für selbstgenutztes Wohneigentum; fiktives Wohnförderkonto (bisher 2 % p.a.) wird im Alter voll versteuert (Einmalzahlung mit 30 % Nachlass – Liquiditätsfalle beachten!).", "Ungeförderte Anteile unterliegen nicht der Wohnförderkonto-Aufzinsung, sondern nur der regulären Ertragsbesteuerung."),
                ("Vererbung & Schutz", "Sondervermögen beim Depotanbieter; Vererbung möglich (förderschädliche Auszahlung an Nicht-Hinterbliebene kann Förderrückzahlung auslösen).", "Sondervermögen; frei vererbbar (Erträge unterliegen ggf. der Einkommensteuer beim Empfänger)."),
            ],
            col_widths=["22%", "39%", "39%"],
        )

        # Live-Rechenbeispiel 3.2 fuer AV komplett
        entn_bsp = 10_000.0
        gef_teil = entn_bsp * av_gef_ant
        ungef_teil = entn_bsp - gef_teil
        ungef_gew = ungef_teil * gq_avu
        ungef_stpfl = ungef_gew * steuer.halbeinkuenfte_faktor
        st_gef = gef_teil * est_eff_alt_av
        st_ungef = ungef_stpfl * est_eff_alt_av
        st_av_tot = st_gef + st_ungef
        est_30_av = berechne_eff_est_satz_alter(steuer, max(1000.0, rb_b_real * 0.30 * (av_gef_ant + (1.0 - av_gef_ant) * gq_avu * 0.5)), False)

        st.markdown("#### 3.2 Konkretes Live-Rechenbeispiel: So rechnet das Finanzamt bei deinen Einstellungen")
        st.markdown(
            _tax_box_html(
                "Ansparphase – 0 Euro Vorabpauschale & Steuererstattung direkt im selben Depot",
                f"<b>1) Jährliche Förderung (1. Jahr):</b> Auf deinen geförderten Eigenbeitrag (<code>{_fmt_eur2(av_eigen_m1 * 12)}</code>) erhältst du "
                f"<code>{_fmt_eur2(av_zulage_m1 * 12)}</code> Grundzulage und <b>{_fmt_eur2(av_erstattung_m1 * 12)} Steuererstattung</b>, die zusammen mit "
                f"<code>{_fmt_eur2(rest_m1 * 12)}</code> Überzahlung direkt in den ungeförderten Topf fließen.<br>"
                f"<b>2) Steuerstundungs-Vorteil:</b> Auf 100.000 Euro Bestand sparst du gegenüber einem freien ETF-Depot jährlich bis zu "
                f"<b>{_fmt_eur2(vap100['steuer_ohne_pb'])} Vorabpauschale</b> (mit freiem Pauschbetrag: {_fmt_eur2(vap100['steuer_mit_pb'])}). "
                f"Achtung: Dafür wirkt die AV-Depotgebühr ({_fmt_pct(kosten.av_depotgebuehr_pa, 2)} = {_fmt_eur(100_000.0 * kosten.av_depotgebuehr_pa)}/Jahr je 100.000 Euro) auf das <i>gesamte</i> Depot!",
            ),
            unsafe_allow_html=True,
        )
        render_doc_table(
            ["Rechenschritt bei 10.000 Euro Brutto-Entnahme zu Rentenbeginn", f"Geförderter Topf ({_fmt_pct(av_gef_ant, 0)})", f"Ungeförderter Topf ({_fmt_pct(1.0 - av_gef_ant, 0)})", "AV komplett gesamt"],
            [
                ("1. Brutto-Entnahme", _fmt_eur2(gef_teil), _fmt_eur2(ungef_teil), _fmt_eur2(entn_bsp)),
                ("2. Steuerfreier Kapitalrückfluss (eigene Einzahlungen)", "0,00 Euro (100 % nachgelagert)", f"{_fmt_eur2(ungef_teil - ungef_gew)} (Gewinnanteil {_fmt_pct(gq_avu, 1)})", _fmt_eur2(ungef_teil - ungef_gew)),
                ("3. Steuerpflichtige Basis (gefördert 100 %, ungefördert 50 % Gewinn)", _fmt_eur2(gef_teil), f"{_fmt_eur2(ungef_stpfl)} (Hälfteregel 50 %)", _fmt_eur2(gef_teil + ungef_stpfl)),
                ("4. Persönlicher ESt-Satz im Alter", _fmt_pct(est_eff_alt_av, 1), _fmt_pct(est_eff_alt_av, 1), _fmt_pct(est_eff_alt_av, 1)),
                ("5. Steuerabzug an das Finanzamt", _fmt_eur2(st_gef), _fmt_eur2(st_ungef), _fmt_eur2(st_av_tot)),
                ("6. Netto-Auszahlung auf deinem Girokonto", _fmt_eur2(gef_teil - st_gef), _fmt_eur2(ungef_teil - st_ungef), f"{_fmt_eur2(entn_bsp - st_av_tot)} (effektiv {_fmt_pct(st_av_tot / entn_bsp, 1)} auf Auszahlung)"),
            ],
            col_widths=["31%", "23%", "23%", "23%"],
        )
        render_doc_table(
            ["Auszahlungsweg (AV komplett)", "Bemessungsgrundlage", "Effektiver Steuersatz (Live)", "Einordnung"],
            [
                ("30 % Einmalauszahlung zu Rentenbeginn", "Geförderter Teil 100 % + ungeförderter Gewinn 50 % in einem einzigen Steuerjahr.", f"Progressionsspitze auf ca. {_fmt_pct(est_30_av, 1)} ESt auf die steuerpflichtige Basis!", "Nur in einem Jahr ohne Arbeitseinkommen sinnvoll; sonst droht Spitzensteuersatz."),
                ("Monatlicher Auszahlungsplan (Modell)", "Gleichmäßige jährliche Besteuerung (gefördert 100 %, ungefördert 50 % Gewinn).", f"Effektiv ca. {_fmt_pct(st_av_tot / entn_bsp, 1)} auf die gesamte Auszahlung.", "Glättet die § 32a-Progression optimal über die Rentenjahre."),
                ("Lebenslange Leibrente", f"Geförderter Teil 100 % ESt; ungeförderter Teil nur Ertragsanteil ({_fmt_pct(ea_ratio, 0)} bei Alter {renten_alter}).", f"Start-Leibrente netto im Modell: {lr_str}.", "Steuerlich besonders günstig für den ungeförderten Anteil, aber abhängig vom Rentenfaktor."),
            ],
            col_widths=["22%", "28%", "24%", "26%"],
        )

        st.markdown("#### 3.3 Steuer-Optimierungen & typische Steuerfallen")
        _render_two_col_cards(
            "Legale Steuer-Optimierungen in der Praxis",
            [
                "<b>Steuersatz-Arbitrage maximieren:</b> Je größer die Differenz zwischen hohem Grenzsteuersatz im Beruf (z. B. 42 %) und moderatem ESt-Satz in der Rente (z. B. 20–28 %), desto stärker schlägt das AV-Depot das freie Depot.",
                "<b>Steuerfreies Rebalancing voll nutzen:</b> Ein Gleitpfad von 100 % auf 60–70 % Aktien vor Rentenbeginn ist hier im gesamten Bestand steuerfrei – ein massiver Vorteil gegenüber FIFO im freien Depot.",
                "<b>Anbieter-Depotgebühr strikt vergleichen:</b> Schon 0,20 % vs. 0,60 % Depotgebühr entscheiden über Zehntausende Euro nach Steuern.",
            ],
            "Typische Steuerfallen vermeiden",
            [
                "<b>Überzahlungen bei hohem Alters-Steuersatz (> 35 %):</b> Im ungeförderten Topf greift (ohne 15 % TFS) bei 42 % ESt effektiv 21,0 % Steuer auf den Gewinn – höher als 18,46 % im kostenlosen ETF-Depot!",
                "<b>Immobilien-Entnahme ohne Steuerrücklage:</b> Beim Wohnförderkonto fallen im Alter reale Einkommensteuern an, obwohl die Immobilie kein Cash auszahlt.",
                "<b>Einzahlungsobergrenzen überschreiten:</b> Gesetzliche Deckelungen (geplant z. B. 6.840 Euro/Jahr) beachten.",
            ],
            right_accent="card-amber",
        )

        st.markdown("### 4. Detaillierte Erklärung aller Kostenparameter")
        render_doc_table(
            ["Kostenparameter", "Aktueller Wert", "Wirkungsweise & Belastung"],
            [
                ("ETF-Fondskosten (TER)", f"{_fmt_pct(kosten.ter_pa, 2)} p.a.", "Laufende Fondsgebühr des MSCI-World-ETFs, täglich im Anteilspreis verrechnet."),
                ("Depotgebühr Altersvorsorgedepot", f"{_fmt_pct(kosten.av_depotgebuehr_pa, 2)} p.a.", "Laufende prozentuale Guthabengebühr auf das gesamte AV-Depot (geförderter UND ungeförderter Topf) in Anspar- und Auszahlphase."),
                ("Rentenfaktor (Leibrenten-Option)", f"{_fmt_num(kosten.av_rentenfaktor_10k, 1)} Euro / 10.000 Euro", "Umrechnungsfaktor für den informativen Leibrenten-Vergleich zu Rentenbeginn (beeinflusst nicht den flexiblen Auszahlungsplan)."),
                ("Abschluss-, Beitrags- & Stückkosten", "0,00 % / 0 Euro", "Im modellierten ETF-Altersvorsorgedepot fallen keine gezillmerten Abschlussprovisionen an (Anbieter-Preisverzeichnisse ab 2027 maßgeblich)."),
            ],
            col_widths=["24%", "16%", "60%"],
        )

        _render_dossier_verrentungs_abschnitt(produkt_name, renten_alter, rb_b, lr_str, ea_ratio, kosten, steuer, auszahlung, unit_short)

        st.markdown("### 6. Schrittweiser Ablauf: Vom ersten bis zum letzten Euro")
        _render_timeline([
            ("Monat 1 – Erster Euro in zwei steuerliche Töpfe", f"Von <b>{_fmt_eur(start_budget_real)}</b> fließen <b>{_fmt_eur2(av_eigen_m1)}</b> plus <b>{_fmt_eur2(av_zulage_m1)}</b> Zulage" + (f" (inkl. {_fmt_eur2(av_kzul_m1)} Kinderzulage)" if av_kzul_m1 > 0.01 else " (Grundzulage)") + f" in den geförderten Topf; die übrigen <b>{_fmt_eur2(rest_m1)}</b> landen im ungeförderten Topf desselben Depots."),
            (f"Jahr 1 bis {det_anspar_j} – Steuerfreies Wachstum & Erstattung", f"Im Monat {steuer.steuererstattung_monat} des Folgejahres wird die Steuererstattung (anfangs ca. <b>{_fmt_eur(av_erstattung_m1 * 12)}/Jahr</b>) direkt im ungeförderten Topf angelegt. Keine Vorabpauschale, laufend wirken TER ({_fmt_pct(kosten.ter_pa, 2)}) und AV-Depotgebühr ({_fmt_pct(kosten.av_depotgebuehr_pa, 2)})."),
            ("Vor Rentenbeginn – Steuerfreier Gleitpfad (Block-Bootstrap)", f"Aktiver Plan: {plan_txt} Die komplette Umschichtung zwischen Aktien-ETF und sicherem Baustein erfolgt ohne einen einzigen Euro Abgeltungssteuer."),
            (f"Stichtag Rentenbeginn (Jahr {det_anspar_j}) – Auszahlungsentscheidung", f"Brutto-Guthaben: <b>{_fmt_eur(rb_b)}</b> | Netto-Liquidationswert: <b>{_fmt_eur(rb_n)}</b> | Alternative Start-Leibrente netto: <b>{lr_str}</b>."),
            (f"Auszahlphase (Jahr {det_anspar_j} bis {det_anspar_j + det_entn_j}) – Auszahlungsplan", f"Monatlich werden <b>{_fmt_eur(ziel_entnahme_real)} netto (real)</b> anteilig aus beiden Töpfen entnommen (gefördert 100 % ESt, ungefördert Hälfteregel). Kumulierte Netto-Auszahlungen: <b>{_fmt_eur(kum_entn)}</b>, gezahlte Auszahlungssteuern: <b>{_fmt_eur(entn_st_tot)}</b>."),
            ("Letzter Euro & Restkapital", f"Am Simulationsende verbleibt ein Netto-Restkapital von <b>{_fmt_eur(rest_n)}</b> ({status_txt})."),
        ])

        st.markdown("### 7. Modellgrenzen und Abweichungen zur Realität")
        render_doc_table(
            ["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"],
            [
                ("Einzahlungshöchstgrenze", "Unbegrenzte Überzahlungen im Modell zugelassen.", "Im Reformkonzept sind jährliche Höchstgrenzen (zum Beispiel 6.840 Euro pro Jahr) vorgesehen.", "Bei hohen Sparraten zu optimistisch"),
                ("BMF-Anwendungsschreiben ab 2027", "Pauschale Hälfteregel für ungeförderte Auszahlpläne.", "Die endgültigen steuerlichen Verwaltungsregeln für befristete Auszahlpläne stehen noch aus.", "Rechtliche Detailunsicherheit"),
                ("Geldmarkt im Depot", "Sicherer Anteil mit Tagesgeldzins ohne Geldmarkt-TER gerechnet.", "Im Depot wird der sichere Teil typischerweise über einen Geldmarkt-ETF (ca. 0,10 Prozent Fondskosten) abgebildet.", "Geringfügig zu optimistisch"),
            ],
            col_widths=["22%", "26%", "34%", "18%"],
        )

    # =========================================================================
    # PRODUKT 4: SCHICHT 3 NETTOPOLICE
    # =========================================================================
    elif produkt_name == "Schicht 3 Nettopolice":
        st.markdown("### 1. Zielgruppe und optimaler Einsatzbereich")
        _render_two_col_cards(
            "Für wen geeignet?",
            [
                "<b>Langfristanleger (mindestens 15–20+ Jahre bis Alter 62+),</b> die Steuerstundung ohne Abschlussprovisionen suchen und bereit sind, ein einmaliges Vermittlungshonorar separat zu zahlen.",
                "<b>Strategiewechsler & Rebalancer:</b> Wer Fonds häufiger anpasst oder ein steuerfreies Ablaufmanagement nutzen will.",
                "<b>Personen mit Wunsch nach Langlebigkeitsabsicherung oder Nachlassplanung:</b> Option auf garantierte lebenslange Leibrente (Ertragsanteilsbesteuerung) und steueroptimierte Bezugsrechtsgestaltung.",
            ],
            "Wann besonders sinnvoll – und wann nicht?",
            [
                "<b>Sweet Spot:</b> Sehr schlanker Honorartarif (Gamma ca. 0,10–0,25 % p.a.), langes Halten bis mindestens Alter 62, moderater persönlicher Steuersatz im Ruhestand (z. B. 20–30 %) und höheres Zinsniveau (hohe Vorabpauschale im freien Depot).",
                "<b>Steuerliche Hürde bei 42 % im Alter:</b> Bei 42 % ESt im Alter beträgt die 12/62-Steuer 17,85 % auf den Gewinn – kaum besser als 18,46 % im kostenlosen ETF-Depot; dann müssen die Mantelgebühren minimal sein.",
                "<b>Eher nicht geeignet:</b> Bei kurzer Laufzeit (< 12 Jahre), geplanter Entnahme vor Alter 62, kleinen Sparraten (Stückkosten wie 36 Euro/Jahr fallen prozentual stark ins Gewicht) oder hohen Effektivkosten.",
            ],
        )

        st.markdown(f"### 2. Live-Sensitivität gegenüber dem freien ETF-Depot ({unit_short})")
        st.caption("Zeigt, ab welchen Kosten- und Steuerwerten die Nettopolice im Vergleich zum kostenlosen ETF-Depot gewinnt oder verliert.")
        render_doc_table(
            ["Parameter", "Getestete Variation", f"Auswirkung im aktuellen Szenario ({unit_short})", "Einordnung"],
            dossier_sens[produkt_name]["real" if is_real else "nominal"],
            col_widths=["20%", "22%", "28%", "30%"],
        )

        st.markdown("### 3. Tiefenanalyse Steuern: Regeln, Live-Rechenbeispiel und Optimierung")
        st.markdown("#### 3.1 Steuerliche Behandlung über den gesamten Lebenszyklus")
        render_doc_table(
            ["Phase / Thema", "Gesetzliche Regelung (Schicht 3, Deutschland)", "Aktuelle Abbildung & Steuersätze im Modell"],
            [
                ("Beiträge (Ansparphase)", "Aus versteuertem Nettoeinkommen; keine staatlichen Zulagen und kein Sonderausgabenabzug.", "100 % der monatlichen Sparrate fließt ohne Abschluss- oder Beitragsabzüge in den Vertrag."),
                ("Kapital & Erträge (Ansparphase)", "Steuerfreier Versicherungsmantel: keine jährliche Vorabpauschale (§ 18 InvStG gilt nicht!), keine laufende Abgeltungssteuer auf Dividenden oder Kursgewinne.", "Voller Zinseszinseffekt ohne jährlichen Steuerabfluss; es wirken nur ETF-TER, Gamma und Stückkosten."),
                ("Umschichtung / Ablaufmanagement", "Fondswechsel, jährliches Rebalancing und Ablaufmanagement sind vollständig steuerfrei.", f"Aktiver Gleitpfad ({'aktiv' if allokation.versicherung_ablaufmanagement else 'deaktiviert'}) verursacht 0 Euro Umschichtungssteuer."),
                ("Renteneintritt & 12/62-Fristverletzung", "Für die 12/62-Regel gelten zwingend: mindestens 12 Jahre Vertragslaufzeit UND Auszahlung ab vollendetem 62. Lebensjahr. Bei früherer Kündigung/Entnahme entfällt die Hälfteregel (dann Abgeltungssteuer auf 85 % des Gewinns = 22,42 % auf den Gewinn!).", "Keine Abschlusskosten-Zillmerung (hoher Rückkaufswert ab Jahr 1); bei vorzeitiger Verrentung sinkt der Rentenfaktor versicherungsmathematisch."),
                ("Auszahlung: Einmalauszahlung", "Kapitalwahlrecht ab Alter 62 und 12 Jahren: 15 % Teilfreistellung (§ 20 Abs. 1 Nr. 6 Satz 9 EStG), vom Rest 50 % zum persönlichen ESt-Satz (= exakt 42,5 % des Gewinns steuerpflichtig).", f"Bei aktuellem Ruhestands-Tarif ({steuer_modus_kurz}, ca. {_fmt_pct(est_eff_alt_s3, 1)}) greifen effektiv rund {_fmt_pct(eff_s3_gewinn_tax_r, 2)} Steuer auf den Gewinn (Achtung: 100-%-Einmalauszahlung erzeugt Progressionsspitze!)."),
                ("Auszahlung: Entnahmeplan / Teilentnahme", "Flexible Teilentnahmen ebenfalls nach der 12/62-Regel (Anbieter verlangen oft Mindestbeträge ab 500–1.000 Euro); streckt die steuerpflichtigen Gewinne über viele Jahre.", f"Im Modell monatliche Netto-Entnahme mit 12/62-Besteuerung; kumulierte Auszahlungssteuer: {_fmt_eur(entn_st_tot)}."),
                ("Auszahlung: Lebenslange Leibrente", f"Besteuerung nur auf den gesetzlichen Ertragsanteil (§ 22 EStG: bei Alter {renten_alter} exakt {_fmt_pct(ea_ratio, 0)} der gesamten Bruttorente; bei Alter 75 nur noch 11 %) mit dem persönlichen ESt-Satz.", f"Effektiv ca. {_fmt_pct(eff_lr_s3_tax_r, 2)} Steuer auf die gesamte Bruttorente! Bei Rentenfaktor {_fmt_num(kosten.s3_netto_rentenfaktor_10k, 1)} Euro/10.000 Euro ergibt sich im Modell eine Start-Leibrente von {lr_str}."),
                ("Vererbung & Schutz", "Geschützt über den gesetzlichen Sicherungsfonds (Protektor Lebensversicherungs-AG); Bezugsrecht frei festlegbar.", "Todesfallleistung aus dem Versicherungsvertrag ist vollständig einkommensteuerfrei (nur Erbschaftsteuer-Freibeträge gelten)!"),
            ],
            col_widths=["22%", "39%", "39%"],
        )

        # Live-Rechenbeispiel 3.2 fuer Schicht 3 Nettopolice
        entn_bsp = 10_000.0
        gew_s3 = entn_bsp * gq_s3
        nach_tfs_s3 = gew_s3 * (1.0 - steuer.teilfreistellung_schicht3)
        stpfl_s3 = nach_tfs_s3 * steuer.halbeinkuenfte_faktor
        st_s3_bsp = stpfl_s3 * est_eff_alt_s3
        est_einmal_s3 = berechne_eff_est_satz_alter(steuer, max(1000.0, rb_b_real * gq_s3 * (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor), False)
        eff_einmal_s3 = (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor * est_einmal_s3

        st.markdown("#### 3.2 Konkretes Live-Rechenbeispiel: So rechnet das Finanzamt bei deinen Einstellungen")
        st.markdown(
            _tax_box_html(
                "Ansparphase – 0 Euro Vorabpauschale & 12/62-Steuerformel",
                f"<b>1) Laufender Steuervorteil im Mantel:</b> Bei 100.000 Euro Vertragsguthaben sparst du gegenüber einem freien ETF-Depot jährlich "
                f"<b>{_fmt_eur2(vap100['steuer_ohne_pb'])} Vorabpauschale</b> (mit freiem Pauschbetrag: {_fmt_eur2(vap100['steuer_mit_pb'])}). "
                f"Dem stehen laufende Mantelgebühren von <code>{_fmt_pct(kosten.s3_netto_gamma_pa, 2)} Gamma + {_fmt_eur(kosten.s3_netto_stueckkosten_pa)} Stückkosten = "
                f"{_fmt_eur(100_000.0 * kosten.s3_netto_gamma_pa + kosten.s3_netto_stueckkosten_pa)}/Jahr</code> gegenüber.<br>"
                f"<b>2) 12/62-Formel (ab Alter 62 & 12 Jahre Laufzeit):</b> "
                f"<code>Steuerpflichtig = Gewinn × (1 − {_fmt_pct(steuer.teilfreistellung_schicht3, 0)}) × 50 % = 42,5 % × Gewinn</code> → "
                f"bei deinem aktuellen Alters-ESt-Satz ({_fmt_pct(est_eff_alt_s3, 1)}) ergibt das effektiv <b>{_fmt_pct(eff_s3_gewinn_tax_r, 2)} Steuer auf den Gewinn</b> "
                f"(zum Vergleich: freies ETF-Depot {_fmt_pct(eff_etf_tax_r, 2)} auf den Gewinn).",
            ),
            unsafe_allow_html=True,
        )
        render_doc_table(
            ["Rechenschritt bei 10.000 Euro Brutto-Entnahme zu Rentenbeginn", "Nettopolice (12/62-Regel)", "Vergleich: Vorzeitige Kündigung (< 62 J.)"],
            [
                ("1. Brutto-Entnahme aus Vertragsguthaben", _fmt_eur2(entn_bsp), _fmt_eur2(entn_bsp)),
                ("2. Steuerfreie Rückzahlung der Brutto-Beiträge", f"{_fmt_eur2(entn_bsp - gew_s3)} ({_fmt_pct(1.0 - gq_s3, 1)})", f"{_fmt_eur2(entn_bsp - gew_s3)} ({_fmt_pct(1.0 - gq_s3, 1)})"),
                ("3. Anteiliger Gewinn (simuliert zu Rentenbeginn)", f"{_fmt_eur2(gew_s3)} ({_fmt_pct(gq_s3, 1)})", f"{_fmt_eur2(gew_s3)} ({_fmt_pct(gq_s3, 1)})"),
                (f"4. Nach {_fmt_pct(steuer.teilfreistellung_schicht3, 0)} Teilfreistellung (Aktienfonds)", _fmt_eur2(nach_tfs_s3), _fmt_eur2(nach_tfs_s3)),
                ("5. Steuerpflichtige Basis", f"{_fmt_eur2(stpfl_s3)} (Hälfteregel 50 %)", f"{_fmt_eur2(nach_tfs_s3)} (keine Hälfteregel!)"),
                ("6. Anzuwendender Steuersatz", f"{_fmt_pct(est_eff_alt_s3, 1)} persönlicher ESt-Satz", f"{_fmt_pct(steuer.abgeltungssteuer, 3)} Abgeltungssteuer"),
                ("7. Steuerabzug & Netto-Auszahlung", f"Steuer {_fmt_eur2(st_s3_bsp)} → Netto {_fmt_eur2(entn_bsp - st_s3_bsp)} (eff. {_fmt_pct(st_s3_bsp / entn_bsp, 1)} auf Auszahlung)", f"Steuer {_fmt_eur2(nach_tfs_s3 * steuer.abgeltungssteuer)} → Netto {_fmt_eur2(entn_bsp - nach_tfs_s3 * steuer.abgeltungssteuer)}"),
            ],
            col_widths=["36%", "32%", "32%"],
        )
        render_doc_table(
            ["Auszahlungsweg (Schicht 3 Nettopolice)", "Steuerliche Bemessungsgrundlage", "Effektiver Steuersatz (Live)", "Einordnung"],
            [
                ("100 % Einmalauszahlung ab 62/12", "42,5 % des gesamten Vertragsgewinns in einem einzigen Steuerjahr.", f"Progressionsspitze auf ca. {_fmt_pct(est_einmal_s3, 1)} ESt → effektiv {_fmt_pct(eff_einmal_s3, 2)} auf den Gewinn!", "Meist deutlich ungünstiger als gestaffelte Teilentnahmen über mehrere Kalenderjahre."),
                ("Monatlicher Entnahmeplan / Teilentnahme", "42,5 % des anteiligen Gewinns je Auszahlung (Hälfteregel).", f"Effektiv {_fmt_pct(eff_s3_gewinn_tax_r, 2)} auf den Gewinn bzw. {_fmt_pct(st_s3_bsp / entn_bsp, 1)} auf die Gesamtauszahlung.", "Ideal zur Nutzung niedriger Progressionsstufen bei weiterlaufender ETF-Rendite."),
                (f"Lebenslange Leibrente ab Alter {renten_alter}", f"Nur gesetzlicher Ertragsanteil (§ 22 EStG): {_fmt_pct(ea_ratio, 0)} der Bruttorente.", f"Effektiv nur {_fmt_pct(eff_lr_s3_tax_r, 2)} auf die gesamte Bruttorente! Start-Leibrente: {lr_str}.", "Steuerlich unschlagbar – wirtschaftlich aber nur sinnvoll, wenn der Rentenfaktor stimmt."),
            ],
            col_widths=["22%", "26%", "26%", "26%"],
        )

        st.markdown("#### 3.3 Steuer-Optimierungen & typische Steuerfallen")
        _render_two_col_cards(
            "Legale Steuer-Optimierungen in der Praxis",
            [
                "<b>Stückelung statt Komplett-Auszahlung:</b> Kapitalwahlrecht über 5–15 Kalenderjahre per Teilentnahmen strecken, um im günstigen Bereich der § 32a-Progression zu bleiben statt in den 42-%-Spitzensteuersatz zu springen.",
                "<b>Kombi-Strategie (Entnahmeplan → späte Verrentung):</b> Erst ab Alter 62 flexibel nach 12/62-Regel entsparen und erst mit 75 Jahren (Ertragsanteil sinkt auf nur <b>11 %</b>!) den Rest verrenten.",
                "<b>Nachlass-Hebel (Todesfallleistung):</b> Im Todesfall vor Verrentung wird die Leistung einkommensteuerfrei ausgezahlt – selbst hohe aufgelaufene Kursgewinne bleiben ESt-frei (nur Erbschaftsteuer beachten).",
            ],
            "Typische Steuerfallen vermeiden",
            [
                "<b>12/62-Frist knapp verfehlen:</b> Wer mit 61 Jahren und 11 Monaten oder nach 11 Jahren Laufzeit kündigt, verliert die Hälfteregel komplett und zahlt 22,42 % statt ca. 10–15 % auf den Gewinn.",
                "<b>Zu hohe Mantelgebühren bei 42 % Alters-ESt:</b> Liegt dein Steuersatz im Alter bei 42 %, beträgt der Gewinnsteuer-Vorteil gegenüber einem freien ETF-Depot nur 0,61 Prozentpunkte (17,85 % vs. 18,46 %) – teure Nettopolicen lohnen sich dann nicht.",
                "<b>Sparer-Pauschbetrag verfällt bei 12/62:</b> Nach dem Halbeinkünfteverfahren besteuert das Finanzamt über die Einkommensteuererklärung – der 1.000-Euro-Sparer-Pauschbetrag ist darauf nicht anwendbar!",
            ],
            right_accent="card-amber",
        )

        st.markdown("### 4. Detaillierte Erklärung aller Kostenparameter")
        render_doc_table(
            ["Kostenparameter", "Aktueller Wert", "Wirkungsweise & Belastung"],
            [
                ("ETF-Fondskosten (TER)", f"{_fmt_pct(kosten.ter_pa, 2)} p.a.", "Laufende Fondsgebühr innerhalb des Versicherungsmantels."),
                ("Laufende Guthabenkosten (Gamma)", f"{_fmt_pct(kosten.s3_netto_gamma_pa, 2)} p.a.", "Prozentuale Verwaltungskosten des Versicherers auf das Vertragsguthaben; größter laufender Kostenfaktor einer Nettopolice."),
                ("Jährliche Stückkosten", f"{_fmt_eur(kosten.s3_netto_stueckkosten_pa)}/Jahr", f"Fixe Vertragsverwaltungsgebühr pro Jahr (wird anteilig aus dem Guthaben entnommen). Kumulierte direkte Stückkosten im Szenario: {_fmt_eur(dir_k_tot)}."),
                ("Rentenfaktor je 10.000 Euro", f"{_fmt_num(kosten.s3_netto_rentenfaktor_10k, 1)} Euro", "Monatliche Bruttorente je 10.000 Euro Guthaben bei Wahl der lebenslangen Leibrente (oft höher als bei Bruttopolicen)."),
                ("Abschluss- & Beitragskosten (Alpha/Beta)", "0,00 %", "Entfallen im Nettotarif vollständig; in der Praxis fällt stattdessen ein einmaliges Vermittlungshonorar (ca. 150–1.500 Euro, separat) an."),
            ],
            col_widths=["24%", "16%", "60%"],
        )

        _render_dossier_verrentungs_abschnitt(produkt_name, renten_alter, rb_b, lr_str, ea_ratio, kosten, steuer, auszahlung, unit_short)

        st.markdown("### 6. Schrittweiser Ablauf: Vom ersten bis zum letzten Euro")
        _render_timeline([
            ("Monat 1 – Erster Euro ohne Provisionsabzug", f"Deine gesamte Start-Sparrate von <b>{_fmt_eur(start_budget_real)}</b> fließt ohne Alpha- oder Beta-Abzug zu 100 % in deinen ETF innerhalb der Nettopolice."),
            (f"Jahr 1 bis {det_anspar_j} – Steuerfreie Thesaurierung", f"Am 1. Januar werden die fixen Stückkosten (<b>{_fmt_eur(kosten.s3_netto_stueckkosten_pa)}</b>) entnommen; laufend wirken TER ({_fmt_pct(kosten.ter_pa, 2)}) und Gamma ({_fmt_pct(kosten.s3_netto_gamma_pa, 2)}). Keine Vorabpauschale."),
            ("Vor Rentenbeginn – Steuerfreies Ablaufmanagement (Block-Bootstrap)", f"Aktiver Plan: {plan_txt} Die schrittweise Umschichtung in risikoärmere Bausteine erfolgt vollständig steuerfrei."),
            (f"Stichtag Rentenbeginn (Jahr {det_anspar_j}) – Wahlrecht", f"Vertragsguthaben brutto: <b>{_fmt_eur(rb_b)}</b> (Gewinnanteil: {_fmt_pct(gq_s3, 1)}) | Netto bei Kapitalabfindung (12/62): <b>{_fmt_eur(rb_n)}</b> | Alternative lebenslange Netto-Leibrente (Ertragsanteil {_fmt_pct(ea_ratio, 0)}): <b>{lr_str}</b>."),
            (f"Auszahlphase (Jahr {det_anspar_j} bis {det_anspar_j + det_entn_j}) – Entnahmeplan", f"Jeden Monat werden <b>{_fmt_eur(ziel_entnahme_real)} netto (real)</b> entnommen. Auf den anteiligen Gewinn greifen nach 15 % Teilfreistellung und Hälfteregel aktuell effektiv ca. <b>{_fmt_pct(eff_s3_gewinn_tax_r, 2)}</b>. Kumulierte Auszahlungen: <b>{_fmt_eur(kum_entn)}</b>, Auszahlungssteuern: <b>{_fmt_eur(entn_st_tot)}</b>."),
            ("Letzter Euro & Nachlass", f"Nach {det_entn_j} Jahren verbleibt ein Netto-Restvermögen von <b>{_fmt_eur(rest_n)}</b> ({status_txt}). Bei Wahl der Leibrente läuft die Rente stattdessen lebenslang weiter."),
        ])

        st.markdown("### 7. Modellgrenzen und Abweichungen zur Realität")
        render_doc_table(
            ["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"],
            [
                ("Einmaliges Vermittlungshonorar", "Nicht vom Startkapital abgezogen.", "In der Praxis fällt für die Vermittlung meist ein einmaliges Honorar (rund 150 bis 1.500 Euro) an.", "Leicht zu optimistisch"),
                ("Mindestentnahmen und Restguthaben", "Auf den Euro genau flexibel modelliert.", "Versicherer verlangen bei Teilentnahmen oft Mindestbeträge (500 bis 1.000 Euro) oder ein Mindestrestguthaben.", "Im Modell flexibler"),
                ("Teilfreistellung bei hohem Geldmarkt-Anteil", "15 Prozent pauschal auf das gesamte Vertragsguthaben.", "Bei sehr geringer Aktienquote gelten für reine Geldmarkt- oder Sicherungsvermögen teils abweichende steuerliche Einordnungen.", "Bei geringer Aktienquote leicht zu optimistisch"),
            ],
            col_widths=["22%", "26%", "34%", "18%"],
        )

    # =========================================================================
    # PRODUKT 5: HARF22 BRUTTOPOLICE (HDI CLEVERINVEST PRIVATRENTE)
    # =========================================================================
    else:
        ter_h_eff = kosten.s3_brutto_ter_pa if kosten.s3_brutto_ter_override_aktiv else kosten.ter_pa
        init_sum_det = start_budget_real * det_anspar_j * 12
        alpha_m1_det = (
            (init_sum_det * kosten.s3_brutto_alpha_quote) / min(kosten.s3_brutto_alpha_monate, det_anspar_j * 12)
            if kosten.s3_brutto_alpha_monate > 0 else 0.0
        )
        beta_m1_det = start_budget_real * kosten.s3_brutto_beta_quote
        netto_in_m1_det = max(0.0, start_budget_real - beta_m1_det - alpha_m1_det)

        st.markdown("### 1. Zielgruppe und optimaler Einsatzbereich")
        _render_two_col_cards(
            "Für wen geeignet?",
            [
                "<b>Kunden mit intensivem persönlichem Beratungsbedarf,</b> die eine provisionsfinanzierte Betreuung bevorzugen und kein separates Honorar zahlen wollen.",
                "<b>Anleger mit Wunsch nach Zusatzbausteinen im Paket:</b> Z. B. kombinierbare BU-Beitragsbefreiung ohne Gesundheitsprüfung nach 3 Jahren Wartezeit (CleverInvest GOLD) und garantierter Rentenfaktor auch auf künftige Erhöhungen.",
                "<b>Bestandskunden (Prüfung Fortführung vs. Beitragsfreistellung):</b> Wenn die Abschlusskosten der ersten 5 Jahre bereits bezahlt sind, fallen künftig nur noch die laufenden Kosten an.",
            ],
            "Wann besonders sinnvoll – und wann nicht?",
            [
                "<b>Wann am ehesten tragfähig:</b> Sehr lange Haltedauer (35+ Jahre), Auswahl ultragünstiger ETFs im Mantel (z. B. Amundi Prime Global mit 0,04 % TER statt teurer aktiver Fonds), Verzicht auf teure Sonderzuzahlungen (6 % Kosten) und bewusste Nutzung der Steuerfreiheit bei Umschichtungen.",
                "<b>Warum sie im Vergleich meist zurückliegt:</b> Die Kombination aus 2,50 % Abschlusskosten (auch auf Dynamiken), ca. 11 % laufenden Beitragskosten, 0,156 % Guthabenkosten und 1,50 % Rentenbezugskosten frisst den steuerlichen Mantel-Vorteil fast immer auf.",
                "<b>Eher nicht geeignet:</b> Für kostenbewusste Selbstentscheider (freies ETF-Depot, Hybrid-AV-Depot oder Nettopolice liefern bei identischem ETF deutlich mehr Endvermögen) sowie bei unsicherer Durchhaltefähigkeit in den ersten 5–10 Jahren.",
            ],
            right_accent="card-amber",
        )

        st.markdown(f"### 2. Live-Sensitivität gegenüber dem freien ETF-Depot ({unit_short})")
        st.caption("Zeigt, welche einzelnen Kostenblöcke der HARF22 den Rückstand zum freien ETF-Depot am stärksten treiben.")
        render_doc_table(
            ["Parameter", "Getestete Variation", f"Auswirkung im aktuellen Szenario ({unit_short})", "Einordnung"],
            dossier_sens[produkt_name]["real" if is_real else "nominal"],
            col_widths=["20%", "22%", "28%", "30%"],
        )

        st.markdown("### 3. Tiefenanalyse Steuern: Regeln, Live-Rechenbeispiel und Optimierung")
        st.markdown("#### 3.1 Steuerliche Behandlung über den gesamten Lebenszyklus")
        render_doc_table(
            ["Phase / Thema", "Regelung laut Gesetz & HDI-Bedingungen (HARF22)", "Aktuelle Abbildung & Steuersätze im Modell"],
            [
                ("Beiträge (Ansparphase)", "Aus versteuertem Nettoeinkommen (Schicht 3); keine Zulagen, kein Sonderausgabenabzug. Steuerlicher Lichtblick: Als Anschaffungskosten zählen die vollen gezahlten Bruttobeiträge (inkl. Alpha/Beta), nicht nur der reduzierte Sparanteil.", f"Von deiner Start-Sparrate ({_fmt_eur(start_budget_real)}) gehen anfangs direkt {_fmt_eur2(beta_m1_det)} Beta + {_fmt_eur2(alpha_m1_det)} Alpha ab → {_fmt_eur2(netto_in_m1_det)} werden investiert."),
                ("Kapital & Erträge (Ansparphase)", "Steuerfreier Versicherungsmantel: keine Vorabpauschale, keine laufende Abgeltungssteuer auf Ausschüttungen oder Kursgewinne.", f"Keine laufenden Steuern; es wirken TER ({_fmt_pct(ter_h_eff, 2)}) und Gamma ({_fmt_pct(kosten.s3_brutto_gamma_pa, 3)} p.a. bis Rentenbeginn)."),
                ("Umschichtung / Ablaufmanagement", "Bis zu 24 Fondswechsel/Jahr, jährliches Rebalancing und Ablaufmanagement (ab 5 Jahre vor Rentenbeginn) sind bei HDI kostenlos und steuerfrei.", f"Aktiver Gleitpfad ({'aktiv' if allokation.versicherung_ablaufmanagement else 'aus'}) läuft ohne Zwischenbesteuerung."),
                ("Renteneintritt, Abschläge & Kündigung", "12/62-Steuerprivileg erst ab Alter 62 & 12 Jahren Laufzeit. Vorzeitige Kündigung vor Ablaufphase kostet 98 Euro Stornoabzug (danach 0 Euro) und verliert die Hälfteregel (dann Abgeltungssteuer auf 85 % Gewinn = 22,42 %). Vorverlegung des Rentenbeginns senkt den garantierten Rentenfaktor (z. B. von 21,00 auf 18,51 Euro bei Alter 62).", "Modell hält Vertrag bis Rentenbeginn durch (Storno-Verluste bei Frühkündigung sind nicht im Ergebnis enthalten)."),
                ("Auszahlung: Einmalauszahlung", "Kapitalwahlrecht zu Rentenbeginn (auch als steuerliche Übertragung ganzer Fondsanteile ab 1.000 Euro auf ein Depot); nach 12/62-Regel sind 42,5 % des Gewinns (nach 15 % TFS) einkommensteuerpflichtig.", f"Bei aktuellem Alters-Tarif ({steuer_modus_kurz}, ca. {_fmt_pct(est_eff_alt_s3, 1)}) effektiv rund {_fmt_pct(eff_s3_gewinn_tax_r, 2)} auf den Gewinn oberhalb der eingezahlten Bruttobeiträge."),
                ("Auszahlung: Entnahmeplan", "Vor Rentenbeginn ab 300 Euro/Monat (Restguthaben min. 1.000 Euro, ab Alter 62 kostenfrei); im flexiblen Rentenbezug Teilentnahmen ab 500 Euro. Besteuerung nach 12/62-Regel.", f"Im Modell monatliche Entnahme inklusive {_fmt_pct(kosten.s3_brutto_auszahlkosten_quote, 2)} Auszahlungskosten und 12/62-Steuer (kumulierte Auszahlungssteuer: {_fmt_eur(entn_st_tot)})."),
                ("Auszahlung: Leibrente vs. fondsgeb. Bezug", f"Klassische/rein flexible Leibrente (100 % Sicherungsvermögen): Ertragsanteil (§ 22 EStG, {_fmt_pct(ea_ratio, 0)} bei Alter {renten_alter}), garantierter Rentenfaktor 21,00 Euro/10.000 Euro (inkl. 15 % Sicherheitsabschlag). WICHTIGER SONDERFALL flexibler fondsgebundener Rentenbezug (50 % Fonds im HDI-Musterangebot): garantierter Faktor halbiert sich auf 10,50 Euro UND solange Fondsvermögen besteht, greift die 12/62-Regel statt des Ertragsanteils!", f"Modell-Start-Leibrente bei Rentenfaktor {_fmt_num(kosten.s3_brutto_rentenfaktor_10k, 1)} Euro (Ertragsanteil {_fmt_pct(ea_ratio, 0)} → effektiv {_fmt_pct(eff_lr_s3_tax_r, 2)} auf Bruttorente): {lr_str}."),
                ("Vererbung & Schutz", "Gesetzlicher Sicherungsfonds (Protektor Lebensversicherungs-AG). Todesfall vor Rentenbeginn: Maximum aus Fondsguthaben und gezahlten Beiträgen; nach Rentenbeginn (flexibel): verfügbares Guthaben.", "Todesfallleistung ist einkommensteuerfrei (nur Erbschaftsteuer-Freibeträge gelten); bei klassischem Rentenbezug Leistung nur innerhalb der Rentengarantiezeit."),
            ],
            col_widths=["22%", "39%", "39%"],
        )

        # Live-Rechenbeispiel 3.2 fuer HARF22
        entn_bsp = 10_000.0
        ausz_geb_bsp = entn_bsp * kosten.s3_brutto_auszahlkosten_quote
        brutto_nach_geb = entn_bsp - ausz_geb_bsp
        gew_h = brutto_nach_geb * gq_s3
        nach_tfs_h = gew_h * (1.0 - steuer.teilfreistellung_schicht3)
        stpfl_h = nach_tfs_h * steuer.halbeinkuenfte_faktor
        st_h_bsp = stpfl_h * est_eff_alt_s3
        netto_h_bsp = brutto_nach_geb - st_h_bsp
        est_einmal_h = berechne_eff_est_satz_alter(steuer, max(1000.0, rb_b_real * gq_s3 * (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor), False)
        eff_einmal_h = (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor * est_einmal_h

        st.markdown("#### 3.2 Konkretes Live-Rechenbeispiel: So rechnet das Finanzamt bei deinen Einstellungen")
        st.markdown(
            _tax_box_html(
                "Warum der 12/62-Steuervorteil bei der HARF22 die Vertragskosten meist nicht ausgleicht",
                f"<b>1) Steuerersparnis in der Ansparphase:</b> Genau wie eine Nettopolice spart die HARF22 auf 100.000 Euro Bestand jährlich "
                f"<b>{_fmt_eur2(vap100['steuer_ohne_pb'])} Vorabpauschale</b> (mit freiem Pauschbetrag: {_fmt_eur2(vap100['steuer_mit_pb'])}).<br>"
                f"<b>2) Gegenrechnung Ansparkosten (1. Jahr bei {_fmt_eur(start_budget_real)}/Monat):</b> Direkt von deinen {_fmt_eur(start_budget_real * 12)} Jahresbeiträgen "
                f"gehen <code>{_fmt_eur2(beta_m1_det * 12)}</code> Beta ({_fmt_pct(kosten.s3_brutto_beta_quote, 2)}) + <code>{_fmt_eur2(alpha_m1_det * 12)}</code> Alpha ab = "
                f"<b>{_fmt_eur2((beta_m1_det + alpha_m1_det) * 12)} sofortiger Kostenabzug</b> im ersten Jahr (nur {_fmt_pct(netto_in_m1_det / max(1.0, start_budget_real), 1)} deines Geldes werden anfangs investiert!).<br>"
                f"<b>3) Besonderheit bei der steuerlichen Kostenbasis:</b> Da die vollen Bruttobeiträge (inkl. abgezogener Alpha-/Beta-Kosten) als steuerliche Anschaffungskosten zählen, "
                f"ist der <i>steuerpflichtige Gewinnanteil</i> bei der HARF22 etwas niedriger ({_fmt_pct(gq_s3, 1)}) – dieser kleine Steuereffekt kompensiert den verlorenen Zinseszins aber bei weitem nicht.",
            ),
            unsafe_allow_html=True,
        )
        render_doc_table(
            ["Rechenschritt bei 10.000 Euro Brutto-Entnahme zu Rentenbeginn", "HARF22 Entnahmeplan (12/62-Regel)", f"HARF22 Klass. Leibrente (Ertragsanteil {_fmt_pct(ea_ratio, 0)})"],
            [
                ("1. Brutto-Abgang aus Vertragsguthaben / Bruttorente", _fmt_eur2(entn_bsp), _fmt_eur2(entn_bsp)),
                (f"2. Abzgl. Kosten ab Rentenbeginn ({_fmt_pct(kosten.s3_brutto_auszahlkosten_quote, 2)})", f"-{_fmt_eur2(ausz_geb_bsp)} → {_fmt_eur2(brutto_nach_geb)}", "Bereits im garantierten Rentenfaktor (21,00 €) einkalkuliert"),
                ("3. Steuerfreie Beitrags-Rückzahlung / Kapitalanteil", f"{_fmt_eur2(brutto_nach_geb - gew_h)} ({_fmt_pct(1.0 - gq_s3, 1)})", f"{_fmt_eur2(entn_bsp * (1.0 - ea_ratio))} ({_fmt_pct(1.0 - ea_ratio, 0)} steuerfrei)"),
                ("4. Steuerpflichtige Bemessungsgrundlage", f"{_fmt_eur2(stpfl_h)} (42,5 % vom Gewinn {_fmt_eur2(gew_h)})", f"{_fmt_eur2(entn_bsp * ea_ratio)} (Ertragsanteil {_fmt_pct(ea_ratio, 0)})"),
                ("5. Persönlicher ESt-Satz im Alter", _fmt_pct(est_eff_alt_s3, 1), _fmt_pct(est_eff_alt_s3, 1)),
                ("6. Steuerabzug an das Finanzamt", _fmt_eur2(st_h_bsp), _fmt_eur2(entn_bsp * ea_ratio * est_eff_alt_s3)),
                ("7. Netto-Auszahlung auf deinem Girokonto", f"{_fmt_eur2(netto_h_bsp)} (Steuer + Gebühr: {_fmt_pct((entn_bsp - netto_h_bsp) / entn_bsp, 1)})", f"{_fmt_eur2(entn_bsp * (1.0 - eff_lr_s3_tax_r))} (Steuer: {_fmt_pct(eff_lr_s3_tax_r, 2)} auf Bruttorente)"),
            ],
            col_widths=["34%", "33%", "33%"],
        )
        render_doc_table(
            ["Auszahlungsweg (HARF22)", "Steuerliche Regelung", "Effektiver Satz (Live)", "Wirtschaftlicher Haken / Potenzial"],
            [
                ("100 % Einmalauszahlung ab 62/12", "42,5 % des gesamten Gewinns mit persönlicher ESt im Auszahlungsjahr.", f"Progressionsspitze ~{_fmt_pct(est_einmal_h, 1)} ESt → {_fmt_pct(eff_einmal_h, 2)} auf Gewinn.", "Vermeidet das niedrige Sicherungsvermögen, löst aber hohe ESt-Progression aus."),
                ("Entnahmeplan (ab 62 kostenfrei)", "42,5 % des anteiligen Gewinns je Auszahlung (12/62-Regel).", f"Ca. {_fmt_pct(eff_s3_gewinn_tax_r, 2)} auf Gewinn / {_fmt_pct(st_h_bsp / entn_bsp, 1)} Steuer auf Auszahlung.", "Kapital bleibt im ETF investiert und voll vererbbar; beste Brücke bis zu einer späten Verrentung."),
                (f"Klassische / rein flexible Leibrente (100 % Sicherungsverm.)", f"Ertragsanteil § 22 EStG ({_fmt_pct(ea_ratio, 0)} bei Alter {renten_alter}).", f"Nur {_fmt_pct(eff_lr_s3_tax_r, 2)} auf die gesamte Bruttorente! Start-Leibrente: {lr_str}.", "Steuerlich minimal, aber Kapital verlässt den Aktienmarkt (garantierter Faktor nur 21,00 €, 0,25 % Rechnungszins)."),
                ("Flexibler fondsgebundener Rentenbezug (50 % Fonds)", "Solange Fondsvermögen besteht: 12/62-Regel! Erst nach Aufbrauch des Fonds greift der Ertragsanteil.", f"Anfangs ~{_fmt_pct(eff_s3_gewinn_tax_r, 2)} auf Gewinn (kein Ertragsanteil-Vorteil zu Beginn!).", "Garantierter Rentenfaktor halbiert sich auf 10,50 € gesamt; Rentenbezugsfonds kostet 0,47–0,62 % p.a."),
            ],
            col_widths=["22%", "26%", "24%", "28%"],
        )

        st.markdown("#### 3.3 Steuer- & Kosten-Optimierungen für Bestandskunden vs. typische Fallen")
        _render_two_col_cards(
            "Was sich bei laufender HARF22 optimieren lässt",
            [
                "<b>Günstigsten ETF im HDI-Mantel wählen:</b> Wechsel (24×/Jahr kostenlos & steuerfrei!) auf den Amundi Prime Global (0,04 % TER) statt aktiver Fonds (1,5–2,4 % TER).",
                "<b>Beitragsdynamik kritisch prüfen / ablehnen:</b> Bei HDI verlierst du trotz Widerspruch nie das Dynamik-Recht – das Ablehnen teurer Dynamiken verhindert immer neue 2,50-%-Alpha- und 11-%-Beta-Abzüge.",
                "<b>Steuer-Kombi im Alter:</b> Erst über den ab Alter 62 kostenfreien Entnahmeplan (12/62-Regel) flexibel aus dem ETF entsparen und erst spät (z. B. Alter 75 mit 11 % Ertragsanteil) einen Rest verrenten.",
            ],
            "Typische Steuer- & Kostenfallen vermeiden",
            [
                "<b>Keine Sonderzuzahlungen leisten:</b> Auf Zuzahlungen erhebt HDI 5,00 % Abschluss- plus 1,00 % Verwaltungskosten (= 6,00 % sofort weg) – im freien ETF-Depot zahlst du 0,00 %.",
                "<b>Irrglaube „Ertragsanteil im fondsgebundenen Bezug“:</b> Im voreingestellten 50-%-fondsgebundenen Rentenbezug gilt der günstige Ertragsanteil anfangs gar nicht, sondern die 12/62-Regel.",
                "<b>Vorzeitige Kündigung vor Alter 62 / 12 Jahren:</b> Kostet 98 Euro Stornoabzug, zerstört die bereits bezahlten Abschlusskosten UND verliert die 12/62-Hälfteregel (dann Beitragsfreistellung ab 1.000 Euro Guthaben prüfen!).",
            ],
            right_accent="card-amber",
        )

        st.markdown("### 4. Detaillierte Erklärung aller Kostenparameter (HDI CleverInvest HARF22)")
        render_doc_table(
            ["Kostenparameter", "Aktueller Wert", "Vertragsgrundlage & konkrete Wirkung"],
            [
                ("Abschlusskosten (Alpha)", f"{_fmt_pct(kosten.s3_brutto_alpha_quote, 2)} über {kosten.s3_brutto_alpha_monate} M.", "2,50 % der Beitragssumme (§ 4 DeckRV), gleichmäßig auf die ersten 5 Jahre verteilt. Drückt den Rückkaufswert in den Anfangsjahren massiv."),
                ("Dynamik-Abschlusskosten", "Aktiv" if kosten.s3_brutto_alpha_auf_dynamik else "Aus", "Bei jeder jährlichen Beitragsdynamik (z. B. 2–5 %) berechnet HDI erneut Abschlusskosten auf die erhöhte Restbeitragssumme (verteilt über bis zu 60 Monate)."),
                ("Laufende Beitragskosten (Beta)", _fmt_pct(kosten.s3_brutto_beta_quote, 2), "Verwaltungskosten auf jeden laufenden Beitrag (HDI Hauptversicherung: 10,99 % p.a. bzw. 126,55 Euro/Jahr bei 95,94 Euro/Monat). Größter dauerhafter Kostenblock."),
                ("Separate Stückkosten", f"{_fmt_eur(kosten.s3_brutto_stueckkosten_pa)}/Jahr", "Im HDI-Standard bereits in Beta enthalten (daher 0 Euro, um Doppelzählungen zu vermeiden); optional für Split-Modelle (z. B. 8,0 % + 36 Euro) nutzbar."),
                ("Guthabenkosten Ansparphase (Gamma)", f"{_fmt_pct(kosten.s3_brutto_gamma_pa, 3)} p.a.", "Monatlich 0,013 % des Fondsguthabens (0,13 Euro je 1.000 Euro) bis zum Rentenbeginn."),
                ("Guthabenkosten Auszahlphase", f"{_fmt_pct(kosten.s3_brutto_gamma_auszahl_pa, 3)} p.a.", "Endet bei HDI regulär mit Rentenbeginn (0,000 %); bei verschobenem Rentenbeginn im Entnahmeplan optional anpassbar."),
                ("Kosten ab Rentenbeginn (Auszahlung)", _fmt_pct(kosten.s3_brutto_auszahlkosten_quote, 2), f"HDI kalkuliert 1,50 % der laufenden Gesamt-/Mindestrente ab Rentenbeginn. Kumulierte direkte Kosten (Alpha + Beta + Stück + Auszahlung) im Szenario: {_fmt_eur(dir_k_tot)}."),
                ("ETF-Fondskosten (TER)", f"{_fmt_pct(ter_h_eff, 2)} p.a.", "Standardmäßig gleicher ETF-TER wie die anderen Strategien; per Override auf konkrete HDI-Fonds (z. B. 0,04 % Amundi Prime Global oder 0,47–0,62 % Rentenbezugsfonds) umstellbar."),
                ("Nicht-modellierte Sonderkosten", "Zuzahlung 6 % / Storno 98 Euro", "Außerplanmäßige Zuzahlungen kosten 5,00 % Abschluss- plus 1,00 % Verwaltungskosten; Kündigung vor Ablaufphase kostet 98 Euro Stornoabzug."),
            ],
            col_widths=["24%", "18%", "58%"],
        )

        _render_dossier_verrentungs_abschnitt(produkt_name, renten_alter, rb_b, lr_str, ea_ratio, kosten, steuer, auszahlung, unit_short)

        st.markdown("### 6. Schrittweiser Ablauf: Vom ersten bis zum letzten Euro")
        _render_timeline([
            ("Monat 1 – Erster Beitrag nach Zillmerung & Verwaltungskosten", f"Von <b>{_fmt_eur(start_budget_real)}</b> fließen <b>{_fmt_eur2(beta_m1_det)}</b> laufende Beitragskosten (Beta) und <b>{_fmt_eur2(alpha_m1_det)}</b> anteilige Abschlusskosten (Alpha) ab; netto arbeiten im ersten Monat <b>{_fmt_eur2(netto_in_m1_det)}</b> im ETF."),
            (f"Jahre 1 bis 5 vs. Jahre 6 bis {det_anspar_j} – Dynamik & laufendes Gamma", f"Nach {kosten.s3_brutto_alpha_monate} Monaten endet die Anfangs-Zillmerung; jede weitere Beitragsdynamik startet jedoch eine neue Alpha-Tranche ({'aktiv' if kosten.s3_brutto_alpha_auf_dynamik else 'deaktiviert'}). Durchgehend fallen {_fmt_pct(kosten.s3_brutto_beta_quote, 2)} Beta, {_fmt_pct(kosten.s3_brutto_gamma_pa, 3)} Gamma und {_fmt_pct(ter_h_eff, 2)} TER an – dafür 0 Euro Vorabpauschale."),
            ("Ab 5 Jahre vor Rentenbeginn – Ablaufmanagement (Block-Bootstrap)", f"Aktiver Plan: {plan_txt} HDI schichtet monatlich kostenlos und steuerfrei in einen sicherheitsorientierten Zielfonds um."),
            (f"Stichtag Rentenbeginn (Jahr {det_anspar_j}) – Kapitalwahlrecht oder Verrentung", f"Fondsguthaben brutto: <b>{_fmt_eur(rb_b)}</b> (Gewinnanteil: {_fmt_pct(gq_s3, 1)}) | Netto bei Kapitalabfindung (12/62): <b>{_fmt_eur(rb_n)}</b> | Garantierte Start-Leibrente (Faktor {_fmt_num(kosten.s3_brutto_rentenfaktor_10k, 1)} Euro, Ertragsanteil {_fmt_pct(ea_ratio, 0)}): <b>{lr_str}</b>."),
            (f"Auszahlphase (Jahr {det_anspar_j} bis {det_anspar_j + det_entn_j}) – Laufender Bezug", f"Im Entnahmemodell werden monatlich <b>{_fmt_eur(ziel_entnahme_real)} netto (real)</b> ausgezahlt; pro Auszahlung wirken {_fmt_pct(kosten.s3_brutto_auszahlkosten_quote, 2)} Rentenkosten sowie die 12/62-Gewinnsteuer (ca. {_fmt_pct(eff_s3_gewinn_tax_r, 2)}). Kumulierte Netto-Auszahlungen: <b>{_fmt_eur(kum_entn)}</b>, Auszahlungssteuern: <b>{_fmt_eur(entn_st_tot)}</b>."),
            ("Letzter Euro & Todesfall", f"Am Ende der {det_entn_j} Jahre verbleiben <b>{_fmt_eur(rest_n)}</b> netto ({status_txt}). Bei Wahl der lebenslangen Leibrente übernimmt ab Aufbrauch des verfügbaren Guthabens die Langlebigkeitsreserve – im Todesfall entfällt dann allerdings ein Restguthaben."),
        ])

        st.markdown("### 7. Modellgrenzen und Abweichungen zur Realität")
        render_doc_table(
            ["Aspekt", "Abbildung im Modell", "Realität laut HDI-Vertragsunterlagen (HARF22)", "Verzerrungsrichtung"],
            [
                ("Vorzeitige Kündigung und Stornoabzug", "Vertrag wird durchgehend bis Rentenbeginn gehalten.", "Bei Kündigung vor der Ablaufphase (Alter 62 und 12 Jahre Laufzeit) zieht HDI zusätzlich einen Stornoabzug von 98 Euro ab; danach 0 Euro.", "Storno-Risiko nicht abgebildet"),
                ("Sonderzuzahlungen", "Nur laufende monatliche Sparraten inklusive Dynamik modelliert.", "Auf außerplanmäßige Zuzahlungen bis Rentenbeginn erhebt HDI 5,00 Prozent Abschluss- plus 1,00 Prozent Verwaltungskosten.", "Nur bei Zuzahlungen relevant"),
                ("Optionale BUZ-Beitragsbefreiung", "Ausgeklammert, um reine Altersvorsorge fair zu vergleichen.", "Im HDI-Musterangebot war eine BU-Beitragsbefreiung (5,42 Euro/Monat) eingeschlossen, deren Beiträge und Kosten separat kalkuliert werden.", "Bewusst separiert"),
                ("Flexibler fondsgebundener Rentenbezug", "Entnahmeplan mit 12/62-Besteuerung; Leibrente mit eingestelltem Rentenfaktor.", "Bei 50 % Anlage im Rentenbezugsfonds (0,47–0,62 % Fondskosten) halbiert sich der garantierte Rentenfaktor auf 10,50 Euro; solange Fondsvermögen besteht, greift die 12/62-Regel statt des Ertragsanteils.", "Konfigurierbar über Rentenfaktor & Gamma"),
            ],
            col_widths=["22%", "26%", "34%", "18%"],
        )


# =============================================================================
# 8. HAUPTANWENDUNG
# =============================================================================

def main() -> None:
    st.set_page_config(
        page_title="Altersvorsorge-Analyse-Suite",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

    # --- SIDEBAR: 3 KLARE BEREICHE (PERSONENBEZOGEN · AUSZAHLUNG · DEZENTE EXPERTEN) ---
    st.sidebar.markdown("### Simulationsparameter")
    st.sidebar.markdown(
        '<div class="sidebar-caption">Personenbezogen &amp; Auszahlung sofort bereit · Experten dezent ausblendbar · ? für Details</div>',
        unsafe_allow_html=True,
    )

    update_mode = st.sidebar.radio(
        "Aktualisierung bei Seitenleisten-Änderungen",
        ["Automatisch (sofort)", "Manuell (per Button)"],
        horizontal=True,
        key="sb_update_mode",
        help=(
            "Automatisch: Jede Änderung in der Seitenleiste berechnet sofort alle Grafiken und Tabellen neu. "
            "Manuell: Du kannst mehrere Parameter nacheinander anpassen, ohne dass dazwischen neu gerechnet wird, "
            "und erst per Klick auf 'Änderungen übernehmen & neu berechnen' aktualisieren."
        ),
    )
    sb_apply_slot = st.sidebar.empty()

    # =========================================================================
    # GRUPPE 1: PERSONENBEZOGENE PARAMETER
    # =========================================================================
    st.sidebar.markdown('<div class="sb-group-title">Personenbezogene Parameter</div>', unsafe_allow_html=True)

    with st.sidebar.expander("1. Schnellstart: Sparrate, Rente, Alter & Kinder", expanded=True):
        start_budget_real = _slider_mit_eingabe(
            "Monatliche Sparrate heute (real, Euro)", 25, 15000, 500, 25, key="sb_start_budget",
            exact_step=1, unit="Euro",
            help_text=(
                "Monatlicher Netto-Eigenaufwand im ersten Monat in heutiger Kaufkraft (Startwert: 500 Euro ≈ ca. 15 % Sparquote für einen 26-jährigen Ingenieur zum Berufseinstieg). "
                "Im Hybrid- und Altersvorsorgedepot werden davon bis zu 150 Euro/Monat vorrangig für die staatliche Förderung genutzt."
            ),
        )
        ziel_entnahme_real = _slider_mit_eingabe(
            "Ziel-Netto-Rente heute (real, Euro)", 100, 25000, 2000, 100, key="sb_ziel_entnahme",
            exact_step=10, unit="Euro",
            help_text=(
                "Gewünschte monatliche Zusatzrente nach Steuern in heutiger Kaufkraft (zusätzlich zur gesetzlichen Rente). "
                "Das Modell rechnet diesen Betrag über die Inflation bzw. Entnahme-Dynamik automatisch in künftige Nominal-Euro hoch."
            ),
        )
        det_rendite_pct = _slider_mit_eingabe(
            "Feste Jahresrendite vor Produktkosten (%)", 0.0, 20.0, 7.0, 0.25, key="sb_det_rendite",
            exact_step=0.05, unit="%", fmt="%.2f",
            help_text=(
                "Konstante nominale Jahresrendite (CAGR) des Aktien-ETFs vor Abzug von TER, Depot-, Mantel- und Steuerkosten "
                "(gilt für die deterministischen Reiter 1 und 2 sowie die Produkt-Dossiers). Bei 7,0 % nominal und 2,0 % Inflation entspricht das rund 4,9 % real p.a."
            ),
        )
        boot_renten_alter = st.selectbox(
            "Renteneintrittsalter (Jahre)", [55, 60, 62, 65, 67, 70, 72, 75], index=4,
            help=(
                "Lebensalter beim Übergang von der Einzahl- in die Auszahlphase (Regelaltersgrenze für heutige Berufseinsteiger: 67 Jahre). "
                "Bestimmt den gesetzlichen Ertragsanteil (§ 22 EStG, z. B. 17 % mit 67, 18 % mit 65, 11 % mit 75) für die Leibrente sowie die Anspardauer."
            ),
        )
        boot_start_alter = _slider_mit_eingabe(
            "Startalter bei Sparbeginn (Jahre)", 0, max(5, int(boot_renten_alter) - 1), min(26, int(boot_renten_alter) - 1), 1,
            key="sb_boot_start_alter", unit="J.",
            help_text=(
                "Lebensalter beim ersten Sparbeitrag (Startwert: 26 Jahre). Ab Alter 0 (z. B. Kinderdepot/Frühstart) sind bis zu 75 Ansparjahre simulierbar."
            ),
        )
        boot_end_alter = _slider_mit_eingabe(
            "Endalter für Langlebigkeitstest (Jahre)", max(70, int(boot_renten_alter) + 5), 115, 100, 1,
            key="sb_boot_end_alter", unit="J.",
            help_text=(
                "Alter, bis zu dem das Kapital die monatliche Wunschrente durchhalten muss. "
                "Alter 100 testet bewusst das Langlebigkeitsrisiko (33 Entnahmejahre ab Alter 67)."
            ),
        )
        st.caption(
            f"Einheitlich für alle Reiter: Alter {boot_start_alter} → {boot_renten_alter} → {boot_end_alter} "
            f"({int(boot_renten_alter) - int(boot_start_alter)} J. Sparen + {int(boot_end_alter) - int(boot_renten_alter)} J. Rente)."
        )
        st.markdown("---")
        anzahl_kinder = _slider_mit_eingabe(
            "Kinderzulage: Anzahl kindergeldberechtigter Kinder", 0, 6, 0, 1, key="sb_anzahl_kinder",
            unit="Kinder",
            help_text=(
                "Anzahl der Kinder mit Kindergeldanspruch für die staatliche Kinderzulage im Altersvorsorgedepot / Hybrid "
                "(Reformkonzept ab 2027: bis zu 300 Euro/Jahr je Kind, proportional zum geförderten Eigenbeitrag bis 150 Euro/Monat). "
                "Bei der Günstigerprüfung wird die Kinderzulage wie die Grundzulage auf die zusätzliche Einkommensteuer-Erstattung angerechnet. "
                "Bei 0 Kindern fließt nur die Grundzulage (bis 540 Euro/Jahr)."
            ),
        )
        if anzahl_kinder > 0:
            kinderzulage_pa = _slider_mit_eingabe(
                "Kinderzulage pro Kind und Jahr (Euro)", 0, 600, 300, 25, key="sb_kinderzulage_pa",
                exact_step=10, unit="Euro",
                help_text=(
                    "Jährliche maximale Kinderzulage je kindergeldberechtigtem Kind (Altersvorsorgereform: 300 Euro/Jahr; "
                    "voller Betrag ab 150 Euro/Monat Eigenbeitrag, darunter anteilig). Skaliert mit der Fördergrenzen-Dynamik im Expertenbereich (Punkt 7)."
                ),
            )
            kinderzulage_start_j = _slider_mit_eingabe(
                "Beginn Kinderzulage ab Sparjahr", 1, 35, 1, 1, key="sb_kinder_start_j",
                unit="Jahr",
                help_text=(
                    "Ab welchem Simulationsjahr die Kinderzulage gezahlt wird. "
                    "Beispiel: Jahr 1 = Kinder bereits bei Sparbeginn vorhanden; Jahr 5 = Familiengründung 4 Jahre nach Berufseinstieg."
                ),
            )
            kinderzulage_dauer_j = _slider_mit_eingabe(
                "Bezugsdauer Kinderzulage (Jahre)", 1, 25, 20, 1, key="sb_kinder_dauer_j",
                unit="J.",
                help_text=(
                    "Wie viele Jahre Kindergeld und damit die Kinderzulage fließen. "
                    "Gesetzlich regulär 18 Jahre, bei Ausbildung oder Studium maximal bis zur Vollendung des 25. Lebensjahres (Startwert: 20 Jahre)."
                ),
            )
            st.caption(
                f"Aktiv: {_fmt_eur(anzahl_kinder * kinderzulage_pa)}/Jahr Kinderzulage "
                f"(Sparjahre {kinderzulage_start_j}–{kinderzulage_start_j + kinderzulage_dauer_j - 1})."
            )
        else:
            kinderzulage_pa = float(st.session_state.get("sb_kinderzulage_pa__val", 300.0))
            kinderzulage_start_j = int(st.session_state.get("sb_kinder_start_j__val", 1))
            kinderzulage_dauer_j = int(st.session_state.get("sb_kinder_dauer_j__val", 20))

    with st.sidebar.expander("2. Steuern (inkl. progressivem § 32a-Tarif)", expanded=False):
        st_anspar_pct = _slider_mit_eingabe(
            "Grenzsteuersatz Ansparphase (%)", 0, 50, 42, 1, key="sb_st_anspar",
            unit="%",
            help_text=(
                "Persönlicher Grenzsteuersatz während der Einzahlphase (Spitzensteuersatz 42 % ab ca. 69.878 Euro zvE ≈ ca. 83.000 Euro Brutto; zum Berufseinstieg eines Ingenieurs ca. 36–38 %, im Karrieremittel meist 42 %). "
                "Bestimmt direkt die jährliche Steuererstattung aus dem Altersvorsorgedepot."
            ),
        )
        prog_est_aktiv = st.checkbox(
            "Progressiver Einkommensteuertarif im Alter (§ 32a EStG)", value=True,
            key="sb_prog_est_aktiv",
            help=(
                "Berechnet die Einkommensteuer im Ruhestand realistisch nach dem deutschen progressiven Tarif (inkl. 12.348 Euro realem Grundfreibetrag) oberhalb deines sonstigen Alterseinkommens – "
                "anstatt eines pauschalen Einheitssteuersatzes."
            ),
        )
        sonst_einkommen_real = _slider_mit_eingabe(
            "Sonstiges steuerpfl. Alterseinkommen (€/J., real)", 0, 250000, 24000, 1000, key="sb_sonst_eink",
            exact_step=100, unit="Euro", disabled=not prog_est_aktiv,
            help_text=(
                "Zu versteuerndes Einkommen im Ruhestand aus anderen Quellen in heutiger Kaufkraft. "
                "Startwert 24.000 Euro: realistisches zu versteuerndes GRV-Renteneinkommen nach KV/PV für einen Ingenieur nach ~41 Beitragsjahren (100 % Rentenbesteuerung für Jahrgang ~2000). "
                "Je höher dieser Sockel, desto höher dein Grenzsteuersatz auf Entnahmen aus AV-Depot und Schicht-3-Policen."
            ),
        )
        st_alter_pct = _slider_mit_eingabe(
            "Pauschaler Steuersatz im Alter (%)", 0, 50, 35, 1, key="sb_st_alter",
            unit="%", disabled=prog_est_aktiv,
            help_text=(
                "Flacher Einkommensteuersatz in der Auszahlphase – wird nur verwendet, wenn der progressive § 32a-Tarif direkt darüber deaktiviert ist."
            ),
        )
        st.markdown("---")
        soli_auf_est = st.checkbox(
            "Solidaritätszuschlag (5,5 Prozent) auf Einkommensteuer", value=False,
            key="sb_soli_est",
            help=(
                "Erhöht die Einkommensteuer in Anspar- und Auszahlphase um 5,5 % Soli (relevant erst ab sehr hohen Einkommen oberhalb der Soli-Freigrenze). "
                "Hinweis: In der Abgeltungssteuer (26,375 %) ist der Soli bereits eingerechnet."
            ),
        )
        kist_satz = st.selectbox(
            "Kirchensteuersatz", [0.0, 0.08, 0.09], format_func=lambda x: f"{x * 100:.0f} Prozent",
            key="sb_kist_satz",
            help=(
                "Kirchensteuer auf die Einkommensteuer (8 % in Bayern/Baden-Württemberg, 9 % in übrigen Bundesländern). "
                "Für Kapitalerträge im freien Depot kannst du die Abgeltungssteuer darunter direkt auf 27,819 % bzw. 27,995 % anheben."
            ),
        )
        pauschbetrag = _slider_mit_eingabe(
            "Jährlicher Sparer-Pauschbetrag (Euro)", 0, 6000, 1000, 100, key="sb_pauschbetrag",
            exact_step=50, unit="Euro",
            help_text=(
                "Jährlicher Freibetrag für Kapitalerträge im freien ETF-Depot (1.000 Euro für Alleinstehende, 2.000 Euro für zusammen veranlagte Ehepaare). "
                "Schützt zuerst Tagesgeldzinsen und Vorabpauschale, danach Verkaufsgewinne."
            ),
        )
        st.caption("Abgeltungssteuer, Teilfreistellungen & Erstattungsmonat liegen unter Experten-Parameter.")

    # =========================================================================
    # GRUPPE 2: AUSZAHLUNGSOPTIONEN
    # =========================================================================
    st.sidebar.markdown('<div class="sb-group-title">Auszahlungsoptionen</div>', unsafe_allow_html=True)

    with st.sidebar.expander("3. Auszahlungsform: Entnahmeplan, Leibrente & Kombi", expanded=False):
        st.caption(
            "Entnahmeplan = flexibel & vererbbar · Leibrente = lebenslang garantiert · "
            "Kombi = erst Entnahmeplan, später Verrentung."
        )
        ausz_modus_lbl = st.radio(
            "Auszahlungsform im Ruhestand",
            [
                "Entnahmeplan (Kapital bleibt investiert)",
                "Lebenslange Leibrente ab Rentenbeginn",
                "Kombi: Entnahmeplan, dann Leibrente",
            ],
            index=0,
            key="sb_ausz_modus",
            help=(
                "Steuert global für alle Simulationen, wie verrentbare Produkte (Altersvorsorgedepot, Nettopolice, HARF22 sowie der AV-Kern im Hybrid) ausgezahlt werden:\n"
                "• Entnahmeplan: Kapital bleibt komplett investiert und vererbbar, kann aber bei Crashs oder sehr hohem Alter erschöpfen.\n"
                "• Lebenslange Leibrente: Guthaben wird ab Rentenbeginn gegen eine ewige Monatsrente getauscht (0 % Ausfallrisiko, aber kein freies Restkapital nach Garantiezeit).\n"
                "• Kombi-Rente: Erst flexibler Entnahmeplan, ab dem gewählten Zielalter (z. B. 75) Verrentung des Restguthabens zu höherem Rentenfaktor und niedrigerem Ertragsanteil.\n"
                "Das freie ETF-Depot bleibt mangels integrierter Versicherung immer im Entnahmeplan."
            ),
        )
        ausz_modus_code = (
            "leibrente"
            if ausz_modus_lbl.startswith("Lebenslange")
            else ("kombi" if ausz_modus_lbl.startswith("Kombi") else "entnahmeplan")
        )
        kombi_verrent_alter = _slider_mit_eingabe(
            "Verrentungsalter im Kombi-Modus (Jahre)",
            min(85, int(boot_renten_alter) + 1),
            90,
            min(90, max(int(boot_renten_alter) + 1, 75)),
            1,
            key="sb_kombi_alter",
            unit="J.",
            help_text=(
                "Altersgrenze, ab der im Kombi-Modus vom flexiblen Entnahmeplan in die lebenslange Leibrente gewechselt wird "
                "(gilt global bei gewähltem Kombi-Modus sowie im Reiter 'Leibrente vs. Entnahmeplan'). "
                "Doppelter Vorteil später Verrentung (z. B. Alter 75 statt 67): niedrigerer steuerpflichtiger Ertragsanteil (§ 22 EStG: 11 % statt 17 %) und deutlich höherer Rentenfaktor."
            ),
        )
        verrentungsquote_pct = _slider_mit_eingabe(
            "Teil-Verrentungsquote (%)",
            0, 100, 100, 5,
            key="sb_verrentungsquote",
            exact_step=1, unit="%",
            help_text=(
                "Anteil des verrentbaren Guthabens, der am Verrentungstag in eine lebenslange Leibrente umgewandelt wird. "
                "100 % = Vollverrentung (maximale lebenslange Sicherheit, liquider Kapitalstock wird zu 0 €). "
                "Z. B. 50 % = lebenslange Sockelrente sichern UND die anderen 50 % weiter am Aktienmarkt für Rendite und Nachlass investiert lassen."
            ),
        )
        v_info_alt = int(boot_renten_alter) if ausz_modus_code == "leibrente" else int(kombi_verrent_alter)
        st.caption(
            f"Vorschau Verrentung: {verrentungsquote_pct} % ab Alter {v_info_alt} → "
            f"Ertragsanteil § 22 EStG: {_fmt_pct(ertragsanteil_fuer_alter(v_info_alt), 0)}. "
            f"(Rentendynamik, Garantiezeit & Aktuarik unter Experten-Parameter.)"
        )

    with st.sidebar.expander("4. Portfolio-Gewichtung & Umschichtung", expanded=False):
        aktien_einzahl_pct = _slider_mit_eingabe(
            "Aktienquote MSCI World Einzahlphase (%)", 0, 100, 100, 5, key="sb_aktien_ein",
            exact_step=1, unit="%",
            help_text=(
                "Zielanteil des MSCI World am Portfolio während der Ansparphase (Block-Bootstrap & Sparratenrechner); der Rest liegt im verzinsten Tagesgeld-/Geldmarktbaustein. "
                "100 % maximiert langfristiges Wachstum bei langem Horizont."
            ),
        )
        st.caption(f"Tagesgeld-Anteil Einzahlphase: {100 - aktien_einzahl_pct} Prozent")
        aktien_auszahl_pct = _slider_mit_eingabe(
            "Aktienquote MSCI World Auszahlphase (%)", 0, 100, 70, 5, key="sb_aktien_aus",
            exact_step=1, unit="%",
            help_text=(
                "Ziel-Aktienquote ab Rentenbeginn (Block-Bootstrap & Sparratenrechner). "
                "Eine Reduktion auf 60–80 % Aktien plus 20–40 % Tagesgeldpuffer dämpft das Sequence-of-Returns-Risiko bei Börsencrashs zum Rentenstart."
            ),
        )
        st.caption(f"Tagesgeld-Anteil Auszahlphase: {100 - aktien_auszahl_pct} Prozent")
        tagesgeld_zins_pct = _slider_mit_eingabe(
            "Ziel-Verzinsung Tagesgeld pro Jahr (%)", 0.0, 8.0, 2.5, 0.25, key="sb_tg_zins",
            exact_step=0.05, unit="%", fmt="%.2f",
            help_text=(
                "Mittlere nominale Jahresverzinsung des risikoarmen Portfolio-Bausteins (Tagesgeld/Geldmarkt). "
                "Im freien ETF-Depot unterliegen Zinsen nach Sparer-Pauschbetrag der Abgeltungssteuer; in Mänteln wachsen sie steuerfrei."
            ),
        )
        st.caption("Umschichtungs-Zeitplan, Cashflow-Rebalancing & Ablaufmanagement liegen unter Experten-Parameter.")

    # =========================================================================
    # GRUPPE 3: EXPERTEN-PARAMETER (OPTISCH DEZENT AUS-/EINBLENDBAR, STATE-PERSISTENT)
    # =========================================================================
    expert_defaults: Dict[str, Any] = {
        "leibrente_dyn_pct": 1.50,
        "rentengarantie_j": 10,
        "altersanpassung_rf": True,
        "abg_pct": 26.375,
        "tfs_etf_pct": 30,
        "tfs_s3_pct": 15,
        "erstattung_mon": 7,
        "umsch_jahre_vor": 5,
        "umsch_schritte": 5,
        "cf_rebalancing_etf": True,
        "vers_ablaufmanagement": True,
        "ter_pct": 0.20,
        "av_geb_pct": 0.30,
        "av_rf": 25.0,
        "etf_geb_pct": 0.00,
        "etf_ord_pct": 0.00,
        "s3_n_gamma_pct": 0.20,
        "s3_n_stueck": 36,
        "s3_n_rf": 26.5,
        "s3_b_alpha_pct": 2.50,
        "s3_b_alpha_m": 60,
        "s3_b_alpha_dyn": True,
        "s3_b_beta_pct": 11.00,
        "s3_b_stueck": 0,
        "s3_b_gamma_pct": 0.156,
        "s3_b_gamma_aus_pct": 0.000,
        "s3_b_auszahl_pct": 1.50,
        "s3_b_ter_override": False,
        "s3_b_ter_pct": 0.04,
        "s3_b_rf": 21.0,
        "inflation_pct": 2.00,
        "dyn_spar_pct": 2.00,
        "dyn_entn_pct": 2.00,
        "dyn_foerd_pct": 0.00,
        "basiszins_pct": 2.50,
        "dyn_makro_aktiv": True,
        "reform_aktiv": False,
        "reform_ab_jahr": 15,
        "reform_abg_pct": 30.0,
        "reform_est_zuschlag_pct": 2.0,
        "boot_n_pfade": 150,
        "boot_stationaer": True,
        "boot_regime_kopplung": True,
        "boot_block_m": 36,
        "boot_drift_daempfung_pct": 1.00,
        "boot_startbew_pct": 0.50,
        "boot_drift_unsich_pct": 0.75,
        "boot_mean_reversion": True,
        "boot_fx_aktiv": True,
        "boot_fx_vola_pct": 6.0,
        "boot_makro_kopplung": True,
        "boot_stresstest": "Kein künstlicher Schock",
        "boot_seed": 42,
        "excel_pfad": str(DEFAULT_EXCEL),
        "sheet_name": "Tabelle1",
        "skalierung": 1_000_000.0,
        "bereinige_spikes": True,
        "dividenden_pct": 2.00,
    }
    if "expert_store_v24" not in st.session_state:
        st.session_state["expert_store_v24"] = dict(expert_defaults)
    exp = st.session_state["expert_store_v24"]

    st.sidebar.markdown('<div class="sb-group-title sb-expert-grp">Experten-Parameter</div>', unsafe_allow_html=True)
    _toggle_fn = getattr(st.sidebar, "toggle", st.sidebar.checkbox)
    show_experts = _toggle_fn(
        "Experten-Parameter einblenden",
        value=False,
        key="sb_show_experts",
        help=(
            "Blendet die 5 weiterführenden Feineinstellungen ein (Leibrenten-Aktuarik, Produktkosten & Rentenfaktoren, "
            "Makro/Inflation/Steuerreform, Block-Bootstrap-Kalibrierung, Datenquelle). "
            "Beim Ausblenden bleiben alle zuvor geänderten Expertenwerte vollständig erhalten."
        ),
    )

    upload_file = st.session_state.get("expert_upload_file_v24", None)

    if show_experts:
        with st.sidebar.expander("5. Leibrente: Dynamik, Garantiezeit & Aktuarik", expanded=False):
            leibrente_dyn_pct = _slider_mit_eingabe(
                "Jährliche Steigerung der Leibrente (% p.a.)",
                0.0, 5.0, float(exp["leibrente_dyn_pct"]), 0.1,
                key="sb_lr_dyn",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Jährliche Erhöhung der laufenden Leibrente durch Überschussbeteiligung des Versicherers (wirkt auf jede Leibrente und Kombi-Rente). "
                    "0,0 % = rein nominal garantiert (Kaufkraft sinkt real um die Inflation); 1,5 % = vorsichtige Teildynamik; 2,0 % = voller Kaufkrafterhalt bei 2 % Inflation."
                ),
            )
            rentengarantie_j = _slider_mit_eingabe(
                "Rentengarantiezeit für Todesfallschutz (Jahre)",
                0, 25, int(exp["rentengarantie_j"]), 1,
                key="sb_lr_garantie",
                unit="J.",
                help_text=(
                    "Zeitraum ab Verrentungsbeginn, in dem die Rente bei frühem Tod an Hinterbliebene weitergezahlt wird (bei Schicht 3 einkommensteuerfrei). "
                    "Danach endet die Zahlung und verrentetes Kapital geht an die Versichertengemeinschaft. Wird im Break-even- und Sterbetafel-Check als vererbbarer Restwert einbezogen."
                ),
            )
            altersanpassung_rf = st.checkbox(
                "Rentenfaktor bei späterer Verrentung aktuariell erhöhen (Kombi)",
                value=bool(exp["altersanpassung_rf"]),
                key="sb_altersanpassung_rf",
                help=(
                    "Wenn im Kombi-Modus z. B. erst mit 75 statt 67 verrentet wird, ist die statistische Restlebenserwartung kürzer – "
                    "deshalb steigt der Rentenfaktor realistisch über das Verhältnis der versicherungsmathematischen Leibrenten-Barwertfaktoren."
                ),
            )
            st.markdown("---")
            st.caption("Steuer-Feinheiten & Umschichtungs-Mechanik (Experten)")
            abg_pct = _slider_mit_eingabe(
                "Abgeltungssteuer inkl. Soli (%)", 15.0, 40.0, float(exp["abg_pct"]), 0.125, key="sb_abg",
                exact_step=0.005, unit="%", fmt="%.3f",
                help_text="Kapitalertragsteuersatz im freien ETF-Depot: Standard 26,375 % (25 % Abgeltungssteuer + 5,5 % Soli).",
            )
            tfs_etf_pct = _slider_mit_eingabe(
                "Teilfreistellung für Aktien-ETF (%)", 0, 60, int(exp["tfs_etf_pct"]), 5, key="sb_tfs_etf",
                exact_step=1, unit="%",
                help_text="Gesetzlicher steuerfreier Anteil von Kursgewinnen und Vorabpauschale bei Aktienfonds (§ 20 InvStG, regulär 30 %).",
            )
            tfs_s3_pct = _slider_mit_eingabe(
                "Teilfreistellung für Schicht 3 (%)", 0, 50, int(exp["tfs_s3_pct"]), 5, key="sb_tfs_s3",
                exact_step=1, unit="%",
                help_text="Gesetzliche Teilfreistellung auf Fondsgewinne innerhalb privater Rentenversicherungen (regulär 15 %).",
            )
            erstattung_mon = st.selectbox(
                "Monat der Steuererstattung im Folgejahr", list(range(1, 13)),
                index=max(0, min(11, int(exp["erstattung_mon"]) - 1)),
                key="sb_erstattung_mon",
                help="Kalendermonat im Folgejahr, in dem die Einkommensteuer-Erstattung aus dem Altersvorsorgedepot eingeht (Standard: Juli = 7).",
            )
            umsch_jahre_vor = _slider_mit_eingabe(
                "Beginn der Umschichtung vor Rente (Jahre)", 0, 35, int(exp["umsch_jahre_vor"]), 1, key="sb_umsch_jahre",
                unit="J.",
                help_text="Wie viele Jahre vor Rentenbeginn der schrittweise Gleitpfad startet (0 = einmalig zu Rentenbeginn).",
            )
            umsch_schritte = _slider_mit_eingabe(
                "Anzahl der Umschichtungsschritte", 1, 120, int(exp["umsch_schritte"]), 1, key="sb_umsch_schritte",
                unit="Schritte",
                help_text="In wie vielen gleichmäßigen Etappen die Aktienquote während der Umschichtungsphase abgesenkt wird.",
            )
            cf_rebalancing_etf = st.checkbox(
                "Cashflow-Rebalancing im freien ETF-Depot", value=bool(exp["cf_rebalancing_etf"]),
                key="sb_cf_rebal",
                help="Lenkt laufende Sparraten und Steuererstattungen während der Umschichtung vorrangig ins Tagesgeld statt FIFO-Verkäufe auszulösen.",
            )
            vers_ablaufmanagement = st.checkbox(
                "Ablaufmanagement in Schicht-3-Policen nutzen", value=bool(exp["vers_ablaufmanagement"]),
                key="sb_vers_ablauf",
                help="Wenn aktiv, nutzen Nettopolice und HARF22 denselben steuerfreien Gleitpfad vor Rentenbeginn.",
            )
            exp.update({
                "leibrente_dyn_pct": float(leibrente_dyn_pct), "rentengarantie_j": int(rentengarantie_j),
                "altersanpassung_rf": bool(altersanpassung_rf),
                "abg_pct": float(abg_pct), "tfs_etf_pct": int(tfs_etf_pct), "tfs_s3_pct": int(tfs_s3_pct),
                "erstattung_mon": int(erstattung_mon), "umsch_jahre_vor": int(umsch_jahre_vor),
                "umsch_schritte": int(umsch_schritte), "cf_rebalancing_etf": bool(cf_rebalancing_etf),
                "vers_ablaufmanagement": bool(vers_ablaufmanagement),
            })

        with st.sidebar.expander("6. Produktkosten & Rentenfaktoren", expanded=False):
            st.markdown("**Allgemeine ETF- und Depotkosten**")
            ter_pct = _slider_mit_eingabe(
                "Jährliche Fondskosten ETF – TER (%)", 0.0, 2.50, float(exp["ter_pct"]), 0.01, key="sb_ter",
                exact_step=0.01, unit="%", fmt="%.2f",
                help_text=(
                    "Total Expense Ratio (laufende jährliche Produktkosten des MSCI-World-ETFs). "
                    "Typisch für günstige Welt-ETFs sind 0,04 % bis 0,22 % p.a.; wird täglich direkt aus dem Fondsvermögen entnommen."
                ),
            )
            av_geb_pct = _slider_mit_eingabe(
                "Depotgebühr Altersvorsorgedepot (% p.a.)", 0.0, 2.00, float(exp["av_geb_pct"]), 0.05, key="sb_av_geb",
                exact_step=0.01, unit="%", fmt="%.2f",
                help_text=(
                    "Laufende jährliche Verwaltungsgebühr des künftigen Altersvorsorgedepot-Anbieters auf das gesamte AV-Guthaben (gefördert + ungefördert). "
                    "Entscheidender Hebel zwischen 'Altersvorsorgedepot komplett' und 'Hybrid'."
                ),
            )
            av_rf = _slider_mit_eingabe(
                "AV-Depot Rentenfaktor je 10.000 €", 10.0, 50.0, float(exp["av_rf"]), 0.5, key="sb_av_rf",
                exact_step=0.1, unit="Euro", fmt="%.1f",
                help_text=(
                    "Monatliche Brutto-Leibrente je 10.000 Euro Vertragsguthaben bei Verrentung zu Rentenbeginn. "
                    "Wirkt im Leibrenten- und Kombi-Modus sowie in den Vergleichstabellen."
                ),
            )
            etf_geb_pct = _slider_mit_eingabe(
                "Depotgebühr freies ETF-Depot (% p.a.)", 0.0, 1.50, float(exp["etf_geb_pct"]), 0.05, key="sb_etf_geb",
                exact_step=0.01, unit="%", fmt="%.2f",
                help_text="Laufende jährliche Verwahrentgelte des Wertpapierdepots (bei Direktbrokern/Neobrokern regulär 0,00 %; bei Filialbanken teils 0,10–0,40 %).",
            )
            etf_ord_pct = _slider_mit_eingabe(
                "Ordergebühr freies ETF-Depot (%)", 0.0, 5.00, float(exp["etf_ord_pct"]), 0.10, key="sb_etf_ord",
                exact_step=0.01, unit="%", fmt="%.2f",
                help_text="Prozentualer Kaufaufschlag pro Sparplanausführung oder Rebalancing-Kauf im freien ETF-Depot (bei kostenlosen ETF-Sparplänen 0,00 %).",
            )
            st.markdown("---")
            st.markdown("**Schicht 3 Nettopolice**")
            s3_n_gamma_pct = _slider_mit_eingabe(
                "Nettopolice Guthabenkosten Gamma (% p.a.)", 0.0, 2.00, float(exp["s3_n_gamma_pct"]), 0.05, key="sb_s3_n_gamma",
                exact_step=0.01, unit="%", fmt="%.2f",
                help_text=(
                    "Laufende prozentuale Verwaltungskosten des Versicherers auf das gesamte Vertragsguthaben (zusätzlich zur ETF-TER). "
                    "Gute Honorartarife liegen bei 0,10–0,30 % p.a.; ab ca. 0,45 % ist der Steuervorteil gegenüber einem kostenlosen ETF-Depot oft aufgebraucht."
                ),
            )
            s3_n_stueck = _slider_mit_eingabe(
                "Nettopolice Stückkosten (€/Jahr)", 0, 300, int(exp["s3_n_stueck"]), 6, key="sb_s3_n_stueck",
                exact_step=1, unit="Euro",
                help_text=(
                    "Jährliche fixe Vertragsgebühr der Nettopolice (typisch 24–48 Euro/Jahr). "
                    "Wirkt besonders bei kleineren Sparraten prozentual stark, fällt bei großen Guthaben kaum noch ins Gewicht."
                ),
            )
            s3_n_rf = _slider_mit_eingabe(
                "Nettopolice Rentenfaktor je 10.000 €", 10.0, 50.0, float(exp["s3_n_rf"]), 0.5, key="sb_s3_n_rf",
                exact_step=0.1, unit="Euro", fmt="%.1f",
                help_text="Garantierter bzw. kalkulatorischer Rentenfaktor der Nettopolice (monatliche Brutto-Leibrente je 10.000 Euro Guthaben; wird nach günstigem Ertragsanteil besteuert).",
            )
            st.markdown("---")
            st.markdown("**HARF22 Bruttopolice (HDI CleverInvest – Hauptversicherung)**")
            s3_b_alpha_pct = _slider_mit_eingabe(
                "HARF22 Abschlusskosten Alpha (%)", 0.0, 8.0, float(exp["s3_b_alpha_pct"]), 0.10, key="sb_s3_b_alpha",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Abschluss- und Vertriebskosten bezogen auf die gesamte vereinbarte Beitragssumme (§ 4 DeckRV, HDI CleverInvest: 2,50 %). "
                    "Werden über die ersten Vertragsjahre (Zillmerung) direkt vom Beitrag abgezogen und bremsen den frühen Zinseszins."
                ),
            )
            s3_b_alpha_m = _slider_mit_eingabe(
                "HARF22 Verteilung Alpha (Monate)", 12, 120, int(exp["s3_b_alpha_m"]), 12, key="sb_s3_b_alpha_m",
                exact_step=1, unit="M.",
                help_text="Zeitraum in Monaten, über den die Abschlusskosten (Alpha) gleichmäßig verteilt werden (gesetzlicher Standard in Deutschland: 60 Monate = 5 Jahre).",
            )
            s3_b_alpha_dyn = st.checkbox(
                "HARF22 Abschlusskosten auf jährliche Beitragsdynamik erheben",
                value=bool(exp["s3_b_alpha_dyn"]),
                key="sb_s3_b_alpha_dyn",
                help=(
                    "Laut HDI-Vertrag löst jede jährliche Dynamik-Erhöhung der Sparrate eine neue Abschlusskosten-Tranche auf die erhöhte Restbeitragssumme aus "
                    "(jeweils verteilt über bis zu 60 Monate)."
                ),
            )
            s3_b_beta_pct = _slider_mit_eingabe(
                "HARF22 laufende Beitragskosten Beta (%)", 0.0, 20.0, float(exp["s3_b_beta_pct"]), 0.10, key="sb_s3_b_beta",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Prozentuale Verwaltungskosten, die dauerhaft von jeder einzelnen monatlichen Einzahlung abgezogen werden "
                    "(HDI CleverInvest Hauptversicherung: ca. 10,99 % p.a. bzw. 126,55 Euro/Jahr bei 95,94 Euro/Monat inkl. Stückkosten)."
                ),
            )
            s3_b_stueck = _slider_mit_eingabe(
                "HARF22 separate Stückkosten (€/Jahr)", 0, 300, int(exp["s3_b_stueck"]), 6, key="sb_s3_b_stueck",
                exact_step=1, unit="Euro",
                help_text=(
                    "Zusätzliche jährliche Fixgebühr in Euro. Bei HDI bereits in den laufenden Beitragskosten (Beta) enthalten, daher standardmäßig 0 Euro. "
                    "Für ein Split-Modell (z. B. 8,0 % Beta + 36 Euro Stückkosten) frei einstellbar."
                ),
            )
            s3_b_gamma_pct = _slider_mit_eingabe(
                "HARF22 Guthabenkosten Anspar Gamma (%)", 0.0, 2.0, float(exp["s3_b_gamma_pct"]), 0.002, key="sb_s3_b_gamma",
                exact_step=0.001, unit="%", fmt="%.3f",
                help_text=(
                    "Laufende prozentuale Verwaltungskosten auf das Vertragsguthaben während der Ansparphase "
                    "(HDI CleverInvest: monatlich 0,013 % des Fondsguthabens = 0,156 % p.a.)."
                ),
            )
            s3_b_gamma_aus_pct = _slider_mit_eingabe(
                "HARF22 Guthabenkosten Auszahl Gamma (%)", 0.0, 2.0, float(exp["s3_b_gamma_aus_pct"]), 0.010, key="sb_s3_b_gamma_aus",
                exact_step=0.001, unit="%", fmt="%.3f",
                help_text=(
                    "Laufende Guthabenkosten während der Auszahlphase. Bei HDI enden die 0,013 %/Monat regulär zum Rentenbeginn (0,000 %); "
                    "bei verschobenem Rentenbeginn im Entnahmeplan kann hier z. B. 0,156 % eingestellt werden."
                ),
            )
            s3_b_auszahl_pct = _slider_mit_eingabe(
                "HARF22 Kosten ab Rentenbeginn (%)", 0.0, 6.0, float(exp["s3_b_auszahl_pct"]), 0.25, key="sb_s3_b_auszahl",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Verwaltungskosten auf laufende Auszahlungen ab Rentenbeginn (HDI CleverInvest: 1,50 % der laufenden Rentenzahlung; "
                    "im garantierten Rentenfaktor für die Leibrente bereits eingerechnet)."
                ),
            )
            s3_b_ter_override = st.checkbox(
                "HARF22 abweichende Fondskosten (TER) verwenden",
                value=bool(exp["s3_b_ter_override"]),
                key="sb_s3_b_ter_override",
                help=(
                    "Standardmäßig nutzen alle 5 Strategien denselben ETF-TER für einen fairen Produktvergleich. "
                    "Aktivieren, um gezielt den Amundi Prime Global (0,04 % TER laut HDI-Angebot) oder teure aktive Fonds (1,5–2,5 %) zu testen."
                ),
            )
            s3_b_ter_pct = _slider_mit_eingabe(
                "HARF22 eigene Fondskosten TER (%)", 0.0, 3.00, float(exp["s3_b_ter_pct"]), 0.01, key="sb_s3_b_ter",
                exact_step=0.01, unit="%", fmt="%.2f", disabled=not s3_b_ter_override,
                help_text="Abweichende jährliche Fondskosten (TER) ausschließlich für den ETF/Fonds innerhalb der HARF22 Bruttopolice.",
            )
            s3_b_rf = _slider_mit_eingabe(
                "HARF22 Rentenfaktor je 10.000 €", 10.0, 50.0, float(exp["s3_b_rf"]), 0.5, key="sb_s3_b_rf",
                exact_step=0.1, unit="Euro", fmt="%.1f",
                help_text=(
                    "Garantierter Rentenfaktor laut HDI-Angebot (Alter 67): 21,00 Euro bei 100 % Sicherungsvermögen (bei 50 % Rentenbezugsfonds: 10,50 Euro). "
                    "Nicht garantierte Überschuss-Faktoren (Deklaration 2022): 24,71 € Volldynamik, 34,78 € Teildynamik, 40,90 € bei 50 % fondsgebunden."
                ),
            )
            exp.update({
                "ter_pct": float(ter_pct), "av_geb_pct": float(av_geb_pct), "av_rf": float(av_rf),
                "etf_geb_pct": float(etf_geb_pct), "etf_ord_pct": float(etf_ord_pct),
                "s3_n_gamma_pct": float(s3_n_gamma_pct), "s3_n_stueck": int(s3_n_stueck), "s3_n_rf": float(s3_n_rf),
                "s3_b_alpha_pct": float(s3_b_alpha_pct), "s3_b_alpha_m": int(s3_b_alpha_m),
                "s3_b_alpha_dyn": bool(s3_b_alpha_dyn), "s3_b_beta_pct": float(s3_b_beta_pct),
                "s3_b_stueck": int(s3_b_stueck), "s3_b_gamma_pct": float(s3_b_gamma_pct),
                "s3_b_gamma_aus_pct": float(s3_b_gamma_aus_pct), "s3_b_auszahl_pct": float(s3_b_auszahl_pct),
                "s3_b_ter_override": bool(s3_b_ter_override), "s3_b_ter_pct": float(s3_b_ter_pct), "s3_b_rf": float(s3_b_rf),
            })

        with st.sidebar.expander("7. Makro, Inflation, Dynamik & Steuerreform", expanded=False):
            inflation_pct = _slider_mit_eingabe(
                "Ziel-Inflation pro Jahr (%)", 0.0, 8.0, float(exp["inflation_pct"]), 0.1, key="sb_inflation",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Langfristige mittlere Preissteigerungsrate (EZB-Ziel: 2,0 %). "
                    "Bestimmt den Kaufkraftverlust zwischen Nominal- und Realwerten sowie den Ankerpunkt für dynamische Inflationszyklen."
                ),
            )
            dyn_spar_pct = _slider_mit_eingabe(
                "Dynamik der Sparrate pro Jahr (%)", 0.0, 8.0, float(exp["dyn_spar_pct"]), 0.1, key="sb_dyn_spar",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Jährliche prozentuale Erhöhung der monatlichen Einzahlung. "
                    "Gleich der Inflation (2,0 %) = konstante reale Sparanstrengung; 0 % = nominal gleichbleibende Sparrate (real sinkend). "
                    "Hinweis: Bei der HARF22 löst jede Dynamik-Stufe ggf. neue Abschlusskosten aus."
                ),
            )
            dyn_entn_pct = _slider_mit_eingabe(
                "Dynamik der Entnahme pro Jahr (%)", 0.0, 8.0, float(exp["dyn_entn_pct"]), 0.1, key="sb_dyn_entn",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Jährliche Steigerung der nominalen Netto-Auszahlung im Entnahmeplan. "
                    "Gleich der Inflation (2,0 %) sichert eine real gleichbleibende Kaufkraft während der gesamten Rentenphase."
                ),
            )
            dyn_foerd_pct = _slider_mit_eingabe(
                "Dynamik der Fördergrenze pro Jahr (%)", 0.0, 6.0, float(exp["dyn_foerd_pct"]), 0.1, key="sb_dyn_foerd",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Jährliche Anpassung der staatlichen Fördergrenze im Altersvorsorgedepot (Startwert: 150 Euro/Monat Eigenbeitrag + 45 Euro/Monat Grundzulage + ggf. Kinderzulage). "
                    "0,0 % = konservativ ohne politische Erhöhung (kalte Progression); 2,0 % = voller Inflationsausgleich."
                ),
            )
            basiszins_pct = _slider_mit_eingabe(
                "Ziel-Basiszins Vorabpauschale (%)", 0.0, 8.0, float(exp["basiszins_pct"]), 0.1, key="sb_basiszins",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Jährlicher BMF-Basiszins nach § 18 InvStG zur Berechnung der Vorabpauschale auf thesaurierende ETFs im freien Depot "
                    "(Basisertrag = 70 % × Basiszins × Jahresanfangswert, gedeckelt auf Jahresgewinn). Höhere Zinsen erhöhen die Vorabpauschale und stärken steuerfreie Mäntel."
                ),
            )
            st.markdown("---")
            dyn_makro_aktiv = st.checkbox(
                "Dynamische Zins-, Inflations- und Dividendenzyklen",
                value=bool(exp["dyn_makro_aktiv"]),
                key="sb_dyn_makro",
                help=(
                    "Lässt Inflation, Tagesgeldzins, Vorabpauschalen-Basiszins und Dividendenrendite realistisch in mehrjährigen Zyklen um deine Zielwerte schwanken (AR(1)-Prozess), "
                    "statt über Jahrzehnte konstante Sätze anzunehmen."
                ),
            )
            st.markdown("---")
            reform_aktiv = st.checkbox(
                "Künftige Steuerreform simulieren (Stresstest)",
                value=bool(exp["reform_aktiv"]),
                key="sb_reform_aktiv",
                help=(
                    "Aktiviert einen politischen Stresstest: Ab dem gewählten Simulationsjahr steigen Abgeltungssteuer und/oder Einkommensteuer dauerhaft an. "
                    "Zeigt, welche Produktklasse besonders anfällig für künftige Steuererhöhungen ist."
                ),
            )
            reform_ab_jahr = _slider_mit_eingabe(
                "Steuerreform greift ab Simulationsjahr", 1, 75, int(exp["reform_ab_jahr"]), 1, key="sb_reform_jahr",
                unit="Jahr", disabled=not reform_aktiv,
                help_text="Simulationsjahr (ab Sparbeginn), ab dem die erhöhten Steuersätze des Stresstests wirksam werden.",
            )
            reform_abg_pct = _slider_mit_eingabe(
                "Neue Abgeltungssteuer ab Reformjahr (%)", 20.0, 45.0, float(exp["reform_abg_pct"]), 0.5, key="sb_reform_abg",
                exact_step=0.1, unit="%", fmt="%.1f", disabled=not reform_aktiv,
                help_text="Neuer Kapitalertragsteuersatz (inkl. Soli) im freien ETF-Depot ab dem Reformjahr – betrifft Vorabpauschale, Zinsen und spätere ETF-Verkäufe.",
            )
            reform_est_zuschlag_pct = _slider_mit_eingabe(
                "Einkommensteuer-Zuschlag ab Reformjahr (%-Pkt.)", 0.0, 12.0, float(exp["reform_est_zuschlag_pct"]), 0.5, key="sb_reform_est_zuschlag",
                exact_step=0.1, unit="%-Pkt.", fmt="%.1f", disabled=not reform_aktiv,
                help_text="Pauschaler Aufschlag in Prozentpunkten auf den persönlichen Einkommensteuersatz im Ruhestand ab dem Reformjahr.",
            )
            exp.update({
                "inflation_pct": float(inflation_pct), "dyn_spar_pct": float(dyn_spar_pct),
                "dyn_entn_pct": float(dyn_entn_pct), "dyn_foerd_pct": float(dyn_foerd_pct),
                "basiszins_pct": float(basiszins_pct), "dyn_makro_aktiv": bool(dyn_makro_aktiv),
                "reform_aktiv": bool(reform_aktiv), "reform_ab_jahr": int(reform_ab_jahr),
                "reform_abg_pct": float(reform_abg_pct), "reform_est_zuschlag_pct": float(reform_est_zuschlag_pct),
            })

        with st.sidebar.expander("8. Block-Bootstrap: Marktsimulation-Kalibrierung", expanded=False):
            st.caption("Feineinstellung der kapitalmarktrealistischen Marktsimulation (Reiter 3 & Sparratenrechner).")
            boot_n_pfade = _slider_mit_eingabe(
                "Anzahl der Bootstrap-Pfade", 50, 1000, int(exp["boot_n_pfade"]), 25, key="sb_boot_n_pfade",
                exact_step=10, unit="Pfade",
                help_text=(
                    "Anzahl der simulierten Zukunftsszenarien im Block-Bootstrap. "
                    "150–250 Pfade bieten ein sehr gutes Gleichgewicht aus Rechenzeit und stabilen Perzentilen; 500–1.000 Pfade glätten Extremwerte noch feiner."
                ),
            )
            boot_stationaer = st.checkbox(
                "Stationärer zirkulärer Block-Bootstrap (Politis & Romano)",
                value=bool(exp["boot_stationaer"]),
                key="sb_boot_stationaer",
                help=(
                    "Zieht zusammenhängende historische Kursblöcke mit geometrisch zufälliger Länge und zirkulärem Übergang. "
                    "Vorteil gegenüber starren Blöcken: kein Randverzerrungs-Bias (Edge-Bias) und keine künstlichen Schnittnähte alle 36 Monate."
                ),
            )
            boot_regime_kopplung = st.checkbox(
                "Volatilitäts-Regime-Kopplung an Blocknähten",
                value=bool(exp["boot_regime_kopplung"]),
                key="sb_boot_regime",
                help=(
                    "Prüft am Ende jedes gezogenen Blocks, ob der Markt in einer Hochvolatilitäts-Phase (oberstes 25-%-Quartil) war, "
                    "und wählt den Folgeblock mit realistischer Übergangswahrscheinlichkeit (40 % Stress-Fortsetzung / 20 % Ruhe-zu-Stress -> exakt 25 % historische Krisenquote)."
                ),
            )
            boot_block_m = _slider_mit_eingabe(
                "Mittlere Blocklänge (Monate)", 6, 120, int(exp["boot_block_m"]), 6, key="sb_boot_block_m",
                exact_step=1, unit="M.",
                help_text=(
                    "Durchschnittliche Länge der zusammenhängend übernommenen historischen MSCI-World-Abschnitte. "
                    "24–48 Monate bewahren realistische Bärenmärkte und Erholungsphasen; sehr kurze Blöcke unterschätzen Crash-Längen."
                ),
            )
            boot_drift_daempfung_pct = _slider_mit_eingabe(
                "Langfristige Rendite-Dämpfung (%-Pkt. p.a.)", 0.0, 5.0, float(exp["boot_drift_daempfung_pct"]), 0.25, key="sb_boot_drift_daempf",
                exact_step=0.05, unit="%-Pkt.", fmt="%.2f",
                help_text=(
                    "Zieht dauerhaft diesen Abschlag von der historischen Durchschnittsrendite (1972–2023) ab. "
                    "Standard 1,00 %-Pkt. entfernt den einmaligen Zinsrückgangs-Rückenwind der Vergangenheit und kalibriert den Median auf realistische ~5,5–6,0 % p.a. real."
                ),
            )
            boot_startbew_pct = _slider_mit_eingabe(
                "Startbewertungs-Normalisierung erste 10 J. (%-Pkt.)", 0.0, 4.0, float(exp["boot_startbew_pct"]), 0.25, key="sb_boot_startbew",
                exact_step=0.05, unit="%-Pkt.", fmt="%.2f",
                help_text=(
                    "Moderater CAPE-/Bewertungseffekt für die ersten 10 Jahre bei erhöhter Startbewertung: "
                    "Die erwartete Rendite wird im 1. Jahr um diesen Wert gedämpft und klingt bis Jahr 10 linear auf 0 ab (Standard 0,50 %-Pkt.)."
                ),
            )
            boot_drift_unsich_pct = _slider_mit_eingabe(
                "Langfristige Rendite-Unsicherheit je Pfad (%-Pkt.)", 0.0, 3.0, float(exp["boot_drift_unsich_pct"]), 0.25, key="sb_boot_drift_unsich",
                exact_step=0.05, unit="%-Pkt.", fmt="%.2f",
                help_text=(
                    "Geschichtete Bayesianische Parameter-Unsicherheit (Standardabweichung je Pfad): "
                    "Jeder Pfad erhält einen eigenen langfristigen Trend-Offset, sodass echte strukturelle Boom- oder Schwäche-Dekaden abgebildet werden, ohne den Median zufällig zu verzerren."
                ),
            )
            boot_mean_reversion = st.checkbox(
                "Ausgewogener Bewertungskorridor (Blasen-Bremse)",
                value=bool(exp["boot_mean_reversion"]),
                key="sb_boot_mr",
                help=(
                    "Dämpft extreme mehrjährige Übertreibungen oberhalb von +35 % Log-Abweichung zum Pfad-Trend sanft ab, "
                    "lässt tiefe Krisen und verlorene Jahrzehnte aber realistisch bestehen."
                ),
            )
            boot_fx_aktiv = st.checkbox(
                "USD/EUR-Wechselkursrisiko simulieren (Euro-Anleger)",
                value=bool(exp["boot_fx_aktiv"]),
                key="sb_boot_fx_aktiv",
                help=(
                    "Ergänzt realistische Währungsschwankungen für Euro-Anleger als mittelwert-rückkehrenden Ornstein-Uhlenbeck-Prozess "
                    "(Halbwertszeit ca. 6 Jahre, leichte Safe-Haven-Korrelation in Krisen)."
                ),
            )
            boot_fx_vola_pct = _slider_mit_eingabe(
                "Effektive Währungs-Volatilität im MSCI World (% p.a.)", 0.0, 20.0, float(exp["boot_fx_vola_pct"]), 0.5, key="sb_boot_fx_vola",
                exact_step=0.1, unit="%", fmt="%.1f", disabled=not boot_fx_aktiv,
                help_text=(
                    "Effektive jährliche Wechselkursschwankung für einen Euro-Anleger im MSCI World (~68–72 % USD-Gewicht → 6,0 % p.a. realistisch)."
                ),
            )
            boot_makro_kopplung = st.checkbox(
                "Aktien-Inflations-Zins-Kopplung (Stagflations-Realismus)",
                value=bool(exp["boot_makro_kopplung"]),
                key="sb_boot_makro_kopp",
                help=(
                    "Verknüpft schwache Börsenjahre leicht negativ mit Inflationsschocks und lässt Notenbank-/Tagesgeldzinsen auf Inflation und Rezession reagieren "
                    "(wirkt bei aktivierten dynamischen Makro-Zyklen unter Punkt 7)."
                ),
            )
            stress_opts = [
                "Kein künstlicher Schock",
                "-30 % Crash im 1. Rentenjahr",
                "Verlorenes Jahrzehnt ab Rentenbeginn",
            ]
            stress_idx = stress_opts.index(exp["boot_stresstest"]) if exp["boot_stresstest"] in stress_opts else 0
            boot_stresstest = st.selectbox(
                "Optionaler Rentenstart-Stresstest (Sequence-of-Returns)",
                stress_opts,
                index=stress_idx,
                key="sb_boot_stresstest",
                help=(
                    "Legt auf ALLE Bootstrap-Pfade einen gezielten Börsen-Schock exakt zum Renteneintritt (Sequence-of-Returns-Risiko). "
                    "Ideal, um die Robustheit von Gleitpfad, Entnahmehöhe und Leibrente im Ernstfall zu prüfen."
                ),
            )
            boot_seed = st.number_input(
                "Zufalls-Seed für Reproduzierbarkeit", value=int(exp["boot_seed"]), step=1,
                key="sb_boot_seed",
                help="Startwert für den Zufallsgenerator der Bootstrap-Pfade. Gleicher Seed = exakt reproduzierbare Ergebnisse; anderer Seed = neue zufällige Pfadstichprobe.",
            )
            exp.update({
                "boot_n_pfade": int(boot_n_pfade), "boot_stationaer": bool(boot_stationaer),
                "boot_regime_kopplung": bool(boot_regime_kopplung), "boot_block_m": int(boot_block_m),
                "boot_drift_daempfung_pct": float(boot_drift_daempfung_pct), "boot_startbew_pct": float(boot_startbew_pct),
                "boot_drift_unsich_pct": float(boot_drift_unsich_pct), "boot_mean_reversion": bool(boot_mean_reversion),
                "boot_fx_aktiv": bool(boot_fx_aktiv), "boot_fx_vola_pct": float(boot_fx_vola_pct),
                "boot_makro_kopplung": bool(boot_makro_kopplung), "boot_stresstest": str(boot_stresstest),
                "boot_seed": int(boot_seed),
            })

        with st.sidebar.expander("9. Datenquelle (Excel / CSV-Upload)", expanded=False):
            new_up = st.file_uploader(
                "Eigene Kursdatei hochladen (optional)", type=["xlsx", "xls", "csv"],
                key="sb_upload_file",
                help="Optionaler Upload einer eigenen historischen Kurszeitreihe (Spalten 'Date' und 'Open' oder erste zwei Spalten).",
            )
            if new_up is not None:
                upload_file = new_up
                st.session_state["expert_upload_file_v24"] = new_up
            excel_pfad = st.text_input(
                "Dateipfad im Projektordner", value=str(exp["excel_pfad"]),
                key="sb_excel_pfad",
                help="Pfad zur standardmäßigen MSCI-World-Excel- oder CSV-Datei, falls oben kein eigener Upload erfolgt.",
            )
            sheet_name = st.text_input(
                "Tabellenblatt", value=str(exp["sheet_name"]),
                key="sb_sheet_name",
                help="Name des Excel-Tabellenblatts mit den Kursdaten (wird bei CSV-Dateien automatisch ignoriert).",
            )
            skalierung = st.number_input(
                "Skalierungsfaktor der Rohdaten", value=float(exp["skalierung"]), format="%.1f",
                key="sb_skalierung",
                help="Divisor für Rohwerte der Kursdatei (Standard 1.000.000 für die hinterlegte MSCI-World-Excel-Datei; bei unskalierten Kursen auf 1,0 setzen).",
            )
            bereinige_spikes = st.checkbox(
                "Eintages-Datenfehler (03.04.2001) glätten",
                value=bool(exp["bereinige_spikes"]),
                key="sb_bereinige_spikes",
                help="Erkennt und interpoliert offensichtliche Eintages-Kursfehler (> 11 % Sprung mit sofortiger vollständiger Gegenbewegung am Folgetag).",
            )
            dividenden_pct = _slider_mit_eingabe(
                "Basis-Dividendenrendite MSCI World (%)", 0.0, 6.0, float(exp["dividenden_pct"]), 0.1, key="sb_dividenden",
                exact_step=0.05, unit="%", fmt="%.2f",
                help_text=(
                    "Aufschlag auf den reinen MSCI-World-Kursindex zur Abbildung wiederangelegter Dividenden (Total-Return-Annäherung). "
                    "Langfristiger historischer Durchschnitt des MSCI World liegt bei rund 1,8–2,2 % p.a."
                ),
            )
            exp.update({
                "excel_pfad": str(excel_pfad), "sheet_name": str(sheet_name),
                "skalierung": float(skalierung), "bereinige_spikes": bool(bereinige_spikes),
                "dividenden_pct": float(dividenden_pct),
            })
    else:
        # Ausgeblendet: alle Experten-Werte werden verlustfrei aus dem persistenten Store gelesen
        leibrente_dyn_pct = float(exp["leibrente_dyn_pct"])
        rentengarantie_j = int(exp["rentengarantie_j"])
        altersanpassung_rf = bool(exp["altersanpassung_rf"])
        ter_pct = float(exp["ter_pct"])
        av_geb_pct = float(exp["av_geb_pct"])
        av_rf = float(exp["av_rf"])
        etf_geb_pct = float(exp["etf_geb_pct"])
        etf_ord_pct = float(exp["etf_ord_pct"])
        s3_n_gamma_pct = float(exp["s3_n_gamma_pct"])
        s3_n_stueck = int(exp["s3_n_stueck"])
        s3_n_rf = float(exp["s3_n_rf"])
        s3_b_alpha_pct = float(exp["s3_b_alpha_pct"])
        s3_b_alpha_m = int(exp["s3_b_alpha_m"])
        s3_b_alpha_dyn = bool(exp["s3_b_alpha_dyn"])
        s3_b_beta_pct = float(exp["s3_b_beta_pct"])
        s3_b_stueck = int(exp["s3_b_stueck"])
        s3_b_gamma_pct = float(exp["s3_b_gamma_pct"])
        s3_b_gamma_aus_pct = float(exp["s3_b_gamma_aus_pct"])
        s3_b_auszahl_pct = float(exp["s3_b_auszahl_pct"])
        s3_b_ter_override = bool(exp["s3_b_ter_override"])
        s3_b_ter_pct = float(exp["s3_b_ter_pct"])
        s3_b_rf = float(exp["s3_b_rf"])
        inflation_pct = float(exp["inflation_pct"])
        dyn_spar_pct = float(exp["dyn_spar_pct"])
        dyn_entn_pct = float(exp["dyn_entn_pct"])
        dyn_foerd_pct = float(exp["dyn_foerd_pct"])
        basiszins_pct = float(exp["basiszins_pct"])
        dyn_makro_aktiv = bool(exp["dyn_makro_aktiv"])
        reform_aktiv = bool(exp["reform_aktiv"])
        reform_ab_jahr = int(exp["reform_ab_jahr"])
        reform_abg_pct = float(exp["reform_abg_pct"])
        reform_est_zuschlag_pct = float(exp["reform_est_zuschlag_pct"])
        boot_n_pfade = int(exp["boot_n_pfade"])
        boot_stationaer = bool(exp["boot_stationaer"])
        boot_regime_kopplung = bool(exp["boot_regime_kopplung"])
        boot_block_m = int(exp["boot_block_m"])
        boot_drift_daempfung_pct = float(exp["boot_drift_daempfung_pct"])
        boot_startbew_pct = float(exp["boot_startbew_pct"])
        boot_drift_unsich_pct = float(exp["boot_drift_unsich_pct"])
        boot_mean_reversion = bool(exp["boot_mean_reversion"])
        boot_fx_aktiv = bool(exp["boot_fx_aktiv"])
        boot_fx_vola_pct = float(exp["boot_fx_vola_pct"])
        boot_makro_kopplung = bool(exp["boot_makro_kopplung"])
        boot_stresstest = str(exp["boot_stresstest"])
        boot_seed = int(exp["boot_seed"])
        excel_pfad = str(exp["excel_pfad"])
        sheet_name = str(exp["sheet_name"])
        skalierung = float(exp["skalierung"])
        bereinige_spikes = bool(exp["bereinige_spikes"])
        dividenden_pct = float(exp["dividenden_pct"])
        abg_pct = float(exp["abg_pct"])
        tfs_etf_pct = int(exp["tfs_etf_pct"])
        tfs_s3_pct = int(exp["tfs_s3_pct"])
        erstattung_mon = int(exp["erstattung_mon"])
        umsch_jahre_vor = int(exp["umsch_jahre_vor"])
        umsch_schritte = int(exp["umsch_schritte"])
        cf_rebalancing_etf = bool(exp["cf_rebalancing_etf"])
        vers_ablaufmanagement = bool(exp["vers_ablaufmanagement"])

        n_exp_changed = sum(
            1 for k_e, v_def in expert_defaults.items()
            if (abs(float(exp[k_e]) - float(v_def)) > 1e-9 if isinstance(v_def, float) else exp[k_e] != v_def)
        )
        status_exp_txt = (
            f"<b>{n_exp_changed} geänderte Expertenwerte aktiv</b>"
            if n_exp_changed > 0
            else "<b>Praxisnahe Standardwerte aktiv</b>"
        )
        st.sidebar.markdown(
            f'<div class="sb-expert-hint">{status_exp_txt} · 5 Bereiche ausgeblendet '
            f'(Leibrente-Aktuarik, Produktkosten, Makro/Reform, Bootstrap, Datenquelle).</div>',
            unsafe_allow_html=True,
        )

    # --- SNAPSHOT DER SEITENLEISTEN-PARAMETER (AUTOMATISCH VS. MANUELL) ---
    draft_cfg: Dict[str, Any] = {
        "det_rendite_pct": float(det_rendite_pct),
        "boot_renten_alter": int(boot_renten_alter),
        "boot_start_alter": int(boot_start_alter),
        "boot_end_alter": int(boot_end_alter),
        "boot_n_pfade": int(boot_n_pfade),
        "boot_stationaer": bool(boot_stationaer),
        "boot_regime_kopplung": bool(boot_regime_kopplung),
        "boot_block_m": int(boot_block_m),
        "boot_drift_daempfung_pct": float(boot_drift_daempfung_pct),
        "boot_startbew_pct": float(boot_startbew_pct),
        "boot_drift_unsich_pct": float(boot_drift_unsich_pct),
        "boot_mean_reversion": bool(boot_mean_reversion),
        "boot_fx_aktiv": bool(boot_fx_aktiv),
        "boot_fx_vola_pct": float(boot_fx_vola_pct),
        "boot_makro_kopplung": bool(boot_makro_kopplung),
        "boot_stresstest": str(boot_stresstest),
        "boot_seed": int(boot_seed),
        "start_budget_real": float(start_budget_real),
        "ziel_entnahme_real": float(ziel_entnahme_real),
        "inflation_pct": float(inflation_pct),
        "dyn_spar_pct": float(dyn_spar_pct),
        "dyn_entn_pct": float(dyn_entn_pct),
        "dyn_foerd_pct": float(dyn_foerd_pct),
        "basiszins_pct": float(basiszins_pct),
        "anzahl_kinder": int(anzahl_kinder),
        "kinderzulage_pa": float(kinderzulage_pa),
        "kinderzulage_start_j": int(kinderzulage_start_j),
        "kinderzulage_dauer_j": int(kinderzulage_dauer_j),
        "aktien_einzahl_pct": float(aktien_einzahl_pct),
        "aktien_auszahl_pct": float(aktien_auszahl_pct),
        "tagesgeld_zins_pct": float(tagesgeld_zins_pct),
        "umsch_jahre_vor": int(umsch_jahre_vor),
        "umsch_schritte": int(umsch_schritte),
        "cf_rebalancing_etf": bool(cf_rebalancing_etf),
        "vers_ablaufmanagement": bool(vers_ablaufmanagement),
        "dyn_makro_aktiv": bool(dyn_makro_aktiv),
        "prog_est_aktiv": bool(prog_est_aktiv),
        "sonst_einkommen_real": float(sonst_einkommen_real),
        "reform_aktiv": bool(reform_aktiv),
        "reform_ab_jahr": int(reform_ab_jahr),
        "reform_abg_pct": float(reform_abg_pct),
        "reform_est_zuschlag_pct": float(reform_est_zuschlag_pct),
        "st_anspar_pct": float(st_anspar_pct),
        "st_alter_pct": float(st_alter_pct),
        "soli_auf_est": bool(soli_auf_est),
        "kist_satz": float(kist_satz),
        "abg_pct": float(abg_pct),
        "tfs_etf_pct": float(tfs_etf_pct),
        "tfs_s3_pct": float(tfs_s3_pct),
        "pauschbetrag": float(pauschbetrag),
        "erstattung_mon": int(erstattung_mon),
        "ter_pct": float(ter_pct),
        "av_geb_pct": float(av_geb_pct),
        "av_rf": float(av_rf),
        "etf_geb_pct": float(etf_geb_pct),
        "etf_ord_pct": float(etf_ord_pct),
        "s3_n_gamma_pct": float(s3_n_gamma_pct),
        "s3_n_stueck": float(s3_n_stueck),
        "s3_n_rf": float(s3_n_rf),
        "s3_b_alpha_pct": float(s3_b_alpha_pct),
        "s3_b_alpha_m": int(s3_b_alpha_m),
        "s3_b_alpha_dyn": bool(s3_b_alpha_dyn),
        "s3_b_beta_pct": float(s3_b_beta_pct),
        "s3_b_stueck": float(s3_b_stueck),
        "s3_b_gamma_pct": float(s3_b_gamma_pct),
        "s3_b_gamma_aus_pct": float(s3_b_gamma_aus_pct),
        "s3_b_auszahl_pct": float(s3_b_auszahl_pct),
        "s3_b_ter_override": bool(s3_b_ter_override),
        "s3_b_ter_pct": float(s3_b_ter_pct),
        "s3_b_rf": float(s3_b_rf),
        "excel_pfad": str(excel_pfad),
        "sheet_name": str(sheet_name),
        "skalierung": float(skalierung),
        "bereinige_spikes": bool(bereinige_spikes),
        "dividenden_pct": float(dividenden_pct),
        "ausz_modus_code": str(ausz_modus_code),
        "kombi_verrent_alter": int(kombi_verrent_alter),
        "leibrente_dyn_pct": float(leibrente_dyn_pct),
        "rentengarantie_j": int(rentengarantie_j),
        "altersanpassung_rf": bool(altersanpassung_rf),
        "verrentungsquote_pct": int(verrentungsquote_pct),
        "upload_sig": (upload_file.name, int(upload_file.size)) if upload_file is not None else None,
    }

    if "applied_cfg_v24" not in st.session_state:
        st.session_state["applied_cfg_v24"] = draft_cfg.copy()

    ist_manuell = update_mode.startswith("Manuell")
    if not ist_manuell:
        st.session_state["applied_cfg_v24"] = draft_cfg.copy()
        hat_offene_aenderungen = False
    else:
        hat_offene_aenderungen = (draft_cfg != st.session_state["applied_cfg_v24"])
        with sb_apply_slot.container():
            if st.button(
                "Änderungen übernehmen & neu berechnen",
                type="primary",
                key="sb_apply_top",
                use_container_width=True,
                disabled=not hat_offene_aenderungen,
            ):
                st.session_state["applied_cfg_v24"] = draft_cfg.copy()
                st.rerun()
            if hat_offene_aenderungen:
                st.caption("Offene Parameter-Änderungen – klicke oben zum Aktualisieren.")
            else:
                st.caption("Alle Berechnungen sind auf aktuellem Stand.")
        if hat_offene_aenderungen:
            if st.sidebar.button(
                "Änderungen übernehmen & neu berechnen",
                type="primary",
                key="sb_apply_bottom",
                use_container_width=True,
            ):
                st.session_state["applied_cfg_v24"] = draft_cfg.copy()
                st.rerun()

    cfg = st.session_state["applied_cfg_v24"]

    # Aktive (uebernommene) Simulationsvariablen aus cfg entpacken
    det_rendite_pct = cfg["det_rendite_pct"]
    boot_renten_alter = cfg["boot_renten_alter"]
    boot_start_alter = cfg["boot_start_alter"]
    boot_end_alter = cfg["boot_end_alter"]
    det_anspar_j = max(1, int(boot_renten_alter) - int(boot_start_alter))
    det_entn_j = max(5, int(boot_end_alter) - int(boot_renten_alter))
    boot_n_pfade = cfg["boot_n_pfade"]
    boot_stationaer = cfg["boot_stationaer"]
    boot_regime_kopplung = cfg["boot_regime_kopplung"]
    boot_block_m = cfg["boot_block_m"]
    boot_drift_daempfung_pct = cfg["boot_drift_daempfung_pct"]
    boot_startbew_pct = cfg["boot_startbew_pct"]
    boot_drift_unsich_pct = cfg["boot_drift_unsich_pct"]
    boot_mean_reversion = cfg["boot_mean_reversion"]
    boot_fx_aktiv = cfg["boot_fx_aktiv"]
    boot_fx_vola_pct = cfg["boot_fx_vola_pct"]
    boot_makro_kopplung = cfg["boot_makro_kopplung"]
    boot_stresstest = cfg["boot_stresstest"]
    boot_seed = cfg["boot_seed"]
    start_budget_real = cfg["start_budget_real"]
    ziel_entnahme_real = cfg["ziel_entnahme_real"]
    inflation_pct = cfg["inflation_pct"]
    dyn_spar_pct = cfg["dyn_spar_pct"]
    dyn_entn_pct = cfg["dyn_entn_pct"]
    dyn_foerd_pct = cfg["dyn_foerd_pct"]
    basiszins_pct = cfg["basiszins_pct"]
    anzahl_kinder = cfg["anzahl_kinder"]
    kinderzulage_pa = cfg["kinderzulage_pa"]
    kinderzulage_start_j = cfg["kinderzulage_start_j"]
    kinderzulage_dauer_j = cfg["kinderzulage_dauer_j"]
    aktien_einzahl_pct = cfg["aktien_einzahl_pct"]
    aktien_auszahl_pct = cfg["aktien_auszahl_pct"]
    tagesgeld_zins_pct = cfg["tagesgeld_zins_pct"]
    umsch_jahre_vor = cfg["umsch_jahre_vor"]
    umsch_schritte = cfg["umsch_schritte"]
    cf_rebalancing_etf = cfg["cf_rebalancing_etf"]
    vers_ablaufmanagement = cfg["vers_ablaufmanagement"]
    dyn_makro_aktiv = cfg["dyn_makro_aktiv"]
    prog_est_aktiv = cfg["prog_est_aktiv"]
    sonst_einkommen_real = cfg["sonst_einkommen_real"]
    reform_aktiv = cfg["reform_aktiv"]
    reform_ab_jahr = cfg["reform_ab_jahr"]
    reform_abg_pct = cfg["reform_abg_pct"]
    reform_est_zuschlag_pct = cfg["reform_est_zuschlag_pct"]
    st_anspar_pct = cfg["st_anspar_pct"]
    st_alter_pct = cfg["st_alter_pct"]
    soli_auf_est = cfg["soli_auf_est"]
    kist_satz = cfg["kist_satz"]
    abg_pct = cfg["abg_pct"]
    tfs_etf_pct = cfg["tfs_etf_pct"]
    tfs_s3_pct = cfg["tfs_s3_pct"]
    pauschbetrag = cfg["pauschbetrag"]
    erstattung_mon = cfg["erstattung_mon"]
    ter_pct = cfg["ter_pct"]
    av_geb_pct = cfg["av_geb_pct"]
    av_rf = cfg["av_rf"]
    etf_geb_pct = cfg["etf_geb_pct"]
    etf_ord_pct = cfg["etf_ord_pct"]
    s3_n_gamma_pct = cfg["s3_n_gamma_pct"]
    s3_n_stueck = cfg["s3_n_stueck"]
    s3_n_rf = cfg["s3_n_rf"]
    s3_b_alpha_pct = cfg["s3_b_alpha_pct"]
    s3_b_alpha_m = cfg["s3_b_alpha_m"]
    s3_b_alpha_dyn = cfg["s3_b_alpha_dyn"]
    s3_b_beta_pct = cfg["s3_b_beta_pct"]
    s3_b_stueck = cfg["s3_b_stueck"]
    s3_b_gamma_pct = cfg["s3_b_gamma_pct"]
    s3_b_gamma_aus_pct = cfg["s3_b_gamma_aus_pct"]
    s3_b_auszahl_pct = cfg["s3_b_auszahl_pct"]
    s3_b_ter_override = cfg["s3_b_ter_override"]
    s3_b_ter_pct = cfg["s3_b_ter_pct"]
    s3_b_rf = cfg["s3_b_rf"]
    excel_pfad = cfg["excel_pfad"]
    sheet_name = cfg["sheet_name"]
    skalierung = cfg["skalierung"]
    bereinige_spikes = cfg["bereinige_spikes"]
    dividenden_pct = cfg["dividenden_pct"]
    ausz_modus_code = cfg["ausz_modus_code"]
    kombi_verrent_alter = cfg["kombi_verrent_alter"]
    leibrente_dyn_pct = cfg["leibrente_dyn_pct"]
    rentengarantie_j = cfg["rentengarantie_j"]
    altersanpassung_rf = cfg["altersanpassung_rf"]
    verrentungsquote_pct = cfg["verrentungsquote_pct"]

    auszahlung = AuszahlungsOptionen(
        modus=ausz_modus_code,
        kombi_verrentung_alter=int(kombi_verrent_alter),
        leibrente_dynamik_pa=leibrente_dyn_pct / 100.0,
        rentengarantiezeit_jahre=int(rentengarantie_j),
        altersanpassung_rf_aktiv=bool(altersanpassung_rf),
        verrentungsquote=float(verrentungsquote_pct) / 100.0,
    )

    makro = MakroParameter(
        inflation_pa=inflation_pct / 100.0,
        dynamik_sparrate_pa=dyn_spar_pct / 100.0,
        dynamik_entnahme_pa=dyn_entn_pct / 100.0,
        dynamik_foerdergrenze_pa=dyn_foerd_pct / 100.0,
        basiszins_vorabpauschale_pa=basiszins_pct / 100.0,
        dividendenrendite_pa=dividenden_pct / 100.0,
        dynamische_makro_zyklen=bool(dyn_makro_aktiv),
        anzahl_kinder=int(anzahl_kinder),
        kinderzulage_pa=float(kinderzulage_pa),
        kinderzulage_start_jahr=int(kinderzulage_start_j),
        kinderzulage_dauer_jahre=int(kinderzulage_dauer_j),
    )
    allokation = PortfolioAllokation(
        aktienquote_einzahl=aktien_einzahl_pct / 100.0,
        aktienquote_auszahl=aktien_auszahl_pct / 100.0,
        tagesgeld_zins_pa=tagesgeld_zins_pct / 100.0,
        umschichtung_jahre_vor_rente=int(umsch_jahre_vor),
        umschichtung_schritte=int(umsch_schritte),
        cashflow_rebalancing_etf=bool(cf_rebalancing_etf),
        versicherung_ablaufmanagement=bool(vers_ablaufmanagement),
    )
    kalibrierung = BootstrapKalibrierung(
        stationaerer_block_bootstrap=bool(boot_stationaer),
        regime_kopplung_aktiv=bool(boot_regime_kopplung),
        drift_daempfung_pa=boot_drift_daempfung_pct / 100.0,
        startbewertung_normalisierung_pa=boot_startbew_pct / 100.0,
        drift_unsicherheit_pa=boot_drift_unsich_pct / 100.0,
        geschichteter_drift=True,
        mean_reversion_aktiv=bool(boot_mean_reversion),
        fx_risiko_aktiv=bool(boot_fx_aktiv),
        fx_vola_pa=boot_fx_vola_pct / 100.0,
        makro_aktien_kopplung=bool(boot_makro_kopplung),
        rentenstart_stresstest=str(boot_stresstest),
    )
    steuer = SteuerParameter(
        steuersatz_anspar=st_anspar_pct / 100.0,
        steuersatz_alter=st_alter_pct / 100.0,
        soli_auf_est=soli_auf_est,
        kirchensteuer_satz=kist_satz,
        abgeltungssteuer=abg_pct / 100.0,
        teilfreistellung_depot=tfs_etf_pct / 100.0,
        teilfreistellung_schicht3=tfs_s3_pct / 100.0,
        sparer_pauschbetrag_pa=float(pauschbetrag),
        steuererstattung_monat=int(erstattung_mon),
        progressiver_est_tarif=bool(prog_est_aktiv),
        sonstiges_einkommen_alter_real=float(sonst_einkommen_real),
        steuerreform_aktiv=bool(reform_aktiv),
        steuerreform_ab_jahr=int(reform_ab_jahr),
        steuerreform_abg_neu=reform_abg_pct / 100.0,
        steuerreform_est_zuschlag=reform_est_zuschlag_pct / 100.0,
    )
    kosten = ProduktKosten(
        ter_pa=ter_pct / 100.0,
        av_depotgebuehr_pa=av_geb_pct / 100.0,
        etf_depotgebuehr_pa=etf_geb_pct / 100.0,
        etf_ordergebuehr_quote=etf_ord_pct / 100.0,
        s3_netto_gamma_pa=s3_n_gamma_pct / 100.0,
        s3_netto_stueckkosten_pa=float(s3_n_stueck),
        s3_netto_rentenfaktor_10k=float(s3_n_rf),
        s3_brutto_alpha_quote=s3_b_alpha_pct / 100.0,
        s3_brutto_alpha_monate=int(s3_b_alpha_m),
        s3_brutto_alpha_auf_dynamik=bool(s3_b_alpha_dyn),
        s3_brutto_beta_quote=s3_b_beta_pct / 100.0,
        s3_brutto_stueckkosten_pa=float(s3_b_stueck),
        s3_brutto_gamma_pa=s3_b_gamma_pct / 100.0,
        s3_brutto_gamma_auszahl_pa=s3_b_gamma_aus_pct / 100.0,
        s3_brutto_auszahlkosten_quote=s3_b_auszahl_pct / 100.0,
        s3_brutto_ter_override_aktiv=bool(s3_b_ter_override),
        s3_brutto_ter_pa=s3_b_ter_pct / 100.0,
        s3_brutto_rentenfaktor_10k=float(s3_b_rf),
        av_rentenfaktor_10k=float(av_rf),
    )

    @st.cache_data(show_spinner="Lade historische Kursdaten...")
    def _c_load_path(pf: str, sh: str, sk: float, div: float, sp: bool):
        return lade_historische_kurse(pf, pf, sh, sk, div, sp)

    @st.cache_data(show_spinner="Berechne deterministischen Basisverlauf...")
    def _c_det(r_pa: float, aj: int, ej: int, sb: float, ze: float, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION):
        return berechne_deterministischen_basisverlauf(r_pa, aj, ej, sb, ze, ra, m, st_p, k_p, auszahlung=ausz)

    @st.cache_data(show_spinner="Berechne deterministischen Sparraten- und Rentenrechner...")
    def _c_det_calc(
        r_pa: float, aj: int, ej: int, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten,
        akt_spar: float, wunsch_r: float, ziel_rest: float, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_deterministischen_zielrechner(
            r_pa, aj, ej, ra, m, st_p, k_p, akt_spar, wunsch_r, ziel_rest, auszahlung=ausz
        )

    @st.cache_data(show_spinner="Löse Gleichung im Schnellrechner auf...")
    def _c_det_1ziel(
        zv: str, r_pa: float, sa: int, aj: int, ej: int, sp: float, rt: float, rs: float,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_det_schnellrechner_1ziel(zv, r_pa, sa, aj, ej, sp, rt, rs, m, st_p, k_p, ausz)

    @st.cache_data(show_spinner="Berechne Trade-off-Kurve für beide Zielgrößen...")
    def _c_det_2ziele(
        z1: str, z2: str, x_grid: Tuple[float, ...], r_pa: float, sa: int, aj: int, ej: int,
        sp: float, rt: float, rs: float,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_det_schnellrechner_2ziele(z1, z2, x_grid, r_pa, sa, aj, ej, sp, rt, rs, m, st_p, k_p, ausz)

    @st.cache_data(show_spinner="Berechne Tornado-Einflussanalyse...")
    def _c_tornado(
        r_pa: float, aj: int, ej: int, sb: float, ze: float, ra: int,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten,
        prod_a: str, prod_b: Optional[str] = None, ausz: AuszahlungsOptionen = AuszahlungsOptionen(), _v: str = CACHE_VERSION,
    ):
        return berechne_tornado_analyse(r_pa, aj, ej, sb, ze, ra, m, st_p, k_p, prod_a, prod_b, auszahlung=ausz)

    @st.cache_data(show_spinner="Berechne Vergleich Ewige Rente vs. Entnahmeplan...")
    def _c_leibrente_cmp(
        prod: str, r_pa: float, aj: int, ra: int, sb: float, ze: float,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_leibrente_vs_entnahme_vergleich(prod, r_pa, aj, ra, sb, ze, m, st_p, k_p, ausz, max_alter=105)

    @st.cache_data(show_spinner="Berechne Leibrenten- und Kapitalstock-Vergleich zwischen allen Produkten...")
    def _c_leibrente_prod_cmp(
        v_modus: str, r_pa: float, aj: int, ra: int, sb: float, ze: float,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_leibrente_produktvergleich(v_modus, r_pa, aj, ra, sb, ze, m, st_p, k_p, ausz, max_alter=105)

    @st.cache_data(show_spinner="Berechne Teil-Verrentungs-Vergleich (0 % bis 100 %)...")
    def _c_teilverrentung(
        prod: str, v_modus: str, r_pa: float, aj: int, ra: int, sb: float, ze: float,
        m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION,
    ):
        return berechne_teilverrentung_tradeoff(prod, v_modus, r_pa, aj, ra, sb, ze, m, st_p, k_p, ausz, max_alter=105)

    @st.cache_data(show_spinner="Berechne rollierende historische Zeitfenster...")
    def _c_roll(km: pd.Series, aj: int, ej: int, sm: int, sb: float, ze: float, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, allo: PortfolioAllokation, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION):
        return berechne_rollierende_analyse(km, aj, ej, sm, sb, ze, ra, m, st_p, k_p, allo, auszahlung=ausz)

    @st.cache_data(show_spinner="Berechne Block-Bootstrap-Pfade...")
    def _c_boot(km: pd.Series, sa: int, ra: int, ea: int, npf: int, bm: int, sb: float, ze: float, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, allo: PortfolioAllokation, kal: BootstrapKalibrierung, sd: int, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION):
        return berechne_bootstrap_analyse(km, sa, ra, ea, npf, bm, sb, ze, m, st_p, k_p, allo, kal, sd, auszahlung=ausz)

    @st.cache_data(show_spinner="Berechne Produkt-Sensitivitäten für die Dossiers...")
    def _c_dossier_sens(r_pa: float, aj: int, ej: int, sb: float, ze: float, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, allo: PortfolioAllokation, ausz: AuszahlungsOptionen, _v: str = CACHE_VERSION):
        return berechne_dossier_sensitivitaeten(r_pa, aj, ej, sb, ze, ra, m, st_p, k_p, allo, auszahlung=ausz)

    try:
        if upload_file is not None and cfg["upload_sig"] is not None:
            kurse_m, glitches, meta = lade_historische_kurse(
                upload_file, upload_file.name, sheet_name, skalierung, makro.dividendenrendite_pa, bereinige_spikes
            )
            quellen_name = upload_file.name
        else:
            kurse_m, glitches, meta = _c_load_path(
                excel_pfad, sheet_name, skalierung, makro.dividendenrendite_pa, bereinige_spikes
            )
            quellen_name = Path(excel_pfad).name
    except Exception as exc:
        st.error(f"Fehler beim Laden der Kursdatei: {exc}")
        st.info("Tipp: Lege die Excel-/CSV-Datei neben app.py ab oder lade sie links unter Experten-Parameter → Punkt 9 hoch.")
        st.stop()

    # --- KOPFBEREICH ---
    st.title("Altersvorsorge-Analyse-Suite")

    if ist_manuell and hat_offene_aenderungen:
        cm_1, cm_2 = st.columns([3.2, 1.2])
        cm_1.markdown(
            '<div class="step-card"><div class="step-title">Manueller Aktualisierungsmodus aktiv</div>'
            'Du hast Parameter in der Seitenleiste geändert. Die Auswertungen zeigen noch den letzten berechneten Stand, '
            'bis du die Änderungen übernimmst.</div>',
            unsafe_allow_html=True,
        )
        if cm_2.button("Änderungen übernehmen", type="primary", key="main_apply_btn", use_container_width=True):
            st.session_state["applied_cfg_v24"] = draft_cfg.copy()
            st.rerun()

    c_head1, c_head2 = st.columns([2.4, 1.2])
    c_head1.caption(
        f"Historische Datenbasis (Block-Bootstrap): {quellen_name} ({meta['min_datum']} bis {meta['max_datum']}, "
        f"Jahresrendite Kursindex: {meta['cagr_kurs_pct']:.2f} Prozent, mit Basis-Dividenden: {meta['cagr_pct']:.2f} Prozent)"
    )
    darstellung = c_head2.radio(
        "Globale Wertdarstellung (Grafiken und Tabellen)",
        ["Real (heutige Kaufkraft)", "Nominal (künftige Euro)"],
        horizontal=True,
        help=(
            "Real (empfohlen): Alle Euro-Beträge sind inflationsbereinigt in heutiger Kaufkraft – 2.000 Euro im Jahr 2067 kaufen also genauso viel wie 2.000 Euro heute.\n"
            "Nominal: Zeigt die tatsächlichen künftigen Euro-Zahlen auf dem Kontoauszug (durch Inflation optisch deutlich höher)."
        ),
    )
    is_real = darstellung.startswith("Real")
    unit_short = "real" if is_real else "nominal"
    hat_umsch = abs(allokation.aktienquote_einzahl - allokation.aktienquote_auszahl) > 1e-6
    plan_txt = beschreibe_umschichtungsplan(allokation)

    vq_b_str = f", {verrentungsquote_pct} % Quote" if verrentungsquote_pct < 100 else ""
    ausz_badge_txt = (
        f"Auszahlung: Leibrente ab {boot_renten_alter} (+{leibrente_dyn_pct:.1f} %{vq_b_str})".replace(".", ",")
        if ausz_modus_code == "leibrente"
        else (
            f"Auszahlung: Kombi (ab {kombi_verrent_alter}, +{leibrente_dyn_pct:.1f} %{vq_b_str})".replace(".", ",")
            if ausz_modus_code == "kombi"
            else "Auszahlung: Entnahmeplan"
        )
    )
    ausz_txt = beschreibe_auszahlungsmodus(auszahlung, int(boot_renten_alter))
    kinder_badge_txt = (
        f"Kinderzulage: {anzahl_kinder} Kind{'er' if anzahl_kinder > 1 else ''} ({_fmt_eur(anzahl_kinder * kinderzulage_pa)}/J., J. {kinderzulage_start_j}–{kinderzulage_start_j + kinderzulage_dauer_j - 1})"
        if anzahl_kinder > 0
        else "Kinderzulage: 0 Kinder"
    )
    badges = [
        (ausz_badge_txt, ausz_modus_code != "entnahmeplan"),
        (kinder_badge_txt, anzahl_kinder > 0),
        (f"Alters-Steuer: Progressiv § 32a" if prog_est_aktiv else f"Alters-Steuer: Flach {st_alter_pct:.0f} %", prog_est_aktiv),
        (f"Darstellung: {'Real (Kaufkraft)' if is_real else 'Nominal (€)'}", True),
    ]
    if reform_aktiv:
        badges.append((f"Steuerreform ab J. {reform_ab_jahr}", True))
    if not boot_stresstest.startswith("Kein"):
        badges.append((f"Stresstest: {boot_stresstest}", True))
    badge_html = "".join(f'<span class="status-badge {"active" if act else ""}">{txt}</span>' for txt, act in badges)
    st.markdown(f'<div class="badge-row">{badge_html}</div>', unsafe_allow_html=True)

    with st.expander("Schnell-Orientierung: Welcher Reiter beantwortet welche Frage? & Grundkonzepte in 60 Sekunden", expanded=False):
        render_doc_table(
            ["Reiter", "Kernfrage, die dieser Reiter beantwortet", "Aufbau (einheitlich in Reitern 1–3)"],
            [
                ("1. Deterministisch und Sensitivität", "Welches Produkt liegt bei fester Rendite vorn – und wie hängen Sparrate, Rente, Restvermögen & Laufzeiten zusammen?", "Gleichungs-Schnellrechner (1 oder 2 Zielgrößen) → 1. Überblick (Sparrate & Rente je Produkt + Gesamtbilanz) → 2. Produktvergleich → 3. Einzelprodukt & Tornado."),
                ("2. Leibrente vs. Entnahmeplan", "Lohnt sich eine lebenslang garantierte Rente (oder Kombi ab 75 / Teil-Verrentung) gegenüber flexiblem Entsparen?", "1. Überblick bis Alter 105 (Sparrate & Leibrente je Produkt + Gesamtbilanz) → 2. Produktvergleich (Kapitalstock & kum. Auszahlungen) → 3. Einzelprodukt (Break-even & Teil-Verrentung)."),
                ("3. Block-Bootstrap (Marktsimulation)", "Wie robust ist mein Plan über mein ganzes Lebensalter (z. B. 26 bis 100) inkl. Crash- und Langlebigkeitsrisiko?", "1. Überblick (Sparrate & Rente je Produkt P50/P10 + Gesamtbilanz) → 2. Produktvergleich (Kapitalstock, Schwankung & Pleiterisiko) → 3. Einzelprodukt (Zahlungsströme & Fan-Chart)."),
                ("4. Sparraten- und Rentenrechner", "Wie viel muss ich monatlich sparen für meine Wunschrente – bzw. welche Rente ist bei meiner Sparrate sicher?", "Vorwärts-/Rückwärtsrechnung über Lebensalter inkl. Umschichtungsphase + Risiko-Nutzen-Check (Entnahmeplan vs. Leibrente)."),
                ("5. Produkt-Dossiers & 6. Methodik", "Wie funktioniert jedes Produkt steuerlich im Detail – und welche Annahmen stecken hinter dem Modell?", "Nachschlagewerk mit Live-Rechenbeispielen (Vorabpauschale, 12/62-Regel, Ertragsanteil, Kinderzulage, HARF22)."),
            ],
            col_widths=["23%", "39%", "38%"],
        )
        _render_auszahlungs_konzeptkarten(int(boot_renten_alter), int(kombi_verrent_alter))

    # --- HAUPTREITER (6 EINHEITLICHE REITER – METHODE A TEMPORAER PAUSIERT FUER DURCHGAENGIGE ALTERS-ACHSEN) ---
    tab_det, tab_lr, tab_boot, tab_calc, tab_prod, tab_docs = st.tabs([
        "1. Deterministisch und Sensitivität",
        "2. Leibrente vs. Entnahmeplan",
        "3. Block-Bootstrap (Marktsimulation)",
        "4. Sparraten- und Rentenrechner",
        "5. Produkt-Dossiers",
        "6. Methodik und Limitationen",
    ])

    det_override_spar = st.session_state.get("det_override_spar", None)
    det_override_rente = st.session_state.get("det_override_rente", None)
    det_override_anspar = st.session_state.get("det_override_anspar", None)
    det_override_entn = st.session_state.get("det_override_entn", None)
    det_override_info = st.session_state.get("det_override_info", None)
    det_override_aktiv = any(v is not None for v in (det_override_spar, det_override_rente, det_override_anspar, det_override_entn))

    det_spar_tab1 = float(det_override_spar) if det_override_spar is not None else float(start_budget_real)
    det_rente_tab1 = float(det_override_rente) if det_override_rente is not None else float(ziel_entnahme_real)
    det_anspar_tab1 = int(det_override_anspar) if det_override_anspar is not None else int(det_anspar_j)
    det_entn_tab1 = int(det_override_entn) if det_override_entn is not None else int(det_entn_j)
    det_renten_alter_tab1 = int(boot_start_alter) + det_anspar_tab1
    det_end_alter_tab1 = det_renten_alter_tab1 + det_entn_tab1

    det_res, det_jahre_x = _c_det(
        det_rendite_pct / 100.0, det_anspar_tab1, det_entn_tab1,
        det_spar_tab1, det_rente_tab1, det_renten_alter_tab1,
        makro, steuer, kosten, auszahlung,
    )
    if det_override_aktiv:
        det_res_dossiers, det_jahre_x_dossiers = _c_det(
            det_rendite_pct / 100.0, det_anspar_j, det_entn_j,
            float(start_budget_real), float(ziel_entnahme_real), int(boot_renten_alter),
            makro, steuer, kosten, auszahlung,
        )
    else:
        det_res_dossiers, det_jahre_x_dossiers = det_res, det_jahre_x

    boot_data = _c_boot(
        kurse_m, int(boot_start_alter), int(boot_renten_alter), int(boot_end_alter),
        int(boot_n_pfade), int(boot_block_m), float(start_budget_real), float(ziel_entnahme_real),
        makro, steuer, kosten, allokation, kalibrierung, int(boot_seed), auszahlung,
    )

    # =========================================================================
    # REITER 1: DETERMINISTISCHER VERGLEICH, ZERLEGUNG, TORNADO & HEATMAP
    # =========================================================================
    with tab_det:
        infl_start = (1.0 + makro.inflation_pa) ** det_anspar_tab1
        infl_ende = (1.0 + makro.inflation_pa) ** (det_anspar_tab1 + det_entn_tab1)

        def _reset_det_override() -> None:
            for k_rm in (
                "det_override_spar", "det_override_rente", "det_override_anspar",
                "det_override_entn", "det_override_info",
                "sr_in_spar", "sr_in_rente", "sr_in_rest", "sr_in_anspar", "sr_in_entn",
                "sr_2z_pick__val", "sr_2z_pick__sl", "sr_2z_pick__ni",
            ):
                st.session_state.pop(k_rm, None)

        if det_override_aktiv:
            c_ov1, c_ov2 = st.columns([3.4, 1.0])
            c_ov1.markdown(
                f'<div class="step-card"><div class="step-title">Aktive Lösung aus dem Schnellrechner (gilt für diesen gesamten Reiter 1)</div>'
                f'Sparrate: <b>{_fmt_eur(det_spar_tab1)}/M. (real)</b> · '
                f'Rente: <b>{_fmt_eur(det_rente_tab1)}/M. (real)</b> · '
                f'Zeitraum: <b>Alter {boot_start_alter} → {det_renten_alter_tab1} → {det_end_alter_tab1}</b> '
                f'({det_anspar_tab1} J. Sparen / {det_entn_tab1} J. Rente)'
                + (f'<br>Grundlage: <b>{det_override_info}</b>' if det_override_info else '')
                + f'<br><span style="color:#94A3B8;font-size:0.84rem;">Seitenleiste unverändert: {_fmt_eur(start_budget_real)} Sparrate, {_fmt_eur(ziel_entnahme_real)} Rente, Alter {boot_start_alter}→{boot_renten_alter}→{boot_end_alter} (Reiter 2–5 nutzen weiter die Seitenleiste).</span></div>',
                unsafe_allow_html=True,
            )
            with c_ov2:
                if st.button("Seitenleiste wiederherstellen", key="det_override_reset_top", use_container_width=True):
                    _reset_det_override()
                    st.rerun()

        with st.expander("Schnellrechner: Gleichung nach 1 oder 2 Zielgrößen auflösen und für Reiter 1 setzen", expanded=det_override_aktiv):
            st.markdown(
                _guide_html(
                    "<b>So funktioniert der Gleichungs-Schnellrechner:</b> Deine Planung verbindet 5 Größen – "
                    "<b>Sparrate</b>, <b>Monatsrente</b>, <b>Ziel-Restvermögen</b>, <b>Anspardauer (Rentenbeginn)</b> und <b>Auszahlungsdauer (Rentenbezugszeit)</b>. "
                    "Wähle <b>1 Zielgröße</b> für eine eindeutige Lösung (z. B. Sparrate fest → maximale Rente, bei der das beste Produkt bis aufs Restvermögen durchhält) "
                    "oder <b>2 Zielgrößen</b> für eine Trade-off-Kurve mit wählbarem Zielpunkt."
                ),
                unsafe_allow_html=True,
            )

            c_sr_top1, c_sr_top2 = st.columns([1.85, 1.35])
            sr_anzahl_lbl = c_sr_top1.radio(
                "Nach wie vielen Zielgrößen soll aufgelöst werden?",
                ["1 Zielgröße (eindeutige Lösung)", "2 Zielgrößen (Trade-off-Kurve & Zielpunkt wählen)"],
                horizontal=True,
                key="sr_anzahl_ziele_v22",
                help=(
                    "1 Zielgröße: Du gibst 4 Größen fest vor; der Rechner löst exakt nach der 5. Größe für alle 5 Produkte auf.\n"
                    "2 Zielgrößen: Du gibst 3 Größen fest vor; der Rechner zeigt die Lösungskurve (Trade-off) zwischen beiden freien Größen für alle 5 Produkte und lässt dich einen konkreten Punkt für Reiter 1 übernehmen."
                ),
            )
            sr_ist_2ziele = sr_anzahl_lbl.startswith("2 Zielgrößen")

            ref_options = ["Bestes Produkt (automatisch)"] + STRATEGIEN_REIHENFOLGE
            sr_ref_auswahl = c_sr_top2.selectbox(
                "Referenzprodukt für Übernahme in Reiter 1",
                ref_options,
                index=0,
                key="sr_ref_prod_v22",
                help=(
                    "Bestes Produkt (automatisch): Übernimmt immer den Wert des Produkts, das dein Ziel am besten erfüllt "
                    "(höchste Monatsrente, niedrigste Sparrate, höchstes Restvermögen, längste Rentenbezugszeit oder frühester Rentenbeginn). "
                    "Alternativ kannst du ein konkretes Einzelprodukt als Maßstab wählen."
                ),
            )

            if not sr_ist_2ziele:
                sr_z1 = st.selectbox(
                    "Zielgröße (wonach soll aufgelöst werden?)",
                    SCHNELLRECHNER_VAR_ORDER,
                    index=0,
                    format_func=lambda k: SCHNELLRECHNER_VARS[k]["label"],
                    key="sr_ziel1_single_v22",
                    help=(
                        "Wähle die gesuchte Variable – alle anderen 4 Größen gibst du darunter fest vor:\n"
                        "• Monatliche Netto-Rente: Sparrate, Restvermögen & Zeiten fest → maximale Rente bis aufs Restvermögen.\n"
                        "• Start-Sparrate: Wunschrente, Restvermögen & Zeiten fest → benötigte monatliche Sparrate.\n"
                        "• Ziel-Restvermögen: Alle übrigen Größen fest → verbleibendes Netto-Kapital am Ende.\n"
                        "• Auszahlungsdauer / Rentenbezugszeit: Wie viele Jahre reicht das Geld bis aufs Restvermögen?\n"
                        "• Anspardauer bis Rentenbeginn: Nach wie vielen Sparjahren kannst du frühestens in Rente gehen?"
                    ),
                )
                sr_ziele_set = {sr_z1}
                sr_z2 = None
            else:
                cz1, cz2 = st.columns(2)
                sr_z1 = cz1.selectbox(
                    "Zielgröße 1 (X-Achse / frei auf der Kurve wählbar)",
                    SCHNELLRECHNER_VAR_ORDER,
                    index=1,  # Default: Sparrate auf X
                    format_func=lambda k: SCHNELLRECHNER_VARS[k]["label"],
                    key="sr_ziel1_pair_v22",
                    help="Erste freie Variable: wird auf der horizontalen Achse variiert; unten wählst du deinen Wunschwert für die Übernahme.",
                )
                z2_opts = [k for k in SCHNELLRECHNER_VAR_ORDER if k != sr_z1]
                sr_z2 = cz2.selectbox(
                    "Zielgröße 2 (Y-Achse / wird exakt aufgelöst)",
                    z2_opts,
                    index=0,  # Default: Rente auf Y
                    format_func=lambda k: SCHNELLRECHNER_VARS[k]["label"],
                    key="sr_ziel2_pair_v22",
                    help="Zweite freie Variable: wird für jeden Wert von Zielgröße 1 exakt über alle 5 Produkte berechnet.",
                )
                sr_ziele_set = {sr_z1, sr_z2}

            # --- 5-VARIABLEN-LEISTE: FESTE VORGABEN VS. AUFZULOESENDE ZIELGROESSE(N) ---
            c_v1, c_v2, c_v3, c_v4, c_v5 = st.columns(5)

            def _render_target_badge(col_obj: Any, var_key: str) -> None:
                is_second = (sr_ist_2ziele and var_key == sr_z2)
                lbl_txt = SCHNELLRECHNER_VARS[var_key]["kurz"]
                pill_txt = (
                    "Ziel 1 (X-Achse)"
                    if (sr_ist_2ziele and var_key == sr_z1)
                    else ("Ziel 2 (aufgelöst)" if is_second else "Wird aufgelöst")
                )
                tag_txt = "ZIEL 1" if (sr_ist_2ziele and var_key == sr_z1) else ("ZIEL 2" if is_second else "ZIEL")
                cls_extra = " sr-t2" if is_second else ""
                col_obj.markdown(
                    f'<div class="sr-target-wrap{cls_extra}">'
                    f'<div class="sr-target-lbl">{lbl_txt}</div>'
                    f'<div class="sr-target-pill"><span>{pill_txt}</span><span class="sr-target-tag">{tag_txt}</span></div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            if "sparrate" in sr_ziele_set:
                _render_target_badge(c_v1, "sparrate")
                sr_in_spar = float(det_spar_tab1)
            else:
                sr_in_spar = float(c_v1.number_input(
                    "Start-Sparrate (€/M., real)",
                    min_value=25, max_value=25000, value=int(round(det_spar_tab1)), step=25,
                    key="sr_in_spar",
                    help=SCHNELLRECHNER_VARS["sparrate"]["help"],
                ))

            if "rente" in sr_ziele_set:
                _render_target_badge(c_v2, "rente")
                sr_in_rente = float(det_rente_tab1)
            else:
                sr_in_rente = float(c_v2.number_input(
                    "Monatsrente (€/M., real)",
                    min_value=50, max_value=35000, value=int(round(det_rente_tab1)), step=50,
                    key="sr_in_rente",
                    help=SCHNELLRECHNER_VARS["rente"]["help"],
                ))

            if "rest" in sr_ziele_set:
                _render_target_badge(c_v3, "rest")
                sr_in_rest = 0.0
            else:
                sr_in_rest = float(c_v3.number_input(
                    "Ziel-Restvermögen (€, real)",
                    min_value=0, max_value=10000000, value=0, step=10000,
                    key="sr_in_rest",
                    help=SCHNELLRECHNER_VARS["rest"]["help"],
                ))

            if "anspar" in sr_ziele_set:
                _render_target_badge(c_v4, "anspar")
                sr_in_anspar = int(det_anspar_tab1)
            else:
                sr_in_anspar = int(c_v4.number_input(
                    "Anspardauer (Jahre)",
                    min_value=1, max_value=65, value=int(det_anspar_tab1), step=1,
                    key="sr_in_anspar",
                    help=SCHNELLRECHNER_VARS["anspar"]["help"],
                ))
                c_v4.caption(f"→ Rente ab Alter {int(boot_start_alter) + sr_in_anspar}")

            if "entnahme" in sr_ziele_set:
                _render_target_badge(c_v5, "entnahme")
                sr_in_entn = int(det_entn_tab1)
            else:
                sr_in_entn = int(c_v5.number_input(
                    "Auszahlungsdauer (Jahre)",
                    min_value=1, max_value=65, value=int(det_entn_tab1), step=1,
                    key="sr_in_entn",
                    help=SCHNELLRECHNER_VARS["entnahme"]["help"],
                ))
                if "anspar" not in sr_ziele_set:
                    c_v5.caption(f"→ Bis Alter {int(boot_start_alter) + sr_in_anspar + sr_in_entn}")

            # --- AUSWERTUNG: FALL A (1 ZIELGROESSE) VS. FALL B (2 ZIELGROESSEN) ---
            if not sr_ist_2ziele:
                res_1 = _c_det_1ziel(
                    sr_z1, det_rendite_pct / 100.0, int(boot_start_alter),
                    sr_in_anspar, sr_in_entn, sr_in_spar, sr_in_rente, sr_in_rest,
                    makro, steuer, kosten, auszahlung,
                )
                best_s_1 = res_1["best_strategie"]
                worst_s_1 = res_1["sorted_strats"][-1]
                ziel_prod_1 = best_s_1 if sr_ref_auswahl.startswith("Bestes Produkt") else sr_ref_auswahl
                d_ref_1 = res_1["ergebnisse"][ziel_prod_1]
                d_best_1 = res_1["ergebnisse"][best_s_1]
                d_worst_1 = res_1["ergebnisse"][worst_s_1]

                v_best_1 = d_best_1["wert_real"] if is_real else d_best_1["wert_nom"]
                v_worst_1 = d_worst_1["wert_real"] if is_real else d_worst_1["wert_nom"]
                v_ref_1 = d_ref_1["wert_real"] if is_real else d_ref_1["wert_nom"]
                v_m1 = SCHNELLRECHNER_VARS[sr_z1]
                einh_1 = v_m1["einheit_real"] if is_real else v_m1["einheit_nom"]

                if (v_best_1 is not None) and (v_worst_1 is not None):
                    abstand_1 = abs(v_best_1 - v_worst_1)
                    abstand_txt_1 = (
                        f"{_fmt_num(abstand_1, 1)} J. Unterschied zu {worst_s_1}"
                        if sr_z1 in ("entnahme", "anspar")
                        else f"{_fmt_eur(abstand_1)} Unterschied zu {worst_s_1}"
                    )
                else:
                    abstand_txt_1 = f"Vergleich zu {worst_s_1}"

                _render_kpi_grid([
                    (
                        f"Bestes Produkt ({v_m1['kurz']}, {einh_1})",
                        _fmt_sr_val(sr_z1, v_best_1, int(boot_start_alter), d_best_1["renten_alter_eff"]),
                        f"{best_s_1} | {abstand_txt_1}",
                        True,
                    ),
                    (
                        f"Gewählte Übernahme-Referenz ({ziel_prod_1})",
                        _fmt_sr_val(sr_z1, v_ref_1, int(boot_start_alter), d_ref_1["renten_alter_eff"]),
                        d_ref_1["status"],
                        False,
                    ),
                    (
                        "Komplettes Szenario für Reiter 1",
                        f"Alter {boot_start_alter} → {d_ref_1['renten_alter_eff']} → {d_ref_1['end_alter_eff']}",
                        f"Sparrate: {_fmt_eur(d_ref_1['sparrate_eff'])}/M. | Rente: {_fmt_eur(d_ref_1['rente_eff'])}/M. | Rest: {_fmt_eur(d_ref_1['rest_eff_real'])} real",
                        False,
                    ),
                ])

                # Referenzlinie im Balkendiagramm (aktueller Wert aus Seitenleiste)
                ref_line_map = {
                    "rente": (float(ziel_entnahme_real) if is_real else float(ziel_entnahme_real) * ((1.0 + makro.inflation_pa) ** sr_in_anspar), f"Seitenleiste: {_fmt_eur(ziel_entnahme_real)} real"),
                    "sparrate": (float(start_budget_real), f"Seitenleiste: {_fmt_eur(start_budget_real)}/M."),
                    "entnahme": (float(det_entn_j), f"Seitenleiste: {det_entn_j} J."),
                    "anspar": (float(det_anspar_j), f"Seitenleiste: {det_anspar_j} J."),
                    "rest": (None, ""),
                }
                rl_val, rl_lbl = ref_line_map[sr_z1]

                st.plotly_chart(
                    plot_schnellrechner_1ziel_plotly(res_1, is_real, ref_linie_val=rl_val, ref_linie_lbl=rl_lbl),
                    use_container_width=True, config=PLOTLY_CONFIG, theme=None,
                )

                sr_can_apply_1 = bool(d_ref_1["erreichbar"] and d_ref_1["wert_real"] is not None)
                btn_lbl_1 = (
                    f"Lösung übernehmen ({ziel_prod_1}: {_fmt_eur(d_ref_1['sparrate_eff'])}/M. Sparen, "
                    f"{_fmt_eur(d_ref_1['rente_eff'])}/M. Rente, Alter {boot_start_alter}→{d_ref_1['renten_alter_eff']}→{d_ref_1['end_alter_eff']})"
                )
                dc_b1, dc_b2 = st.columns([2.4, 1.0])
                if dc_b1.button(btn_lbl_1, type="primary", key="det_quick_apply_1z", use_container_width=True, disabled=not sr_can_apply_1):
                    st.session_state["det_override_spar"] = float(round(d_ref_1["sparrate_eff"]))
                    st.session_state["det_override_rente"] = float(round(d_ref_1["rente_eff"]))
                    st.session_state["det_override_anspar"] = int(d_ref_1["anspar_eff"])
                    st.session_state["det_override_entn"] = int(d_ref_1["entnahme_eff"])
                    st.session_state["det_override_info"] = (
                        f"{ziel_prod_1} – aufgelöst nach {v_m1['kurz']} (Ziel-Rest {_fmt_eur(d_ref_1['rest_eff_real'])} real)"
                    )
                    for k_clr in ("sr_in_spar", "sr_in_rente", "sr_in_anspar", "sr_in_entn"):
                        st.session_state.pop(k_clr, None)
                    st.rerun()
                if dc_b2.button("Auf Seitenleiste zurücksetzen", key="det_quick_reset_1z", use_container_width=True, disabled=not det_override_aktiv):
                    _reset_det_override()
                    st.rerun()

                with st.expander(f"Ergebnis-Tabelle aller 5 Produkte ({v_m1['kurz']}, {darstellung})", expanded=False):
                    st.dataframe(res_1["df_real"] if is_real else res_1["df_nom"], use_container_width=True, hide_index=True)

            else:
                # --- FALL B: 2 ZIELGROESSEN (TRADE-OFF-KURVE + ZIELPUNKT-AUSWAHL) ---
                basis_map_2z = {
                    "sparrate": sr_in_spar,
                    "rente": sr_in_rente,
                    "rest": max(100_000.0, sr_in_rest),
                    "entnahme": float(sr_in_entn),
                    "anspar": float(sr_in_anspar),
                }
                x_grid_2z = tuple(_baue_2ziel_grid(sr_z1, basis_map_2z[sr_z1], int(boot_start_alter), sr_in_anspar))

                res_2 = _c_det_2ziele(
                    sr_z1, sr_z2, x_grid_2z,
                    det_rendite_pct / 100.0, int(boot_start_alter),
                    sr_in_anspar, sr_in_entn, sr_in_spar, sr_in_rente, sr_in_rest,
                    makro, steuer, kosten, auszahlung,
                )

                m1_2 = SCHNELLRECHNER_VARS[sr_z1]
                m2_2 = SCHNELLRECHNER_VARS[sr_z2]
                st.markdown(f"**Zielpunkt auf der Trade-off-Kurve auswählen ({m1_2['kurz']} → löst {m2_2['kurz']} auf):**")

                # Frei waehlbarer Zielpunkt fuer Zielgroesse 1 (mit exakter Live-Aufloesung von Zielgroesse 2)
                bounds_2z = {
                    "sparrate": (25, 15000, int(round(det_spar_tab1)), 25, 1, "€"),
                    "rente": (100, 25000, int(round(det_rente_tab1)), 50, 10, "€"),
                    "rest": (0, 2000000, 0, 25000, 5000, "€"),
                    "entnahme": (5, 65, int(det_entn_tab1), 1, 1, "J."),
                    "anspar": (5, 60, int(det_anspar_tab1), 1, 1, "J."),
                }
                b_lo, b_hi, b_def, b_st, b_ex, b_u = bounds_2z[sr_z1]
                chosen_x_val = float(_slider_mit_eingabe(
                    f"Wunschwert für Zielgröße 1: {m1_2['label']}",
                    b_lo, b_hi, b_def, b_st,
                    key=f"sr_2z_pick_{sr_z1}",
                    exact_step=b_ex, unit=b_u,
                    help_text=(
                        f"Wähle hier deinen konkreten Wunschwert für {m1_2['kurz']}. "
                        f"Der Rechner löst dafür live exakt {m2_2['kurz']} auf und markiert diesen Punkt mit einem gelben Stern in der Trade-off-Grafik."
                    ),
                ))

                # Exakte 1-Ziel-Aufloesung von sr_z2 exakt am gewaehlten Punkt chosen_x_val
                aj_pt = int(round(chosen_x_val)) if sr_z1 == "anspar" else sr_in_anspar
                ej_pt = int(round(chosen_x_val)) if sr_z1 == "entnahme" else sr_in_entn
                sp_pt = float(chosen_x_val) if sr_z1 == "sparrate" else sr_in_spar
                rt_pt = float(chosen_x_val) if sr_z1 == "rente" else sr_in_rente
                rs_pt = float(chosen_x_val) if sr_z1 == "rest" else sr_in_rest

                res_pt = _c_det_1ziel(
                    sr_z2, det_rendite_pct / 100.0, int(boot_start_alter),
                    aj_pt, ej_pt, sp_pt, rt_pt, rs_pt,
                    makro, steuer, kosten, auszahlung,
                )
                best_s_pt = res_pt["best_strategie"]
                ziel_prod_pt = best_s_pt if sr_ref_auswahl.startswith("Bestes Produkt") else sr_ref_auswahl
                d_pt = res_pt["ergebnisse"][ziel_prod_pt]
                y_pt_disp = d_pt["wert_real"] if is_real else d_pt["wert_nom"]

                _render_kpi_grid([
                    (
                        f"Gewählt: {m1_2['kurz']}",
                        _fmt_sr_val(sr_z1, chosen_x_val, int(boot_start_alter), d_pt["renten_alter_eff"]),
                        f"Frei auf der Trade-off-Kurve gewählt",
                        False,
                    ),
                    (
                        f"Aufgelöst: {m2_2['kurz']} ({ziel_prod_pt})",
                        _fmt_sr_val(sr_z2, y_pt_disp, int(boot_start_alter), d_pt["renten_alter_eff"]),
                        d_pt["status"],
                        True,
                    ),
                    (
                        "Komplettes Szenario für Reiter 1",
                        f"Alter {boot_start_alter} → {d_pt['renten_alter_eff']} → {d_pt['end_alter_eff']}",
                        f"Sparrate: {_fmt_eur(d_pt['sparrate_eff'])}/M. | Rente: {_fmt_eur(d_pt['rente_eff'])}/M. | Rest: {_fmt_eur(d_pt['rest_eff_real'])} real",
                        False,
                    ),
                ])

                st.plotly_chart(
                    plot_schnellrechner_2ziele_plotly(res_2, chosen_x_val, y_pt_disp, ziel_prod_pt, is_real),
                    use_container_width=True, config=PLOTLY_CONFIG, theme=None,
                )

                sr_can_apply_2 = bool(d_pt["erreichbar"] and d_pt["wert_real"] is not None)
                btn_lbl_2 = (
                    f"Zielpunkt übernehmen ({ziel_prod_pt}: {_fmt_eur(d_pt['sparrate_eff'])}/M. Sparen, "
                    f"{_fmt_eur(d_pt['rente_eff'])}/M. Rente, Alter {boot_start_alter}→{d_pt['renten_alter_eff']}→{d_pt['end_alter_eff']})"
                )
                dc_b1, dc_b2 = st.columns([2.4, 1.0])
                if dc_b1.button(btn_lbl_2, type="primary", key="det_quick_apply_2z", use_container_width=True, disabled=not sr_can_apply_2):
                    st.session_state["det_override_spar"] = float(round(d_pt["sparrate_eff"]))
                    st.session_state["det_override_rente"] = float(round(d_pt["rente_eff"]))
                    st.session_state["det_override_anspar"] = int(d_pt["anspar_eff"])
                    st.session_state["det_override_entn"] = int(d_pt["entnahme_eff"])
                    st.session_state["det_override_info"] = (
                        f"{ziel_prod_pt} – Trade-off {m1_2['kurz']} vs. {m2_2['kurz']} (Rest {_fmt_eur(d_pt['rest_eff_real'])} real)"
                    )
                    for k_clr in ("sr_in_spar", "sr_in_rente", "sr_in_anspar", "sr_in_entn"):
                        st.session_state.pop(k_clr, None)
                    st.rerun()
                if dc_b2.button("Auf Seitenleiste zurücksetzen", key="det_quick_reset_2z", use_container_width=True, disabled=not det_override_aktiv):
                    _reset_det_override()
                    st.rerun()

                with st.expander(f"Trade-off-Tabelle aller 5 Produkte ({m1_2['kurz']} → {m2_2['kurz']}, {darstellung})", expanded=False):
                    st.dataframe(res_2["df_real"] if is_real else res_2["df_nom"], use_container_width=True, hide_index=True)

        st.caption(
            f"Deterministische Referenz ({_fmt_num(det_rendite_pct, 2)} % p.a., {darstellung}): "
            f"Ziel-Rente {_fmt_eur(det_rente_tab1)}/M. real entspricht bei {_fmt_num(inflation_pct, 1)} % Inflation nominal "
            f"rund {_fmt_eur(det_rente_tab1 * infl_start)}/M. zu Rentenbeginn (Alter {det_renten_alter_tab1}) und "
            f"{_fmt_eur(det_rente_tab1 * infl_ende)}/M. am Ende (Alter {det_end_alter_tab1})."
        )

        # ---------------------------------------------------------------------
        # ABSCHNITT 1: AUF EINEN BLICK (SPARRATEN, RENTEN NACH PRODUKT & BILANZ)
        # ---------------------------------------------------------------------
        st.header(f"1. Auf einen Blick: Einzahlungen, Monatsrente & Gesamtbilanz ({darstellung})")
        cf_det_map = _baue_cf_map_aus_det(det_res, is_real)
        det_alter_axis = np.arange(int(boot_start_alter) + 1, int(det_end_alter_tab1) + 1, dtype=float)
        render_ueberblick_gesamtbilanz_block(
            cf_map=cf_det_map,
            x_ages=det_alter_axis,
            start_alter=int(boot_start_alter),
            renten_alter=int(det_renten_alter_tab1),
            anspar_j=det_anspar_tab1,
            wunsch_rente_real=det_rente_tab1,
            makro=makro,
            kontext_titel_scatter="Deterministisch: Monatliche Sparrate & ausgezahlte Netto-Rente nach Produkt",
            kontext_titel_bilanz="Deterministisch: Gesamtbilanz aller 5 Produkte (Was ging rein → Was geht raus)",
            kontext_sub=(
                f"Feste Rendite {_fmt_num(det_rendite_pct, 2)} % p.a. | Alter {boot_start_alter} → {det_renten_alter_tab1} → {det_end_alter_tab1} | "
                f"{ausz_badge_txt}"
            ),
            eckdaten_wert=f"Alter {boot_start_alter} → {det_renten_alter_tab1} → {det_end_alter_tab1}",
            eckdaten_sub=f"{det_anspar_tab1} J. Sparen + {det_entn_tab1} J. Rente | Feste Rendite {_fmt_num(det_rendite_pct, 2)} % p.a.",
            ausz_kurz_txt=ausz_badge_txt,
            is_real=is_real,
            key_prefix="tab1_ov",
            ist_median=False,
            kombi_alter=int(kombi_verrent_alter) if ausz_modus_code == "kombi" else None,
        )

        # ---------------------------------------------------------------------
        # ABSCHNITT 2: PRODUKTVERGLEICH ALLER 5 STRATEGIEN
        # ---------------------------------------------------------------------
        st.header(f"2. Produktvergleich aller 5 Strategien ({darstellung})")

        st.markdown("### 2.1 Entwicklung des Netto-Kapitalstocks im Lebensverlauf")
        st.markdown(
            _guide_html(
                "<b>Was zeigt diese Grafik?</b> Den sofort verfügbaren <b>Netto-Kapitalstock nach latenten Steuern</b> über dein gesamtes Lebensalter "
                "(blau hinterlegt = Einzahlphase, gelb = Auszahlphase). "
                "Bei aktivem Leibrenten- oder Kombi-Modus sinkt der liquide Kapitalstock am Verrentungstag planmäßig um den verrenteten Anteil – "
                "das ist der Kaufpreis für die lebenslange Rente, kein Kursverlust."
            ),
            unsafe_allow_html=True,
        )
        g_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
        order_det = sorted(det_res.keys(), key=lambda k: det_res[k][g_key], reverse=True)
        st.plotly_chart(
            plot_deterministischer_verlauf_plotly(
                det_res, det_jahre_x, det_anspar_tab1, det_rendite_pct / 100.0, is_real,
                start_alter=int(boot_start_alter),
            ),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        st.markdown("### 2.2 Steuern und direkte Produktkosten im Vergleich")
        st.markdown(
            _guide_html(
                "<b>Warum unterscheiden sich die Produkte?</b> Zeigt alle <b>direkten Kosten</b> (Abschluss-, Beitrags-, Stück- und Auszahlkosten) sowie "
                "<b>Steuern</b> (Vorabpauschale, laufende Zinssteuern, Auszahlungssteuern und latente Reststeuer) je Produkt. "
                "<i>Hinweis:</i> Prozentuale laufende Gebühren wie ETF-TER, Gamma oder Depotgebühr mindern direkt den Fondskurs."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_abzugszerlegung_plotly(det_res, is_real),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        with st.expander(f"Vollständige Ergebnis-Tabelle aller 5 Produkte anzeigen ({darstellung})", expanded=False):
            det_rows = []
            hat_kinder_det = any(det_res[s]["kinderzulagen_real"] > 1.0 for s in order_det)
            for s in order_det:
                r = det_res[s]
                lr_val = r["leibrente_real"] if is_real else r["leibrente_nom"]
                row_det: Dict[str, Any] = {
                    "Strategie": s,
                    f"Eigener Netto-Aufwand ({unit_short})": round(r["eigen_real"] if is_real else r["eigen_nom"]),
                    f"Grundzulage ({unit_short})": round(r["grundzulagen_real"] if is_real else r["grundzulagen_nom"]),
                }
                if hat_kinder_det:
                    row_det[f"Kinderzulage ({unit_short})"] = round(r["kinderzulagen_real"] if is_real else r["kinderzulagen_nom"])
                row_det.update({
                    f"Steuererstattungen ({unit_short})": round(r["erstattung_real"] if is_real else r["erstattung_nom"]),
                    f"Kapital zu Rentenbeginn nach Steuern ({unit_short})": round(r["rentenbeg_netto_real"] if is_real else r["rentenbeg_netto_nom"]),
                    f"Laufende Steuern Vorabpauschale/Zins ({unit_short})": round(r["vap_steuer_real"] if is_real else r["vap_steuer_nom"]),
                    f"Steuer in der Auszahlphase ({unit_short})": round(r["entn_steuer_real"] if is_real else r["entn_steuer_nom"]),
                    f"Kumulierte Netto-Auszahlungen ({unit_short})": round(r["kum_entn_real"] if is_real else r["kum_entn_nom"]),
                    f"Netto-Endvermögen am Laufzeitende ({unit_short})": round(r["rest_netto_real"] if is_real else r["rest_netto_nom"]),
                    f"Gesamtnutzen nach Steuern ({unit_short})": round(r[g_key]),
                    f"Start-Leibrente €/M. ({unit_short})": round(lr_val) if lr_val is not None else None,
                    "Status in der Auszahlphase": (
                        (
                            f"Lebenslange Leibrente ab Alter {r['verrentung_alter_eff']} (0 % Ausfall"
                            + (", Wunschrente voll gedeckt)" if r["wunschrente_unterdeckt_monat"] is None else ", zeitweise unter Wunschrente)")
                        )
                        if (r.get("ist_verrentet") and s != "Hybrid (Altersvorsorgedepot und ETF)" and auszahlung.verrentungsquote >= 0.999)
                        else (
                            "Teil-/AV-Leibrente + Entnahme stabil"
                            if (r.get("ist_verrentet") and r["erschoepft_monat"] is None)
                            else (
                                "Stabil über gesamte Dauer"
                                if r["erschoepft_monat"] is None
                                else f"Erschöpft nach {r['erschoepft_monat'] / 12:.1f} Jahren"
                            )
                        )
                    ),
                })
                det_rows.append(row_det)
            st.dataframe(pd.DataFrame(det_rows), use_container_width=True, hide_index=True)

        # ---------------------------------------------------------------------
        # ABSCHNITT 3: EINZELPRODUKT-DETAILBLICK (1 GEMEINSAMES DROPDOWN)
        # ---------------------------------------------------------------------
        st.header(f"3. Einzelprodukt-Detailblick: Zahlungsströme & Sensitivität ({darstellung})")
        det_detail_prod = st.selectbox(
            "Produkt für den Einzelprodukt-Detailblick wählen",
            STRATEGIEN_REIHENFOLGE,
            index=0,
            key="det_detail_prod_v19",
            help="Zeigt für genau dieses Produkt zuerst die genaue Aufteilung der monatlichen Einzahlungen (inkl. Grund-/Kinderzulage & Steuererstattungen) und Rente über das Lebensalter sowie darunter die größten Einflussfaktoren (Tornado).",
        )

        st.markdown(f"### 3.1 Monatliche Einzahlungen, Förderung und Rente im Lebensverlauf ({det_detail_prod})")
        render_einzelprodukt_cashflow_block(
            fd=cf_det_map[det_detail_prod],
            fokus_produkt=det_detail_prod,
            x_years=det_alter_axis,
            split_x=float(det_renten_alter_tab1) + 0.5,
            anspar_j=det_anspar_tab1,
            x_title="Lebensalter (Jahre)",
            kontext_titel="Zahlungsströme im Lebensverlauf (Rein vs. Raus)",
            kontext_sub=(
                f"Feste Rendite {_fmt_num(det_rendite_pct, 2)} % p.a. | Alter {boot_start_alter} → {det_renten_alter_tab1} → {det_end_alter_tab1} | "
                f"{ausz_badge_txt}"
            ),
            is_real=is_real,
            ist_median=False,
        )

        st.markdown("### 3.2 Sensitivität: Welche Stellschraube hat den größten Einfluss? (Tornado)")
        st.markdown(
            _guide_html(
                "<b>Wie liest man ein Tornado-Diagramm?</b> Jede Variable (Rendite, Steuersatz, Gebühr …) wird einzeln auf einen "
                "<b>niedrigeren Wert (blau)</b> und einen <b>höheren Wert (petrol)</b> gesetzt. Je breiter der Balken, desto stärker reagiert das Ergebnis."
            ),
            unsafe_allow_html=True,
        )
        tornado_modus = st.radio(
            "Tornado-Ansicht wählen",
            ["Einzelprodukt analysieren", "Zwei Produkte direkt vergleichen (A minus B)"],
            horizontal=True,
            key="det_tornado_mode_v20",
            help=(
                "Einzelprodukt: Zeigt, wie stark jeder Parameter das Gesamtergebnis des oben gewählten Produkts bewegt.\n"
                "Zwei Produkte vergleichen: Zeigt, welche Parameter den Abstand zwischen Produkt A und Produkt B vergrößern (+) oder zugunsten von Produkt B drehen (-)."
            ),
        )
        if tornado_modus.startswith("Einzelprodukt"):
            df_tornado_single = _c_tornado(
                det_rendite_pct / 100.0, det_anspar_tab1, det_entn_tab1,
                det_spar_tab1, det_rente_tab1, int(det_renten_alter_tab1),
                makro, steuer, kosten,
                prod_a=det_detail_prod, prod_b=None, ausz=auszahlung,
            )
            st.plotly_chart(
                plot_tornado_einfluss_plotly(df_tornado_single, det_detail_prod, is_real, produkt_b=None),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )
        else:
            c_cmp1, c_cmp2 = st.columns(2)
            cmp_prod_a = c_cmp1.selectbox(
                "Produkt A (Referenz)",
                STRATEGIEN_REIHENFOLGE,
                index=0,
                key="det_cmp_prod_a",
                help="Erstes Produkt im direkten Duell. Positive Ausschläge (+) im Tornado stärken dieses Produkt gegenüber Produkt B.",
            )
            cmp_prod_b = c_cmp2.selectbox(
                "Produkt B (Vergleichsprodukt)",
                STRATEGIEN_REIHENFOLGE,
                index=1,
                key="det_cmp_prod_b",
                help="Zweites Produkt im direkten Duell. Negative Ausschläge (-) im Tornado stärken dieses Produkt gegenüber Produkt A.",
            )
            if cmp_prod_a == cmp_prod_b:
                st.info("Bitte wähle zwei unterschiedliche Produkte für Produkt A und Produkt B aus.")
            else:
                val_a_base = det_res[cmp_prod_a][g_key]
                val_b_base = det_res[cmp_prod_b][g_key]
                diff_ab = val_a_base - val_b_base
                fuehrend = cmp_prod_a if diff_ab >= 0 else cmp_prod_b
                diff_ab_str = f"{diff_ab:+,.0f} Euro".replace(",", ".")
                st.markdown(
                    f'<div class="info-panel"><b>Aktueller Basis-Vergleich ({darstellung}):</b> '
                    f'<b>{cmp_prod_a}</b> ({_fmt_eur(val_a_base)}) minus <b>{cmp_prod_b}</b> ({_fmt_eur(val_b_base)}) '
                    f'= <b>{diff_ab_str}</b> (aktuell vorn: <b>{fuehrend}</b>).</div>',
                    unsafe_allow_html=True,
                )
                df_tornado_cmp = _c_tornado(
                    det_rendite_pct / 100.0, det_anspar_tab1, det_entn_tab1,
                    det_spar_tab1, det_rente_tab1, int(det_renten_alter_tab1),
                    makro, steuer, kosten,
                    prod_a=cmp_prod_a, prod_b=cmp_prod_b, ausz=auszahlung,
                )
                st.plotly_chart(
                    plot_tornado_einfluss_plotly(df_tornado_cmp, cmp_prod_a, is_real, produkt_b=cmp_prod_b),
                    use_container_width=True, config=PLOTLY_CONFIG, theme=None,
                )

    # =========================================================================
    # REITER 2: LEIBRENTE VS. ENTNAHMEPLAN (EWIGE RENTE, KOMBI, TEIL-VERRENTUNG)
    # =========================================================================
    with tab_lr:
        _render_auszahlungs_konzeptkarten(int(boot_renten_alter), int(kombi_verrent_alter))

        c_lp1, c_lp2 = st.columns([2.2, 1.2])
        lr_prod_modus = c_lp1.radio(
            "Verrentungsmodell für diesen Reiter",
            ["leibrente", "kombi"],
            index=1 if ausz_modus_code == "kombi" else 0,
            format_func=lambda k: (
                f"Sofortige Leibrente ab Alter {boot_renten_alter}"
                if k == "leibrente"
                else f"Kombi-Rente (Entnahmeplan bis Alter {kombi_verrent_alter}, dann Leibrente)"
            ),
            horizontal=True,
            key="det_lr_prod_modus",
            help=(
                "Wählt, welches Verrentungskonzept in diesem Reiter verglichen wird:\n"
                "• Sofortige Leibrente: Verrentung direkt zum Renteneintritt (sofort 0 % Börsenrisiko auf den verrenteten Teil).\n"
                "• Kombi-Rente: Erst flexibler Entnahmeplan am Aktienmarkt, danach späte Verrentung (höherer Rentenfaktor und günstigerer Ertragsanteil nach § 22 EStG)."
            ),
        )
        lr_mit_etf_ref = c_lp2.checkbox(
            "Freies ETF-Depot als Entnahmeplan-Referenz zeigen",
            value=True,
            key="det_lr_prod_etf_ref",
            help="Blendet das freie ETF-Depot (ohne integrierte Leibrente, reiner Kapitalverzehr) als Vergleichslinie in den Produktvergleichs-Grafiken ein.",
        )

        with st.expander("Vertiefung: Formel, Steuern (§ 22 EStG) und Kapitalanlage je Produkt bei Verrentung", expanded=False):
            _render_two_col_cards(
                "Woran bemisst sich die Höhe deiner Leibrente?",
                [
                    "<b>Grundformel:</b> <code>Brutto-Monatsrente = (Verrentetes Guthaben / 10.000 €) × Rentenfaktor</code>.",
                    "<b>Rentenfaktor & Verrentungsalter:</b> Je später du verrentest (z. B. Kombi-Rente ab Alter 75 statt 67), desto kürzer die statistische Restlebenserwartung – der Rentenfaktor steigt aktuariell deutlich an.",
                    "<b>Rentendynamik / Überschüsse:</b> 0 % = rein nominal garantiert (real sinkende Kaufkraft durch Inflation); 1,5–2,0 % = vorsichtige Teil-/Volldynamik durch laufende Überschüsse.",
                    "<b>Rentengarantiezeit (z. B. 10 Jahre):</b> Schützt Hinterbliebene bei frühem Tod nach Verrentung; danach endet die Zahlung.",
                ],
                "Wie ist das Kapital angelegt – und was gilt steuerlich?",
                [
                    "<b>Kapitalanlage:</b> Der verrentete Teil verlässt den Aktien-ETF und liegt im konservativen <b>Sicherungsvermögen (Deckungsstock)</b> des Versicherers (0 % Kursrisiko, aber niedrigere interne Rendite). Bei <b>Teil-Verrentung (&lt; 100 %)</b> oder im <b>Hybrid-Modell</b> arbeitet der nicht verrentete Teil am Kapitalmarkt weiter.",
                    "<b>Steuern Schicht 3 (Nettopolice &amp; HARF22 klassisch):</b> Nur der günstige <b>Ertragsanteil (§ 22 EStG)</b> ist steuerpflichtig – <b>17 %</b> bei Alter 67, nur <b>11 %</b> bei Alter 75, <b>8 %</b> bei Alter 80!",
                    "<b>Steuern AV-Depot &amp; Hybrid:</b> Geförderter AV-Kern wird zu <b>100 % nachgelagert</b> mit persönlicher ESt besteuert; ungeförderte AV-Anteile nutzen den günstigen Ertragsanteil.",
                    "<b>Warum hat Hybrid im Kombi-Modus trotzdem eine Pleitequote &gt; 0 %?</b> Die AV-Leibrente läuft lebenslang sicher (0 % Ausfall) – die Pleitequote misst nur, ob der <i>freie ETF-Zusatztopf</i> die Lücke bis zur vollen Wunschrente dauerhaft schließen kann.",
                ],
                right_accent="card-blue",
            )
            render_doc_table(
                ["Produkt", "Leibrente möglich?", "Kapitalanlage ab Verrentung", "Steuer auf die Leibrente"],
                [
                    ("Hybrid (AV-Depot + ETF)", "Teilweise (AV-Kern)", "AV-Kern im Sicherungsvermögen; freies ETF-Depot bleibt im Kapitalmarkt (ETF/Tagesgeld).", "AV-Kern: 100 % ESt; freies ETF-Depot bleibt im Entnahmeplan (Abgeltungssteuer nach 30 % TFS)."),
                    ("Freies ETF-Depot", "Nein (nur externe Sofortrente)", "Bleibt zu 100 % am Kapitalmarkt investiert – volle Liquidität und Vererbbarkeit.", "Reguläre Abgeltungssteuer auf Kursgewinne (bei externer Sofortrente Ertragsanteil § 22 EStG)."),
                    ("Altersvorsorgedepot komplett", "Ja (Pflichtoption ab 2027)", "Verrenteter Anteil wechselt ins Sicherungsvermögen; bei Teil-Verrentung bleibt Rest im ETF.", "Gefördert: 100 % ESt; ungefördert: Ertragsanteil (§ 22 EStG)."),
                    ("Schicht 3 Nettopolice", f"Ja (Faktor {_fmt_num(kosten.s3_netto_rentenfaktor_10k, 1)} €)", "Klassisch 100 % Sicherungsvermögen (0 % Kursrisiko); bei Teil-Verrentung bleibt Rest im ETF.", f"Ertragsanteil § 22 EStG ({_fmt_pct(ertragsanteil_fuer_alter(int(boot_renten_alter)), 0)} bei Alter {boot_renten_alter}, {_fmt_pct(ertragsanteil_fuer_alter(int(kombi_verrent_alter)), 0)} bei Alter {kombi_verrent_alter})."),
                    ("HARF22 Bruttopolice", f"Ja (Faktor {_fmt_num(kosten.s3_brutto_rentenfaktor_10k, 1)} €)", "Klassisch: Sicherungsvermögen (Faktor 21,00 €); bei 50 % Fondsbezug Faktor halbiert (10,50 €).", "Klassisch: Ertragsanteil § 22 EStG; bei 50 % Fondsbezug anfangs 12/62-Regel statt Ertragsanteil."),
                ],
                col_widths=["22%", "16%", "32%", "30%"],
            )

        prod_cmp = _c_leibrente_prod_cmp(
            lr_prod_modus,
            det_rendite_pct / 100.0,
            det_anspar_j,
            int(boot_renten_alter),
            float(start_budget_real),
            float(ziel_entnahme_real),
            makro,
            steuer,
            kosten,
            auszahlung,
        )

        # ---------------------------------------------------------------------
        # ABSCHNITT 1: AUF EINEN BLICK (SPARRATEN, LEIBRENTE NACH PRODUKT & BILANZ)
        # ---------------------------------------------------------------------
        cf_lr_map = _baue_cf_map_aus_det(prod_cmp["strategien"], is_real)
        lr_alter_axis = np.arange(
            int(prod_cmp["start_alter_eff"]) + 1,
            int(prod_cmp["max_alter"]) + 1,
            dtype=float,
        )
        lr_mod_kurz = (
            f"Leibrente ab Alter {boot_renten_alter}"
            if lr_prod_modus == "leibrente"
            else f"Kombi-Rente ab Alter {kombi_verrent_alter}"
        )
        lr_lbl_map = {s: _leibrente_prod_label(s, prod_cmp["modus"], prod_cmp["kombi_alter"]) for s in STRATEGIEN_REIHENFOLGE}

        st.header(f"1. Auf einen Blick: Einzahlungen, Monatsrente & Gesamtbilanz ({lr_mod_kurz}, {darstellung})")
        render_ueberblick_gesamtbilanz_block(
            cf_map=cf_lr_map,
            x_ages=lr_alter_axis,
            start_alter=int(prod_cmp["start_alter_eff"]),
            renten_alter=int(prod_cmp["renten_alter"]),
            anspar_j=int(prod_cmp["anspar_jahre"]),
            wunsch_rente_real=float(ziel_entnahme_real),
            makro=makro,
            kontext_titel_scatter=f"Leibrenten-Vergleich ({lr_mod_kurz}): Monatliche Sparrate & ausgezahlte Netto-Rente bis Alter 105",
            kontext_titel_bilanz=f"Leibrenten-Vergleich ({lr_mod_kurz}): Gesamtbilanz bis Alter 105 (Was ging rein → Was geht raus)",
            kontext_sub=(
                f"Feste Rendite {_fmt_num(det_rendite_pct, 2)} % p.a. | Verrentungsquote: {verrentungsquote_pct} % | "
                f"Rentendynamik: {_fmt_num(leibrente_dyn_pct, 2)} % p.a."
            ),
            eckdaten_wert=f"Alter {prod_cmp['start_alter_eff']} → {prod_cmp['renten_alter']} → {prod_cmp['max_alter']}",
            eckdaten_sub=f"{prod_cmp['anspar_jahre']} J. Sparen + {int(prod_cmp['max_alter']) - int(prod_cmp['renten_alter'])} J. Rente | {_fmt_num(det_rendite_pct, 2)} % p.a.",
            ausz_kurz_txt=f"{lr_mod_kurz}, {verrentungsquote_pct} % Quote, +{leibrente_dyn_pct:.1f} % Dynamik".replace(".", ","),
            is_real=is_real,
            key_prefix="tab2_lr_ov",
            ist_median=False,
            kombi_alter=int(prod_cmp["kombi_alter"]) if lr_prod_modus == "kombi" else None,
            mit_etf_ref=lr_mit_etf_ref,
            produkt_labels=lr_lbl_map,
        )

        # ---------------------------------------------------------------------
        # ABSCHNITT 2: PRODUKTVERGLEICH ALLER 5 STRATEGIEN
        # ---------------------------------------------------------------------
        st.header(f"2. Produktvergleich aller 5 Strategien bei Verrentung bis Alter 105 ({darstellung})")

        st.markdown("### 2.1 Verlauf des liquiden Netto-Kapitalstocks im Lebensverlauf")
        st.markdown(
            _guide_html(
                "<b>Wichtiges Verständnis:</b> Der plötzliche Rückgang am Verrentungstag ist <b>kein Crash</b>, sondern der Tausch "
                "des verrenteten Guthabens gegen die lebenslange Zahlungsgarantie. Bei <b>Hybrid</b> oder <b>Teil-Verrentung (&lt; 100 %)</b> "
                "bleibt der nicht verrentete Teil sichtbar im Kapitalmarkt und vererbbar."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_leibrente_kapitalstock_vergleich_plotly(prod_cmp, is_real),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        st.markdown("### 2.2 Kumulierte Netto-Auszahlungen bis Alter 105 im Produktvergleich")
        st.markdown(
            _guide_html(
                "<b>Summe aller Rentenzahlungen:</b> Zeigt, wie viel Netto-Rente jedes Produkt insgesamt bis zum jeweiligen Lebensalter "
                "auf dein Konto überwiesen hat (ohne Restkapital/Nachlass)."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_leibrente_kum_auszahlungen_plotly(prod_cmp, is_real, mit_etf_ref=lr_mit_etf_ref),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        with st.expander(f"Vollständige Kennzahlen-Tabelle aller 5 Produkte ({lr_mod_kurz}, {darstellung})", expanded=False):
            prod_cmp_rows = []
            sd_all = prod_cmp["strategien"]
            for s in STRATEGIEN_REIHENFOLGE:
                d_s = sd_all[s]
                prod_cmp_rows.append({
                    "Produkt": _leibrente_prod_label(s, prod_cmp["modus"], prod_cmp["kombi_alter"]),
                    f"Start-Rente ({'real' if is_real else 'nominal'}, €/M.)": round(d_s["start_rente_real" if is_real else "start_rente_nom"]),
                    f"Monatsrente Alter 85 ({unit_short}, €/M.)": round(d_s["rente_85_real" if is_real else "rente_85_nom"]),
                    f"Kum. Auszahlungen bis 90 ({unit_short})": round(d_s["ausz_90_real" if is_real else "ausz_90_nom"]),
                    f"Kum. Auszahlungen bis 100 ({unit_short})": round(d_s["ausz_100_real" if is_real else "ausz_100_nom"]),
                    f"Erwartete Auszahlungen Sterbetafel ({unit_short})": round(d_s["ew_ausz_real" if is_real else "ew_ausz_nom"]),
                    f"Erwartungsnutzen inkl. Nachlass/Gar. ({unit_short})": round(d_s["ew_ges_real" if is_real else "ew_ges_nom"]),
                })
            st.dataframe(pd.DataFrame(prod_cmp_rows), use_container_width=True, hide_index=True)

        # ---------------------------------------------------------------------
        # ABSCHNITT 3: EINZELPRODUKT-DETAILBLICK (1 GEMEINSAMES DROPDOWN)
        # ---------------------------------------------------------------------
        st.header(f"3. Einzelprodukt-Detailblick: Zahlungsströme, Break-even & Teil-Verrentung ({darstellung})")
        verrentbare_produkte = [
            "Schicht 3 Nettopolice",
            "Altersvorsorgedepot komplett",
            "Hybrid (Altersvorsorgedepot und ETF)",
            "HARF22 Bruttopolice",
        ]
        lr_cmp_prod = st.selectbox(
            "Verrentbares Produkt für den Einzelprodukt-Detailblick wählen",
            verrentbare_produkte,
            index=0,
            key="det_lr_cmp_prod",
            help=(
                "Zeigt für genau dieses Produkt zuerst die detaillierten Zahlungsströme (Einzahlungen, Förderung & Rente) und darunter "
                "den Break-even-Vergleich (Entnahmeplan vs. Leibrente vs. Kombi-Rente) inklusive Teil-Verrentung (0–100 %)."
            ),
        )

        st.markdown(f"### 3.1 Monatliche Einzahlungen, Förderung und Rente im Lebensverlauf ({lr_cmp_prod})")
        render_einzelprodukt_cashflow_block(
            fd=cf_lr_map[lr_cmp_prod],
            fokus_produkt=lr_cmp_prod,
            x_years=lr_alter_axis,
            split_x=float(prod_cmp["renten_alter"]) + 0.5,
            anspar_j=int(prod_cmp["anspar_jahre"]),
            x_title="Lebensalter (Jahre)",
            kontext_titel=f"Zahlungsströme im Lebensverlauf ({lr_mod_kurz})",
            kontext_sub=(
                f"Feste Rendite {_fmt_num(det_rendite_pct, 2)} % p.a. | {verrentungsquote_pct} % Quote | "
                f"Dynamik {_fmt_num(leibrente_dyn_pct, 1)} % p.a."
            ),
            is_real=is_real,
            ist_median=False,
        )

        st.markdown(f"### 3.2 Break-even & Sterbetafel: Entnahmeplan vs. Leibrente vs. Kombi ({lr_cmp_prod})")
        cmp_data = _c_leibrente_cmp(
            lr_cmp_prod,
            det_rendite_pct / 100.0,
            det_anspar_j,
            int(boot_renten_alter),
            float(start_budget_real),
            float(ziel_entnahme_real),
            makro,
            steuer,
            kosten,
            auszahlung,
        )
        be_now = cmp_data["breakeven_real"] if is_real else cmp_data["breakeven_nom"]
        erg_cmp = cmp_data["ergebnisse"]
        d_entn = erg_cmp[cmp_data["lbl_entn"]]
        d_lr = erg_cmp[cmp_data["lbl_lr"]]
        d_kb = erg_cmp[cmp_data["lbl_kombi"]]

        be_ausz_txt = f"Alter {be_now['lr_ausz']}" if be_now["lr_ausz"] is not None else "Nicht bis 105"
        be_ges_txt = f"Alter {be_now['lr_ges']}" if be_now["lr_ges"] is not None else "Nicht bis 105"
        ew_k = "ew_ges_real" if is_real else "ew_ges_nom"
        sr_k = "start_rente_real" if is_real else "start_rente_nom"

        _render_kpi_grid([
            (
                f"Start-Leibrente ({'real' if is_real else 'nominal'})",
                f"{_fmt_eur(d_lr[sr_k])}/Monat",
                f"Dynamik {_fmt_pct(auszahlung.leibrente_dynamik_pa, 1)} p.a. | Alter 85: {_fmt_eur(d_lr['rente_85_real' if is_real else 'rente_85_nom'])}/M.",
                False,
            ),
            (
                "Break-even Leibrente (reine Auszahlungen)",
                be_ausz_txt,
                f"Kombi-Break-even: {'Alter ' + str(be_now['kombi_ausz']) if be_now['kombi_ausz'] is not None else 'Nicht bis 105'} (gegen Entnahmeplan)",
                False,
            ),
            (
                "Break-even inkl. Nachlass & Garantiezeit",
                be_ges_txt,
                f"Berücksichtigt {auszahlung.rentengarantiezeit_jahre} J. Rentengarantiezeit vs. freies Restkapital",
                False,
            ),
            (
                f"Erwartungsnutzen nach Sterbetafel ({unit_short})",
                _fmt_eur(max(d_entn[ew_k], d_lr[ew_k], d_kb[ew_k])),
                f"Entnahmeplan: {_fmt_eur(d_entn[ew_k])} | Leibrente: {_fmt_eur(d_lr[ew_k])} | Kombi: {_fmt_eur(d_kb[ew_k])}",
                True,
            ),
        ])

        st.markdown(
            _guide_html(
                "<b>Break-even einfach erklärt:</b> Links siehst du, ab welchem Alter die <b>Leibrente (petrol)</b> oder "
                "<b>Kombi-Rente (blau)</b> mehr kumulierte Rente ausgezahlt hat als der <b>Entnahmeplan (gelb)</b>. "
                "Rechts zählt zusätzlich das <b>vererbbare Kapital bei Tod</b> (freies Restkapital bzw. Rest-Garantiezeit) mit."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_leibrente_breakeven_plotly(cmp_data, is_real),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        with st.expander(f"Alters-Tabelle mit Überlebenswahrscheinlichkeiten ({lr_cmp_prod}, {darstellung})", expanded=False):
            ms_alter = [a for a in [75, 80, 85, 90, 95, 100] if a > int(boot_renten_alter)]
            k_ausz_m = "kum_ausz_real" if is_real else "kum_ausz_nom"
            k_ges_m = "ges_tod_real" if is_real else "ges_tod_nom"
            cmp_rows = []
            for a_ms in ms_alter:
                idx_a = int(a_ms - int(boot_renten_alter))
                if 0 <= idx_a < len(cmp_data["alter_jahre"]):
                    cmp_rows.append({
                        "Erreichtes Alter": f"{a_ms} Jahre",
                        f"Überlebenswahrsch. ab {boot_renten_alter}": f"{cmp_data['surv_prob'][idx_a] * 100:.1f} %".replace(".", ","),
                        f"Entnahmeplan Auszahlungen ({unit_short})": round(d_entn[k_ausz_m][idx_a]),
                        f"Leibrente Auszahlungen ({unit_short})": round(d_lr[k_ausz_m][idx_a]),
                        f"Kombi Auszahlungen ({unit_short})": round(d_kb[k_ausz_m][idx_a]),
                        f"Entnahmeplan inkl. Nachlass ({unit_short})": round(d_entn[k_ges_m][idx_a]),
                        f"Leibrente inkl. Garantie ({unit_short})": round(d_lr[k_ges_m][idx_a]),
                        f"Kombi inkl. Nachlass/Gar. ({unit_short})": round(d_kb[k_ges_m][idx_a]),
                    })
            st.dataframe(pd.DataFrame(cmp_rows), use_container_width=True, hide_index=True)

        with st.expander(f"Vertiefung: Teil-Verrentung (0 % bis 100 %) – Sockelrente vs. Nachlass für {lr_cmp_prod}", expanded=False):
            st.markdown(
                _guide_html(
                    f"<b>Warum es kein Alles-oder-Nichts sein muss:</b> Über die <b>Teil-Verrentungsquote</b> (links unter Auszahlungsoptionen → Punkt 3) "
                    f"kannst du z. B. 50 % verrenten (feste lebenslange Sockelrente) und 50 % im ETF lassen (Rendite &amp; Nachlass). "
                    f"Beide Grafiken zeigen diesen Trade-off für <b>{lr_cmp_prod}</b> ({lr_mod_kurz})."
                ),
                unsafe_allow_html=True,
            )
            df_tv = _c_teilverrentung(
                lr_cmp_prod,
                lr_prod_modus,
                det_rendite_pct / 100.0,
                det_anspar_j,
                int(boot_renten_alter),
                float(start_budget_real),
                float(ziel_entnahme_real),
                makro,
                steuer,
                kosten,
                auszahlung,
            )
            st.plotly_chart(
                plot_teilverrentung_sockel_plotly(
                    df_tv, lr_cmp_prod, lr_prod_modus, int(kombi_verrent_alter), int(boot_renten_alter), is_real
                ),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )
            st.plotly_chart(
                plot_teilverrentung_kapital_ew_plotly(
                    df_tv, lr_cmp_prod, lr_prod_modus, int(kombi_verrent_alter), int(boot_renten_alter), is_real
                ),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )
            tv_disp = pd.DataFrame({
                "Verrentungsquote": df_tv["Quote_Label"],
                f"Garantierter Leibrenten-Sockel ({unit_short}, €/M.)": df_tv["Sockel_Real" if is_real else "Sockel_Nom"].round(0),
                f"Kum. Auszahlungen bis 90 ({unit_short})": df_tv["Kum90_Real" if is_real else "Kum90_Nom"].round(0),
                f"Vererbbares Kapital bei 90 ({unit_short})": df_tv["Rest90_Real" if is_real else "Rest90_Nom"].round(0),
                f"Erwartungsnutzen Sterbetafel ({unit_short})": df_tv["EW_Ges_Real" if is_real else "EW_Ges_Nom"].round(0),
            })
            st.dataframe(tv_disp, use_container_width=True, hide_index=True)

    # =========================================================================
    # REITER 3: BLOCK-BOOTSTRAP (MARKTSIMULATION UEBER DAS GESAMTE LEBENSALTER)
    # =========================================================================
    with tab_boot:
        diag = boot_data["diagnostik"]
        st.markdown(
            _step_html(
                f"Block-Bootstrap von Alter {boot_start_alter} bis {boot_end_alter} ({det_anspar_j} J. Sparen + {det_entn_j} J. Rente)",
                f"Kombiniert historische 3-Jahres-Börsenblöcke zu <b>{boot_n_pfade} realistischen Lebensverläufen</b> "
                f"(inkl. konservativer Rendite-Dämpfung, Währungsschwankungen und Inflationszyklen – anpassbar links unter Experten-Parameter → Punkte 7–8).<br>"
                f"<b>Auszahlungsform:</b> {ausz_txt}<br><b>Umschichtung vor Rente:</b> {plan_txt}",
            ),
            unsafe_allow_html=True,
        )

        if ausz_modus_code != "entnahmeplan":
            v_alt_h = int(boot_renten_alter) if ausz_modus_code == "leibrente" else int(kombi_verrent_alter)
            st.markdown(
                f'<div class="info-panel"><b>Hinweis zum aktiven Leibrenten-/Kombi-Modus ({verrentungsquote_pct} % ab Alter {v_alt_h}):</b> '
                'Vollverrentete Produkte zeigen <b>0,0 % Pleitewahrscheinlichkeit</b>, weil die Rente lebenslang läuft; ihr liquider Kapitalstock sinkt am Verrentungstag planmäßig. '
                'Bei <b>Hybrid</b> oder <b>Teil-Verrentung (&lt; 100 %)</b> misst die Pleitequote nur, ob der freie ETF-Anteil die Lücke bis zur vollen Wunschrente schließen kann.</div>',
                unsafe_allow_html=True,
            )

        # ---------------------------------------------------------------------
        # ABSCHNITT 1: AUF EINEN BLICK (SPARRATEN, RENTEN NACH PRODUKT & BILANZ)
        # ---------------------------------------------------------------------
        st.header(f"1. Auf einen Blick: Einzahlungen, Monatsrente & Gesamtbilanz ({darstellung})")
        cf_boot_map = boot_data["cf_real"] if is_real else boot_data["cf_nom"]
        boot_anspar_j_eff = int(boot_renten_alter) - int(boot_start_alter)
        boot_entn_j_eff = int(boot_end_alter) - int(boot_renten_alter)
        boot_alter_axis = np.arange(int(boot_start_alter) + 1, int(boot_end_alter) + 1, dtype=float)
        render_ueberblick_gesamtbilanz_block(
            cf_map=cf_boot_map,
            x_ages=boot_alter_axis,
            start_alter=int(boot_start_alter),
            renten_alter=int(boot_renten_alter),
            anspar_j=boot_anspar_j_eff,
            wunsch_rente_real=float(ziel_entnahme_real),
            makro=makro,
            kontext_titel_scatter="Block-Bootstrap: Monatliche Sparrate & ausgezahlte Netto-Rente nach Produkt",
            kontext_titel_bilanz="Block-Bootstrap: Gesamtbilanz aller 5 Produkte im Median (Was ging rein → Was geht raus)",
            kontext_sub=(
                f"{boot_n_pfade} simulierte Pfade (Alter {boot_start_alter} → {boot_renten_alter} → {boot_end_alter}) | "
                f"Median Aktienrendite {_fmt_num(diag['cagr_real_med'], 2)} % real | {ausz_badge_txt}"
            ),
            eckdaten_wert=f"Alter {boot_start_alter} → {boot_renten_alter} → {boot_end_alter}",
            eckdaten_sub=f"{boot_anspar_j_eff} J. Sparen + {boot_entn_j_eff} J. Rente | {boot_n_pfade} Pfade (Median {_fmt_num(diag['cagr_real_med'], 2)} % real)",
            ausz_kurz_txt=ausz_badge_txt,
            is_real=is_real,
            key_prefix="tab3_boot_ov",
            ist_median=True,
            kombi_alter=int(kombi_verrent_alter) if ausz_modus_code == "kombi" else None,
            umschichtung_jahre=int(umsch_jahre_vor),
            hat_umschichtung=hat_umsch,
        )

        px_boot_val = float(boot_data["pleite_kurve"].iloc[-1]["Freies ETF-Depot"]) if "Freies ETF-Depot" in boot_data["pleite_kurve"].columns else 10.0
        px_cagr_nom = diag.get("cagr_nom_px", diag["cagr_nom_med"])
        px_cagr_real = diag.get("cagr_real_px", diag["cagr_real_med"])
        with st.expander("Markt-Diagnostik der simulierten Bootstrap-Pfade (Rendite, Crashs, Rentenstart-Risiko)", expanded=False):
            _render_kpi_grid([
                (
                    "Simulierte Aktienrendite (Median P50)",
                    f"{_fmt_num(diag['cagr_real_med'], 2)} % real",
                    f"Nominal: {_fmt_num(diag['cagr_nom_med'], 2)} % p.a. | P10–P90 real: {_fmt_num(diag['cagr_real_p10'], 1)} % bis {_fmt_num(diag['cagr_real_p90'], 1)} %",
                    True,
                ),
                (
                    f"Rendite Pleitepfad (P{px_boot_val:.0f} ETF-Ref.)",
                    f"{_fmt_num(px_cagr_real, 2)} % real",
                    f"Nominal: {_fmt_num(px_cagr_nom, 2)} % p.a. (Perzentil der End-Pleitequote)",
                    False,
                ),
                (
                    "Volatilität & max. Crash (Median)",
                    f"{_fmt_num(diag['vola_med'], 1)} % / {_fmt_num(diag['max_dd_med'], 1)} %",
                    f"Volatilität p.a. / Max. Drawdown (schwerste 10 % der Pfade: {_fmt_num(diag['max_dd_p10'], 1)} % oder tiefer)",
                    False,
                ),
                (
                    "Rentenstart-Risiko (10 J. real)",
                    f"P10: {_fmt_num(diag['sorr_10y_real_p10'], 2)} % p.a.",
                    f"Median in den ersten 10 Rentenjahren: {_fmt_num(diag['sorr_10y_real_med'], 2)} % p.a. real (Sequence-of-Returns)",
                    False,
                ),
                (
                    "Verlorene Jahrzehnte (10 J. real < 0 %)",
                    f"{_fmt_num(diag['lost_decade_pct'], 1)} %",
                    "Anteil aller rollierenden 10-Jahres-Zeiträume mit negativem Realertrag über alle Pfade",
                    False,
                ),
            ])

        # ---------------------------------------------------------------------
        # ABSCHNITT 2: PRODUKTVERGLEICH ALLER 5 STRATEGIEN
        # ---------------------------------------------------------------------
        st.header(f"2. Produktvergleich aller 5 Strategien ({darstellung})")

        st.markdown("### 2.1 Entwicklung des Netto-Kapitalstocks im Lebensverlauf (alle 5 Produkte)")
        c_bk1, c_bk2 = st.columns([1.8, 1.4])
        boot_kap_modus = c_bk1.selectbox(
            "Angezeigte Perzentil-Kurven",
            ["p50", "both", "p10", "p90"],
            index=0,
            format_func=lambda k: {
                "p50": "Median (typischer Verlauf, P50)",
                "both": "Median + 10. Perzentil (Stresspfad)",
                "p10": "10. Perzentil (Stresspfad)",
                "p90": "90. Perzentil (Glückspfad)",
            }[k],
            key="boot_kap_modus",
            help="Wählt, welcher Börsenverlauf (typisch = Median, Pech = P10, Glück = P90) für alle 5 Produkte über dein Lebensalter verglichen wird.",
        )
        boot_kap_yskala = c_bk2.selectbox(
            "Vertikale Achse",
            ["Linear", "Logarithmisch"],
            index=0,
            key="boot_kap_yskala",
            help="Linear zeigt reale Euro-Abstände direkt. Logarithmisch macht prozentuale Unterschiede bei sehr hohen Endvermögen besser lesbar.",
        )
        st.plotly_chart(
            plot_stochastik_kapitalstock_vergleich_plotly(
                boot_data["pfade_real"] if is_real else boot_data["pfade_nom"],
                boot_data["alter_full"],
                split_x=float(boot_renten_alter),
                umschichtung_jahre=int(umsch_jahre_vor),
                hat_umschichtung=hat_umsch,
                kurven_modus_key=boot_kap_modus,
                methode_label="Block-Bootstrap",
                wert_typ=unit_short,
                x_label="Lebensalter (Jahre)",
                y_skala=boot_kap_yskala,
            ),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        st.markdown("### 2.2 Schwankungsbreite des Gesamtnutzens (10. bis 90. Perzentil)")
        st.markdown(
            _guide_html(
                "<b>So liest du die Balken:</b> Linkes Balkenende = <b>10. Perzentil (Pechpfad)</b>, "
                "Punkt = <b>Median (typischer Verlauf)</b>, rechtes Ende = <b>90. Perzentil (Glückspfad)</b>."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_strategie_verteilung_vergleich_plotly(
                boot_data["summary_real"] if is_real else boot_data["summary_nom"],
                "Block-Bootstrap", unit_short,
            ),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        st.markdown("### 2.3 Pleitewahrscheinlichkeit nach Lebensalter")
        st.markdown(
            _guide_html(
                "<b>Was zeigt diese Kurve?</b> Mit welcher Wahrscheinlichkeit das Kapital bis zu einem bestimmten Lebensalter "
                "(z. B. Alter 85, 90 oder 100) erschöpft ist. Im aktiven Leibrenten-Modus bleibt die Kurve vollverrenteter Produkte dauerhaft bei 0 %."
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_pleite_kurve_plotly(
                boot_data["pleite_kurve"],
                x_label="Lebensalter (Jahre)",
                titel_haupt="Pleitewahrscheinlichkeit nach Lebensalter (Block-Bootstrap)",
                titel_unter=f"Auszahlplan bei {ziel_entnahme_real:,.0f} Euro realer Monatsrente ({boot_n_pfade} Block-Bootstrap-Pfade)".replace(",", "."),
            ),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

        with st.expander(f"Alle statistischen Kennzahlen als Tabelle anzeigen (Block-Bootstrap, {darstellung})", expanded=False):
            st.dataframe(boot_data["summary_real"] if is_real else boot_data["summary_nom"], use_container_width=True, hide_index=True)

        # ---------------------------------------------------------------------
        # ABSCHNITT 3: EINZELPRODUKT-DETAILBLICK (1 GEMEINSAMES DROPDOWN)
        # ---------------------------------------------------------------------
        st.header(f"3. Einzelprodukt-Detailblick: Zahlungsströme & Fan-Chart ({darstellung})")
        c_b1, c_b2 = st.columns([1.8, 1.4])
        strat_boot = c_b1.selectbox(
            "Strategie für den Einzelprodukt-Detailblick wählen",
            STRATEGIEN_REIHENFOLGE,
            index=0,
            key="boot_detail_strat_v19",
            help="Steuert einheitlich beide Detailgrafiken darunter: die monatlichen Zahlungsströme (inkl. Grund-/Kinderzulage, Steuererstattungen & P10-Stress-Linie) und das Fan-Chart aller Bootstrap-Pfade.",
        )
        yskala_boot = c_b2.selectbox(
            "Vertikale Achse im Fan-Chart",
            ["Kernbereich (Zoom bis 95. Perzentil)", "Volle Skala (einschließlich Maximum)", "Logarithmisch"],
            index=0,
            key="boot_fan_yskala_v19",
            help="Zoom bis zum 95. Perzentil verhindert, dass einzelne extreme Glückspfade den Median nach unten stauchen.",
        )

        st.markdown(f"### 3.1 Monatliche Einzahlungen, Förderung und Rente im Lebensverlauf ({strat_boot})")
        render_einzelprodukt_cashflow_block(
            fd=cf_boot_map[strat_boot],
            fokus_produkt=strat_boot,
            x_years=boot_alter_axis,
            split_x=float(boot_renten_alter) + 0.5,
            anspar_j=boot_anspar_j_eff,
            x_title="Lebensalter (Jahre)",
            kontext_titel="Block-Bootstrap: Monatliche Zahlungsströme im Lebensverlauf (Median & P10-Stress)",
            kontext_sub=(
                f"{boot_n_pfade} Bootstrap-Pfade (Alter {boot_start_alter} → {boot_renten_alter} → {boot_end_alter}) | "
                f"Gepunktete rote Linie = 10. Perzentil der Netto-Rente"
            ),
            is_real=is_real,
            ist_median=True,
        )

        st.markdown(f"### 3.2 Simulierte Kapitalstock-Zeitreihen im Detail – Fan-Chart ({strat_boot})")
        mat_boot = boot_data["pfade_real"][strat_boot] if is_real else boot_data["pfade_nom"][strat_boot]
        hat_umsch_boot = hat_umsch and (vers_ablaufmanagement or ("Nettopolice" not in strat_boot and "Bruttopolice" not in strat_boot))
        st.plotly_chart(
            plot_fan_chart_plotly(
                mat_boot, boot_data["alter_full"], split_x=float(boot_renten_alter),
                umschichtung_jahre=int(umsch_jahre_vor), hat_umschichtung=hat_umsch_boot,
                strategie=strat_boot, methode_label="Block-Bootstrap",
                wert_typ=unit_short, x_label="Lebensalter (Jahre)",
                y_skala=yskala_boot,
            ),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None,
        )

    # =========================================================================
    # REITER 4: SPARRATEN- UND RENTENRECHNER (ISOLIERTES FRAGMENT -> KEIN LAG!)
    # =========================================================================
    def _render_tab_calc_content() -> None:
        st.markdown(
            _step_html(
                "Vorwärts- und Rückwärtsrechnung im Block-Bootstrap (über dein Lebensalter)",
                "Berechnet direkt für alle 5 Produkte bei deiner maximal akzeptierten Pleitewahrscheinlichkeit: "
                "<b>1) Welche Monatsrente ist mit meiner aktuellen Sparrate sicher?</b> und "
                "<b>2) Welche monatliche Start-Sparrate brauche ich für meine Wunschrente?</b><br>"
                f"<b>Aktive Auszahlungsform:</b> {ausz_txt}<br>"
                f"<b>Aktiver Umschichtungsplan:</b> {plan_txt}",
            ),
            unsafe_allow_html=True,
        )

        calc_ziel_var = st.radio(
            "Zielgröße im Sparraten- und Rentenrechner",
            ["rente", "sparrate"],
            horizontal=True,
            format_func=lambda k: (
                "Rente auflösen (Sparrate fest → sichere Monatsrente)"
                if k == "rente"
                else "Sparrate auflösen (Rente fest → benötigte Start-Sparrate)"
            ),
            key="calc_ziel_var_v24",
            help="Wie im Gleichungs-Schnellrechner wählst du, welche Größe aufgelöst wird; die jeweils andere Größe wird als feste Vorgabe herangezogen.",
        )
        c_sr_l, c_sr_r = st.columns(2)
        if calc_ziel_var == "rente":
            c_sr_l.markdown(
                '<div class="sr-target-wrap"><div class="sr-target-lbl">Monatliche Netto-Rente</div>'
                '<div class="sr-target-pill"><span>Wird aufgelöst</span><span class="sr-target-tag">ZIEL</span></div></div>',
                unsafe_allow_html=True,
            )
            calc_wunsch_rente = float(ziel_entnahme_real)
        else:
            ct2_s, ct2_n = c_sr_l.columns([2.15, 0.85])
            calc_wunsch_rente = float(_slider_mit_eingabe(
                "Gewünschte monatliche Netto-Rente heute (real, Euro)", 100, 25000, int(round(ziel_entnahme_real)), 100,
                key="calc_rente", exact_step=10, unit="Euro", cols=(ct2_s, ct2_n), label_container=c_sr_l,
                help_text="Gewünschte monatliche Netto-Rente in heutiger Kaufkraft. Grundlage für die Berechnung der erforderlichen Start-Sparrate.",
            ))

        if calc_ziel_var == "sparrate":
            c_sr_r.markdown(
                '<div class="sr-target-wrap"><div class="sr-target-lbl">Start-Sparrate</div>'
                '<div class="sr-target-pill"><span>Wird aufgelöst</span><span class="sr-target-tag">ZIEL</span></div></div>',
                unsafe_allow_html=True,
            )
            calc_aktuelle_sparrate = float(start_budget_real)
        else:
            ct1_s, ct1_n = c_sr_r.columns([2.15, 0.85])
            calc_aktuelle_sparrate = float(_slider_mit_eingabe(
                "Aktuelle monatliche Sparrate heute (real, Euro)", 25, 15000, int(round(start_budget_real)), 25,
                key="calc_spar", exact_step=1, unit="Euro", cols=(ct1_s, ct1_n), label_container=c_sr_r,
                help_text="Monatliche Start-Sparrate in heutiger Kaufkraft. Grundlage für die Berechnung der sicher erreichbaren Monatsrente.",
            ))

        # Zeile 2: Startalter & Endalter (Renteneintrittsalter aus Seitenleiste)
        cl_a1, cl_a2 = st.columns(2)
        ca1_s, ca1_n, ca2_s, ca2_n = st.columns([2.15, 0.85, 2.15, 0.85])
        calc_start_alter = _slider_mit_eingabe(
            f"Startalter bei Sparbeginn (Renteneintritt: Alter {boot_renten_alter})",
            0, max(5, int(boot_renten_alter) - 5), min(int(boot_start_alter), int(boot_renten_alter) - 5), 1,
            key="calc_start_alt_v21", unit="J.", cols=(ca1_s, ca1_n), label_container=cl_a1,
            help_text=f"Lebensalter bei Beginn des Sparplans (Renteneintrittsalter {boot_renten_alter} kommt aus Punkt 1 links). Ergibt die Anspardauer in Jahren.",
        )
        calc_end_alter = _slider_mit_eingabe(
            "Endalter für Langlebigkeitstest (Jahre)",
            max(72, int(boot_renten_alter) + 5), 115, max(int(boot_end_alter), int(boot_renten_alter) + 5), 1,
            key="calc_end_alt_v21", unit="J.", cols=(ca2_s, ca2_n), label_container=cl_a2,
            help_text="Lebensalter, bis zu dem das Kapital die monatliche Wunschrente durchhalten muss (z. B. Alter 100 = 33 Rentenjahre ab 67).",
        )
        calc_boot_anspar = int(boot_renten_alter) - int(calc_start_alter)
        calc_boot_entn = int(calc_end_alter) - int(boot_renten_alter)

        # Zeile 3: Maximale Pleitewahrscheinlichkeit + Zusammenfassung
        cl_t3, cl_t3_pad = st.columns(2)
        ct3_s, ct3_n, ct3_pad = st.columns([2.15, 0.85, 3.0])
        calc_max_pleite = _slider_mit_eingabe(
            "Maximal akzeptable Pleitewahrscheinlichkeit (%)", 0, 50, 5, 1,
            key="calc_pleite", exact_step=1, unit="%", cols=(ct3_s, ct3_n), label_container=cl_t3,
            help_text=(
                "Anteil der schlechtesten Börsenpfade, in denen das Kapital vorzeitig ausgehen darf (z. B. 5 % = in mindestens 95 % aller Pfade reicht das Kapital bis zum Endalter; "
                "0 % = selbst der schlechteste Pfad überlebt). Bestimmt exakt das dargestellte Stress-Perzentil P{x} im Kapitalstock-Diagramm."
            ),
        )
        f_bs = (1.0 + makro.inflation_pa) ** int(calc_boot_anspar)
        f_be = (1.0 + makro.inflation_pa) ** (int(calc_boot_anspar) + int(calc_boot_entn))
        ct3_pad.markdown(
            f'<div class="info-panel" style="margin:0;"><b>Zeitraum:</b> Alter {calc_start_alter} → {boot_renten_alter} → {calc_end_alter} '
            f'({calc_boot_anspar} J. Sparen + {calc_boot_entn} J. Rente) · '
            f'<b>Erfolgsquote:</b> ≥ {100 - int(calc_max_pleite)} % (P{int(calc_max_pleite)})<br>'
            f'Wunschrente nominal zu Rentenbeginn: <b>{_fmt_eur(calc_wunsch_rente * f_bs)}/M.</b> · '
            f'Am Ende (Alter {calc_end_alter}): <b>{_fmt_eur(calc_wunsch_rente * f_be)}/M.</b></div>',
            unsafe_allow_html=True,
        )

        calc_sig_now = (
            float(calc_aktuelle_sparrate), float(calc_wunsch_rente), float(calc_max_pleite),
            int(calc_start_alter), int(calc_end_alter),
            int(boot_renten_alter), makro, steuer, kosten, allokation, kalibrierung, auszahlung,
            int(boot_block_m), int(boot_n_pfade), int(boot_seed),
        )

        if st.button("Sparraten- und Rentenrechnung starten (Block-Bootstrap)", type="primary", key="calc_start_btn_v21"):
            with st.spinner("Berechne sichere Monatsrenten, benötigte Sparraten und Kapitalstock-Verläufe (bis zu 100 Pfade)..."):
                res_calc_boot = berechne_sparraten_und_renten_rechner(
                    "bootstrap", STRATEGIEN_REIHENFOLGE, float(calc_aktuelle_sparrate), float(calc_wunsch_rente),
                    float(calc_max_pleite), kurse_m, int(calc_boot_anspar), int(calc_boot_entn),
                    int(boot_renten_alter), makro, steuer, kosten, allokation, kalibrierung,
                    block_monate=int(boot_block_m), n_boot_pfade=int(boot_n_pfade), seed=int(boot_seed),
                    auszahlung=auszahlung,
                )
                st.session_state["calc_results_v21"] = {
                    "sig": calc_sig_now,
                    "start_alter": int(calc_start_alter),
                    "end_alter": int(calc_end_alter),
                    "boot": res_calc_boot,
                }

        saved_calc = st.session_state.get("calc_results_v21")
        if saved_calc is not None:
            if saved_calc["sig"] != calc_sig_now:
                st.info("Hinweis: Du hast seit der letzten Berechnung Parameter geändert. Klicke oben erneut auf den Start-Button, um die Grafiken und Tabellen zu aktualisieren.")

            res_m = saved_calc["boot"]
            s_alt_saved = int(saved_calc["start_alter"])
            e_alt_saved = int(saved_calc["end_alter"])
            raw_m = res_m["raw"]
            pleite_p_m = int(round(res_m["max_pleite_pct"]))
            p_radio_lbl = (
                f"{pleite_p_m}. Perzentil (P{pleite_p_m} – Worst-Case)"
                if pleite_p_m == 0
                else f"{pleite_p_m}. Perzentil (P{pleite_p_m} – gewählte Pleitegrenze)"
            )

            best_rente_s = max(raw_m.keys(), key=lambda k: raw_m[k]["sichere_rente_real"])
            worst_rente_s = min(raw_m.keys(), key=lambda k: raw_m[k]["sichere_rente_real"])
            best_spar_s = min(raw_m.keys(), key=lambda k: raw_m[k]["req_sparrate_real"])
            worst_spar_s = max(raw_m.keys(), key=lambda k: raw_m[k]["req_sparrate_real"])

            r_best = raw_m[best_rente_s]["sichere_rente_real"] if is_real else raw_m[best_rente_s]["sichere_rente_nom_start"]
            r_worst = raw_m[worst_rente_s]["sichere_rente_real"] if is_real else raw_m[worst_rente_s]["sichere_rente_nom_start"]
            s_best = raw_m[best_spar_s]["req_sparrate_real"]
            s_worst = raw_m[worst_spar_s]["req_sparrate_real"]

            _render_kpi_grid([
                (
                    f"Höchste sichere Monatsrente ({'real' if is_real else 'nominal Start'})",
                    f"{_fmt_eur(r_best)}/Monat",
                    f"Bestes Produkt: {best_rente_s} (+{_fmt_eur(r_best - r_worst)}/M. mehr als {worst_rente_s})",
                    True,
                ),
                (
                    "Günstigste benötigte Start-Sparrate",
                    f"{_fmt_eur(s_best)}/Monat",
                    f"Sparsamstes Produkt: {best_spar_s} (spart {_fmt_eur(s_worst - s_best)}/M. gegenüber {worst_spar_s})",
                    False,
                ),
                (
                    "Sicherheitsniveau & Alter",
                    f"Max. {pleite_p_m} % (P{pleite_p_m})",
                    f"Alter {s_alt_saved} → {boot_renten_alter} → {e_alt_saved} | {res_m['n_pfade']} Pfade",
                    False,
                ),
            ])
            md_calc = res_m.get("markt_diagnostik")
            if md_calc is not None:
                _render_kpi_grid([
                    (
                        "Effektive Rendite (Median P50)",
                        f"{_fmt_num(md_calc['cagr_real_med'], 2)} % real",
                        f"Nominal: {_fmt_num(md_calc['cagr_nom_med'], 2)} % p.a. (Bootstrap-Pfadset)",
                        False,
                    ),
                    (
                        f"Rendite Pleitegrenzen-Pfad (P{pleite_p_m})",
                        f"{_fmt_num(md_calc['cagr_real_px'], 2)} % real",
                        f"Nominal: {_fmt_num(md_calc['cagr_nom_px'], 2)} % p.a. (entspricht {pleite_p_m} % Pleitegrenze)",
                        False,
                    ),
                ])

            st.plotly_chart(
                plot_sparraten_renten_vergleich_plotly(res_m, "Block-Bootstrap", is_real),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )

            c_v1, c_v2 = st.columns(2)
            szen_key = c_v1.radio(
                "Kapitalstock-Szenario für die Verlaufsgrafik",
                ["req", "sich"],
                format_func=lambda k: (
                    "Wunschrente-Szenario (mit benötigter Sparrate je Produkt)"
                    if k == "req"
                    else "Aktuelle-Sparrate-Szenario (mit sicherer Monatsrente je Produkt)"
                ),
                horizontal=False,
                key="calc_view_szen_v14",
                help="Steuert, ob der Kapitalstock-Verlauf mit der errechneten Wunschrente-Sparrate (Rückwärtsrechnung) oder mit deiner aktuellen Sparrate und der sicheren Monatsrente (Vorwärtsrechnung) angezeigt wird.",
            )
            calc_kurven_key = c_v2.radio(
                "Angezeigte Pfad-Perzentile im Kapitalstock-Verlauf",
                ["both", "p50", "p_pleite"],
                format_func=lambda k: (
                    f"Median + {p_radio_lbl}"
                    if k == "both"
                    else ("Median (typischer Verlauf)" if k == "p50" else p_radio_lbl)
                ),
                horizontal=False,
                key="calc_view_perc_v14",
                help="Blendet den typischen Median-Verlauf (P50) und/oder genau das Stress-Perzentil deiner gewählten Pleitegrenze (z. B. P5 oder P10) ein.",
            )

            if ausz_modus_code != "entnahmeplan":
                v_alt_c = int(boot_renten_alter) if ausz_modus_code == "leibrente" else int(kombi_verrent_alter)
                st.markdown(
                    f'<div class="info-panel"><b>Warum fällt der Kapitalstock am Verrentungstag (Alter {v_alt_c}) abrupt ab?</b> '
                    f'Bei der gewählten Verrentung ({verrentungsquote_pct} % Quote) wird der verrentete Teil des Guthabens am Stichtag an den '
                    f'Versicherer übertragen und ab diesem Moment als <b>lebenslange Leibrente</b> ausgezahlt – es handelt sich um keinen Crash.</div>',
                    unsafe_allow_html=True,
                )
            st.plotly_chart(
                plot_rechner_kapitalstock_verlauf_plotly(
                    res_m, szen_key, calc_kurven_key, "Block-Bootstrap", is_real,
                    start_alter=s_alt_saved,
                    umschichtung_jahre=int(umsch_jahre_vor),
                    hat_umschichtung=hat_umsch,
                ),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )
            with st.expander(f"Detail-Tabelle anzeigen ({darstellung})", expanded=False):
                st.dataframe(res_m["df_real"] if is_real else res_m["df_nom"], use_container_width=True, hide_index=True)

        st.markdown("---")
        st.header(f"Risiko-Nutzen-Rechner: Entnahmeplan-Risiko vs. sichere Leibrente ({darstellung})")
        st.markdown(
            _step_html(
                "Wie viel Mehr-Nutzen bringt das Risiko eines Entnahmeplans gegenüber einer sicheren Leibrente?",
                "Vergleicht für ein verrentbares Produkt deiner Wahl im Block-Bootstrap direkt bei deiner oben eingestellten "
                f"Wunschrente (<b>{_fmt_eur(calc_wunsch_rente)}/M. real</b>) und Lebensspanne (<b>Alter {calc_start_alter} → {boot_renten_alter} → {calc_end_alter}</b>): "
                f"<b>1) Reiner Entnahmeplan</b> (mit max. {int(calc_max_pleite)} % Pleitegrenze), "
                f"<b>2) Kombi-Rente</b> ab Alter {kombi_verrent_alter} und "
                f"<b>3) Sofortige Leibrente</b> ab Alter {boot_renten_alter} – inklusive freiem ETF-Depot als Referenz.",
            ),
            unsafe_allow_html=True,
        )
        c_rn1, c_rn2 = st.columns([2.0, 1.4])
        rn_prod = c_rn1.selectbox(
            "Verrentbares Produkt für den Risiko-Nutzen-Vergleich",
            [
                "Schicht 3 Nettopolice",
                "Altersvorsorgedepot komplett",
                "Hybrid (Altersvorsorgedepot und ETF)",
                "HARF22 Bruttopolice",
            ],
            index=0,
            key="calc_rn_prod_v17",
            help="Wählt das Produkt, für das im Risiko-Nutzen-Rechner die benötigte Sparrate und der Median-Nachlass bei Entnahmeplan, Kombi-Rente und Sofort-Leibrente verglichen werden.",
        )
        rn_btn = c_rn2.button(
            "Risiko-Nutzen-Vergleich berechnen",
            type="primary",
            key="calc_rn_btn_v17",
            use_container_width=True,
        )
        rn_sig_now = (
            rn_prod, float(calc_aktuelle_sparrate), float(calc_wunsch_rente), float(calc_max_pleite),
            int(calc_boot_anspar), int(calc_boot_entn), int(boot_renten_alter),
            makro, steuer, kosten, allokation, kalibrierung, auszahlung,
            int(boot_block_m), int(boot_n_pfade), int(boot_seed),
        )
        if rn_btn:
            with st.spinner("Berechne Risiko-Nutzen-Vergleich (Entnahmeplan vs. Kombi vs. Leibrente)..."):
                rn_res = berechne_risiko_nutzen_vergleich(
                    rn_prod,
                    float(calc_aktuelle_sparrate),
                    float(calc_wunsch_rente),
                    float(calc_max_pleite),
                    kurse_m,
                    int(calc_boot_anspar),
                    int(calc_boot_entn),
                    int(boot_renten_alter),
                    makro, steuer, kosten, allokation, kalibrierung, auszahlung,
                    block_monate=int(boot_block_m), n_boot_pfade=int(boot_n_pfade), seed=int(boot_seed),
                )
                st.session_state["calc_rn_results_v17"] = {"sig": rn_sig_now, "data": rn_res}

        saved_rn = st.session_state.get("calc_rn_results_v17")
        if saved_rn is not None:
            if saved_rn["sig"] != rn_sig_now:
                st.info("Parameter wurden geändert – klicke rechts auf 'Risiko-Nutzen-Vergleich berechnen', um den Vergleich zu aktualisieren.")
            rn_d = saved_rn["data"]
            df_rn = rn_d["df"]
            row_entn = df_rn.iloc[0]
            row_kombi = df_rn.iloc[1]
            row_lr = df_rn.iloc[2]

            spar_diff_lr = float(row_lr["Req_Sparrate_Real"] - row_entn["Req_Sparrate_Real"])
            spar_diff_kb = float(row_kombi["Req_Sparrate_Real"] - row_entn["Req_Sparrate_Real"])
            rest_k = "Med_Rest_Real" if is_real else "Med_Rest_Nom"
            nachlass_diff = float(row_entn[rest_k] - row_lr[rest_k])

            _render_kpi_grid([
                (
                    "Mehr-Sparrate für Sofort-Leibrente",
                    f"{spar_diff_lr:+,.0f} Euro/M.".replace(",", "."),
                    f"Entnahmeplan: {_fmt_eur(row_entn['Req_Sparrate_Real'])}/M. vs. Leibrente: {_fmt_eur(row_lr['Req_Sparrate_Real'])}/M.",
                    False,
                ),
                (
                    f"Mehr-Sparrate für Kombi ab {rn_d['kombi_alter']}",
                    f"{spar_diff_kb:+,.0f} Euro/M.".replace(",", "."),
                    f"Kombi-Sparrate: {_fmt_eur(row_kombi['Req_Sparrate_Real'])}/M. (spart {_fmt_eur(row_lr['Req_Sparrate_Real'] - row_kombi['Req_Sparrate_Real'])}/M. ggü. Sofort-Leibrente)",
                    True,
                ),
                (
                    f"Zusätzlicher Median-Nachlass (Entnahmeplan, {unit_short})",
                    _fmt_eur(max(0.0, nachlass_diff)),
                    f"Entnahmeplan: {_fmt_eur(row_entn[rest_k])} vs. Leibrente: {_fmt_eur(row_lr[rest_k])} am Laufzeitende",
                    False,
                ),
            ])

            st.plotly_chart(
                plot_risiko_nutzen_vergleich_plotly(rn_d, is_real),
                use_container_width=True, config=PLOTLY_CONFIG, theme=None,
            )

            rn_disp = pd.DataFrame({
                "Auszahlungsform": df_rn["Form"],
                "Benötigte Start-Sparrate (€/M., real)": df_rn["Req_Sparrate_Real"].round(0),
                f"Sichere Monatsrente bei {_fmt_eur(rn_d['aktuelle_sparrate_real'])} ({'real' if is_real else 'nom. Start'})": df_rn["Sichere_Rente_Real" if is_real else "Sichere_Rente_Nom_Start"].round(0),
                f"Median-Restvermögen am Ende ({unit_short})": df_rn[rest_k].round(0),
                f"Median-Gesamtnutzen ({unit_short})": df_rn["Med_Gesamt_Real" if is_real else "Med_Gesamt_Nom"].round(0),
                "Risiko- und Sicherheitsprofil": df_rn["Risiko_Profil"],
            })
            st.dataframe(rn_disp, use_container_width=True, hide_index=True)

        st.markdown(
            '<div class="disclaimer-box"><b>Disclaimer zur real zu erwartenden Rente:</b> '
            'Alle ausgewiesenen Renten- und Sparratenwerte sind Modellrechnungen auf Basis historischer '
            'MSCI-World-Kursdaten sowie angenommener Tagesgeld-, Dividenden-, Steuer- und Inflationsmodelle. Sie bieten '
            'keine Garantie für künftige Marktrenditen. Die im Ruhestand tatsächlich real verfügbare Rente hängt '
            'zusätzlich von Wechselkursen zwischen US-Dollar und Euro, tatsächlichen Produktgebühren ab 2027, '
            'künftigen Steuerreformen, der Entwicklung der gesetzlichen Rentenversicherung sowie deiner '
            'individuellen Lebensdauer ab. Dieses Werkzeug ersetzt keine individuelle Steuer- oder Anlageberatung.</div>',
            unsafe_allow_html=True,
        )

    with tab_calc:
        _frag = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None)
        if _frag is not None:
            _frag(_render_tab_calc_content)()
        else:
            _render_tab_calc_content()

    # =========================================================================
    # REITER 5: PRODUKT-DOSSIERS
    # =========================================================================
    with tab_prod:
        st.caption(
            f"Alle Berechnungen, Sensitivitäten, Grafiken und Schritt-für-Schritt-Beispiele in den Produkt-Dossiers "
            f"passen sich live an deine Regler-Einstellungen (feste Rendite: {det_rendite_pct:.2f} Prozent, "
            f"{det_anspar_j} J. Einzahlung + {det_entn_j} J. Entnahme, Darstellung: {darstellung}) an.".replace(".", ",")
        )
        dossier_sens = _c_dossier_sens(
            det_rendite_pct / 100.0, det_anspar_j, det_entn_j,
            float(start_budget_real), float(ziel_entnahme_real), int(boot_renten_alter),
            makro, steuer, kosten, allokation, auszahlung,
        )
        p_tabs = st.tabs(STRATEGIEN_REIHENFOLGE)
        for p_tab, p_name in zip(p_tabs, STRATEGIEN_REIHENFOLGE):
            with p_tab:
                render_produkt_detailseite(
                    p_name, det_res_dossiers, dossier_sens, det_jahre_x_dossiers, det_anspar_j, det_entn_j,
                    det_rendite_pct / 100.0, float(start_budget_real), float(ziel_entnahme_real),
                    int(boot_renten_alter), makro, steuer, kosten, allokation, is_real=is_real, auszahlung=auszahlung,
                )

    # =========================================================================
    # REITER 6: METHODIK, ABWÄHLBARE REALISMUS-MODULE & LIMITATIONEN (HTML-UMBRUCH!)
    # =========================================================================
    with tab_docs:
        st.header("1. Alle Konzepte verständlich erklärt")
        _render_auszahlungs_konzeptkarten(int(boot_renten_alter), int(kombi_verrent_alter))
        render_doc_table(
            ["Konzept / Begriff", "Einfach erklärt", "Worauf kommt es in der Praxis an?"],
            [
                ("Entnahmeplan", "Dein Kapital bleibt im Ruhestand am Kapitalmarkt investiert (ETF + optional Tagesgeld). Jeden Monat verkaufst du genau den Betrag, der für deine Wunschrente nötig ist.", "Bietet die höchste Renditechance und volles Erbe, trägt aber das Risiko vorzeitiger Erschöpfung bei einem Börsencrash direkt nach Rentenbeginn (Sequence-of-Returns-Risiko)."),
                ("Ewige Rente (Leibrente)", "Am Verrentungstag gibst du dein angespartes Guthaben an einen Versicherer ab und erhältst im Gegenzug eine lebenslang garantierte Monatsrente (Formel: Guthaben / 10.000 € × Rentenfaktor).", "Schaltet das Langlebigkeits- und Börsenrisiko komplett aus (0 % Pleitequote), kostet aber Rendite und vererbbares Kapital (Schutz nur während der Rentengarantiezeit, z. B. 10 Jahre)."),
                ("Kombi-Rente (aufgeschobene Verrentung)", "Du startest ab Rentenbeginn (z. B. 67) mit einem flexiblen Entnahmeplan und verrentest erst in höherem Alter (z. B. mit 75 oder 80 Jahren).", "Doppelter Vorteil: Dein Geld arbeitet länger am Aktienmarkt, der Rentenfaktor ist mit 75 deutlich höher als mit 67 und der steuerpflichtige Ertragsanteil sinkt von 17 % auf nur 11 %!"),
                ("Teil-Verrentung (0 % bis 100 %)", "Statt alles oder nichts zu verrenten, tauschst du nur einen Teil (z. B. 50 %) in eine sichere lebenslange Sockelrente und lässt den Rest als Rendite- und Erbpuffer weiter im ETF.", "Löst den Entweder-oder-Konflikt: Fixkosten sind lebenslang abgesichert, während Spielraum für Inflation, größere Ausgaben und Nachlass erhalten bleibt."),
                ("Kinderzulage & Günstigerprüfung", "Zusätzlich zur Grundzulage (bis 540 €/Jahr) gewährt das Altersvorsorgedepot-Konzept bis zu 300 €/Jahr je kindergeldberechtigtem Kind – zeitlich begrenzt auf die Kindergelddauer (regulär 18–25 Jahre).", "Zulagen fließen direkt steuerfrei in den AV-Kern. Über die Günstigerprüfung prüft das Finanzamt, ob der Sonderausgabenabzug höher ist als Grund- + Kinderzulage; nur die Differenz gibt es als zusätzliche Steuererstattung."),
                ("Real (Kaufkraft) vs. Nominal (€)", "Reale Werte rechnen die Inflation heraus und zeigen heutige Kaufkraft. Nominale Werte zeigen die künftigen Euro-Beträge auf dem Konto.", "Für die persönliche Lebensplanung ist 'Real' meist deutlich aussagekräftiger, weil 2.000 € in 40 Jahren bei 2 % Inflation nur noch rund 900 € heutiger Kaufkraft entsprechen."),
            ],
            col_widths=["22%", "40%", "38%"],
        )

        st.header("2. Aktive Realismus-Module im Programmcode")
        render_doc_table(
            ["Modul", "Aktueller Status", "Wirkungsweise im Programmcode"],
            [
                (
                    "Gleichungs-Schnellrechner (1 oder 2 Zielgrößen)",
                    "Aktiv (Reiter 1)",
                    "Löst die deterministische Planungs-Gleichung aus Sparrate, Monatsrente, Ziel-Restvermögen, Anspardauer und Auszahlungsdauer wahlweise nach 1 Zielgröße (eindeutige Lösung für alle 5 Produkte, Standard-Referenz = bestes Produkt) oder nach 2 Zielgrößen (Trade-off-Kurve mit frei wählbarem Zielpunkt) auf und übernimmt das komplette Szenario per Klick für Reiter 1.",
                ),
                (
                    "Ewige Rente (Leibrente & Kombi-Verrentung)",
                    ausz_badge_txt,
                    "Verrentbare Produkte (AV-Depot, Nettopolice, HARF22 sowie AV-Kern im Hybrid) können ab Rentenbeginn oder ab einem wählbaren späteren Zielalter (Kombi) vollständig oder anteilig (Teil-Verrentungsquote 0–100 %, Punkt 3) lebenslang verrentet werden. Feineinstellungen zu Rentendynamik, Rentengarantiezeit und aktuarieller Rentenfaktor-Anpassung liegen im Expertenbereich (Punkt 5).",
                ),
                (
                    "Dynamische Zins-, Inflations- und Dividendenzyklen",
                    "Aktiv" if dyn_makro_aktiv else "Abgewählt",
                    "Inflation folgt einem AR(1)-Zyklus (0 bis 8,0 %) um deinen Zielwert; Tagesgeldzins und Vorabpauschalen-Basiszins reagieren zeitverzögert darauf; Dividenden schwanken leicht zyklisch.",
                ),
                (
                    "Progressiver Einkommensteuertarif (§ 32a EStG)",
                    "Aktiv" if prog_est_aktiv else "Abgewählt",
                    f"Berücksichtigt Grundfreibetrag (12.348 Euro real) und ansteigende Progression oberhalb deines sonstigen Alterseinkommens ({sonst_einkommen_real:,.0f} Euro real), gewichtet nach dem steuerpflichtigen Anteil des jeweiligen Produkts.".replace(",", "."),
                ),
                (
                    "Steuerreform-Stresstest",
                    f"Aktiv ab Jahr {reform_ab_jahr}" if reform_aktiv else "Abgewählt",
                    f"Simuliert eine künftige Anhebung der Abgeltungssteuer auf {reform_abg_pct:.1f} % sowie +{reform_est_zuschlag_pct:.1f} Prozentpunkte auf die Einkommensteuer.".replace(".", ","),
                ),
                (
                    "Realistischer Block-Bootstrap (Reiter 3 & 4)",
                    ("Stationär" if boot_stationaer else "Fix-Block") + f", -{_fmt_num(boot_drift_daempfung_pct, 2)} % Drift (Start-CAPE -{_fmt_num(boot_startbew_pct, 2)} %) ±{_fmt_num(boot_drift_unsich_pct, 2)} %",
                    "Zirkulärer stationärer Block-Bootstrap nach Politis & Romano (1994) mit Volatilitäts-Regime-Kopplung an Blocknähten (40/20 stationär), geschichteter Bayesianischer Drift-Unsicherheit, 10-Jahres-Startbewertungs-Normalisierung, ausgewogenem Bewertungskorridor und optionalem Rentenstart-Stresstest (Experten-Parameter → Punkt 8).",
                ),
                (
                    "USD/EUR-Wechselkursrisiko & Makro-Kopplung (Block-Bootstrap)",
                    f"FX {'Aktiv (' + _fmt_num(boot_fx_vola_pct, 1) + ' %)' if boot_fx_aktiv else 'Aus'} | Kopplung {'Aktiv' if boot_makro_kopplung else 'Aus'}",
                    "Simuliert effektive Währungsschwankungen im MSCI World (~70 % USD-Gewicht -> Standard 6,0 % p.a.) über einen mittelwert-rückkehrenden Ornstein-Uhlenbeck-Prozess und koppelt schlechte Börsenjahre an Inflations- und Zinszyklen.",
                ),
            ],
            col_widths=["28%", "18%", "54%"],
        )

        st.header("3. Verbleibende Limitationen gegenüber der Realität")
        render_doc_table(
            ["Bereich", "Verbleibende Vereinfachung"],
            [
                ("Währungsrisiko zwischen US-Dollar und Euro", "Im Block-Bootstrap optional über einen realistischen EUR/USD-Prozess modelliert (Effektiv-Vola ~6 % im MSCI World)."),
                ("Deterministischer Schnellrechner vs. Börsenschwankungen", "Der Gleichungs-Schnellrechner auf Reiter 1 arbeitet mit konstanter Jahresrendite (ohne Crash-Reihenfolge). Für die robuste Prüfung unter Börsenschwankungen und Langlebigkeitsrisiko dient der Block-Bootstrap-Sparratenrechner auf Reiter 4."),
                ("Keine separate rollierende Fenster-Ansicht", "Da die historische MSCI-World-Zeitreihe (ca. 51 Jahre) kürzer ist als volle Lebensverläufe (z. B. Alter 26 bis 100 = 74 Jahre), erfolgt die historische Marktsimulation durchgängig über den Block-Bootstrap mit einheitlichen Lebensalter-Achsen."),
                ("Kohorten-Überlebenskurve statt Individual-Risiko", "Für den Break-even- und Erwartungsnutzen-Vergleich (Reiter 'Leibrente vs. Entnahmeplan') sowie die aktuarielle Rentenfaktor-Anpassung nutzt das Modell eine stilisierte Unisex-Überlebenskurve (angelehnt an Destatis/DAV-Kohorte ~2000); gesundheitliche Individualrisiken sind nicht abgebildet."),
                ("Vereinfachte gesetzliche Rente", "Sonstiges Alterseinkommen dient nur zur korrekten Einordnung in den Einkommensteuertarif (§ 32a EStG), wird aber nicht als separate Auszahlungsquelle im Kapitalstock geführt."),
                ("Einzelnes ETF-Wertpapier ohne Teildepot-Trick", "Im freien ETF-Depot wird strikt First-In, First-Out auf einem einzigen Fonds gerechnet; reale steuerliche Optimierungen über mehrere ETFs sind nicht modelliert."),
            ],
            col_widths=["30%", "70%"],
        )

        st.header("4. Legende und Fachbegriffe")
        st.markdown(
            '<div class="legend-box">'
            '<b>Gesamtnutzen nach Steuern (Gesamtauszahlungen plus Endvermögen):</b> Summe aller während der gesamten Rentenphase real beziehungsweise nominal erhaltenen Netto-Auszahlungen zuzüglich des am Laufzeitende nach latenten Steuern verbleibenden Restkapitals.<br>'
            '<b>ETF (Exchange Traded Fund):</b> Börsengehandelter Indexfonds zur Abbildung des globalen Aktienmarktes (MSCI World).<br>'
            '<b>FIFO (First-In, First-Out):</b> Gesetzliche Verkaufsreihenfolge in deutschen Wertpapierdepots – die zeitlich zuerst gekauften Anteile gelten als zuerst verkauft.<br>'
            '<b>Cashflow-Rebalancing:</b> Laufende monatliche Sparraten werden während der Umschichtung vorrangig ins Tagesgeld gelenkt, um unnötige steuerpflichtige Verkäufe zu vermeiden.<br>'
            '<b>Mean-Reversion (Bewertungskorridor):</b> Statistische Rückstellkraft im Bootstrap, die extreme mehrjährige Übertreibungen sanft Richtung Langfrist-Trend dämpft.<br>'
            '<b>Vorabpauschale:</b> Jährliche steuerliche Mindestbemessungsgrundlage auf thesaurierende Investmentfonds nach Paragraf 18 Investmentsteuergesetz.<br>'
            '<b>§ 32a EStG:</b> Gesetzliche Formel des deutschen progressiven Einkommensteuertarifs (einschließlich Grundfreibetrag).<br>'
            '<b>12/62-Regel (Halbeinkünfteverfahren):</b> Bei mindestens 12 Jahren Laufzeit und Auszahlung ab Alter 62 wird nur die Hälfte des nach Teilfreistellung verbleibenden Gewinns mit dem persönlichen Steuersatz besteuert.<br>'
            '<b>HARF22:</b> Tarifbezeichnung einer provisionsbasierten fondsgebundenen Privatrente (hier als stilisiertes Bruttopolicen-Modell abgebildet).'
            '</div>',
            unsafe_allow_html=True,
        )


if __name__ == "__main__":
    main()
