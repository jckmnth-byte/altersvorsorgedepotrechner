from __future__ import annotations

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
# KONSTANTEN & HARMONISCHES FARBSCHEMA (OHNE EMOJIS)
# =============================================================================

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL = BASE_DIR / "msci_world_timeseries.xlsx"

ERTRAGSANTEIL_TABELLE: Dict[int, float] = {
    60: 0.22, 61: 0.22, 62: 0.21, 63: 0.20, 64: 0.19,
    65: 0.18, 66: 0.18, 67: 0.17, 68: 0.16, 69: 0.15, 70: 0.15,
}

STRATEGIEN_REIHENFOLGE: List[str] = [
    "Hybrid (Altersvorsorgedepot und ETF)",
    "Freies ETF-Depot",
    "Altersvorsorgedepot komplett",
    "Schicht 3 Nettopolice",
    "HARF22 Bruttopolice",
]

COLORS: Dict[str, str] = {
    "Hybrid (Altersvorsorgedepot und ETF)": "#0F766E",
    "Freies ETF-Depot": "#C26D1F",
    "Altersvorsorgedepot komplett": "#2563EB",
    "Schicht 3 Nettopolice": "#6D28D9",
    "HARF22 Bruttopolice": "#BE123C",
}

PLOTLY_DASH: Dict[str, str] = {
    "Hybrid (Altersvorsorgedepot und ETF)": "solid",
    "Freies ETF-Depot": "solid",
    "Altersvorsorgedepot komplett": "dash",
    "Schicht 3 Nettopolice": "dashdot",
    "HARF22 Bruttopolice": "dot",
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
# CUSTOM CSS (RUHIGES HELLES DESIGN + KLAR LESBARE BUTTONS MIT WEISSER SCHRIFT)
# =============================================================================

CUSTOM_CSS = """
<style>
    :root {
        --page-bg: #F6F8FB;
        --surface: #FFFFFF;
        --surface-soft: #F1F5F9;
        --border-subtle: #DCE3EC;
        --border-strong: #CBD5E1;
        --text-primary: #1E293B;
        --text-secondary: #475569;
        --accent-navy: #1E3A5F;
        --accent-teal: #0F766E;
        --accent-teal-dark: #0B5D57;
        --accent-amber: #B45309;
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

    /* Grundtext gezielt stylen (NICHT global auf Buttons ueberschreiben!) */
    .stMarkdown p, .stMarkdown li, [data-testid="stWidgetLabel"] p,
    [data-testid="stRadio"] label, [data-testid="stCheckbox"] label {
        color: var(--text-primary);
    }

    h1 {
        font-size: 1.75rem !important;
        font-weight: 700 !important;
        color: var(--accent-navy) !important;
        letter-spacing: -0.02em;
        border-bottom: 2px solid var(--border-strong);
        padding-bottom: 0.45rem;
        margin-bottom: 0.5rem !important;
    }

    h2 {
        font-size: 1.24rem !important;
        font-weight: 650 !important;
        color: var(--accent-navy) !important;
        margin-top: 1.45rem !important;
        margin-bottom: 0.60rem !important;
        border-bottom: 1px solid var(--border-subtle);
        padding-bottom: 0.28rem;
    }

    h3 {
        font-size: 1.04rem !important;
        font-weight: 650 !important;
        color: var(--text-primary) !important;
        margin-top: 1.0rem !important;
    }

    /* Primary & Secondary Buttons: garantierter hoher Kontrast (weisse Schrift auf tiefem Petrol) */
    .stButton > button[kind="primary"],
    .stButton > button[data-testid="baseButton-primary"],
    button[kind="primary"] {
        background-color: var(--accent-teal) !important;
        border: 1px solid var(--accent-teal-dark) !important;
        color: #FFFFFF !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
        padding: 0.55rem 1.25rem !important;
        box-shadow: 0 2px 4px rgba(15, 118, 110, 0.20) !important;
    }

    .stButton > button[kind="primary"] *,
    .stButton > button[data-testid="baseButton-primary"] *,
    button[kind="primary"] * {
        color: #FFFFFF !important;
    }

    .stButton > button[kind="primary"]:hover,
    .stButton > button[data-testid="baseButton-primary"]:hover,
    button[kind="primary"]:hover {
        background-color: var(--accent-teal-dark) !important;
        border-color: #084843 !important;
        color: #FFFFFF !important;
    }

    .stButton > button[kind="secondary"],
    .stButton > button[data-testid="baseButton-secondary"] {
        background-color: #FFFFFF !important;
        border: 1px solid var(--border-strong) !important;
        color: var(--accent-navy) !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
    }

    .stButton > button[kind="secondary"] *,
    .stButton > button[data-testid="baseButton-secondary"] * {
        color: var(--accent-navy) !important;
    }

    /* Seitenleiste */
    section[data-testid="stSidebar"] {
        background-color: #EEF2F7 !important;
        border-right: 1px solid var(--border-subtle) !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpander"] {
        background-color: var(--surface) !important;
        border: 1px solid var(--border-subtle) !important;
        border-radius: 8px !important;
        margin-bottom: 0.55rem !important;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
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
        color: var(--accent-navy) !important;
    }

    section[data-testid="stSidebar"] [data-testid="stSliderTickBarMin"],
    section[data-testid="stSidebar"] [data-testid="stSliderTickBarMax"],
    section[data-testid="stSidebar"] [data-testid="stThumbValue"] {
        color: var(--text-secondary) !important;
        opacity: 1 !important;
    }

    section[data-testid="stSidebar"] input,
    section[data-testid="stSidebar"] [data-baseweb="select"] > div {
        background-color: #FFFFFF !important;
        color: var(--text-primary) !important;
        border-color: var(--border-strong) !important;
    }

    /* Reiter-Navigation */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.35rem;
        background-color: var(--surface-soft);
        padding: 0.35rem;
        border-radius: 10px;
        border: 1px solid var(--border-subtle);
        margin-bottom: 1.0rem;
        flex-wrap: wrap;
    }

    .stTabs [data-baseweb="tab"] {
        background-color: transparent !important;
        color: var(--text-secondary) !important;
        border-radius: 7px !important;
        padding: 0.5rem 0.95rem !important;
        font-weight: 600 !important;
        font-size: 0.90rem !important;
        border: 1px solid transparent !important;
    }

    .stTabs [data-baseweb="tab"]:hover {
        background-color: #E6ECF5 !important;
        color: var(--accent-navy) !important;
    }

    .stTabs [aria-selected="true"] {
        background-color: var(--surface) !important;
        color: var(--accent-navy) !important;
        border: 1px solid var(--border-strong) !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
    }

    .stTabs [data-baseweb="tab-highlight"] {
        display: none !important;
    }

    /* Responsive KPI-Karten */
    .kpi-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(235px, 1fr));
        gap: 0.85rem;
        margin: 0.85rem 0 1.2rem 0;
    }

    .kpi-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-top: 3px solid var(--accent-navy);
        border-radius: 8px;
        padding: 0.95rem 1.05rem;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        min-width: 0;
    }

    .kpi-card.kpi-winner {
        border-top: 3px solid var(--accent-teal);
        background-color: #F4FBF9;
    }

    .kpi-label {
        font-size: 0.78rem;
        font-weight: 650;
        color: var(--text-secondary);
        line-height: 1.3;
        margin-bottom: 0.35rem;
    }

    .kpi-value {
        font-size: clamp(1.08rem, 1.35vw, 1.36rem);
        font-weight: 700;
        color: var(--text-primary);
        white-space: nowrap;
        line-height: 1.25;
        margin-bottom: 0.25rem;
    }

    .kpi-sub {
        font-size: 0.80rem;
        color: var(--text-secondary);
        line-height: 1.35;
    }

    .info-panel {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-left: 4px solid #3B82F6;
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin: 0.75rem 0 1.05rem 0;
        font-size: 0.92rem;
        line-height: 1.58;
        color: var(--text-primary);
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }

    .step-card {
        background-color: var(--surface);
        border: 1px solid var(--border-subtle);
        border-left: 4px solid var(--accent-teal);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin-bottom: 0.80rem;
        font-size: 0.92rem;
        line-height: 1.60;
        color: var(--text-primary);
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }

    .step-title {
        font-weight: 700;
        font-size: 0.93rem;
        color: var(--accent-navy);
        margin-bottom: 0.35rem;
    }

    .disclaimer-box {
        background-color: #FEFCE8;
        border: 1px solid #FDE68A;
        border-left: 4px solid var(--accent-amber);
        border-radius: 8px;
        padding: 0.95rem 1.15rem;
        margin-top: 1.1rem;
        font-size: 0.90rem;
        line-height: 1.58;
        color: #451A03;
    }

    .legend-box {
        background-color: var(--surface-soft);
        border: 1px solid var(--border-subtle);
        border-radius: 8px;
        padding: 0.85rem 1.10rem;
        margin-top: 0.60rem;
        margin-bottom: 1.0rem;
        font-size: 0.87rem;
        line-height: 1.60;
        color: var(--text-secondary);
    }

    .badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.45rem;
        margin: 0.35rem 0 0.85rem 0;
    }

    .status-badge {
        background-color: #FFFFFF;
        border: 1px solid var(--border-strong);
        border-radius: 999px;
        padding: 0.22rem 0.72rem;
        font-size: 0.78rem;
        font-weight: 600;
        color: var(--accent-navy);
    }

    .status-badge.active {
        background-color: #ECFDF5;
        border-color: #A7F3D0;
        color: #065F46;
    }

    .sidebar-caption {
        font-size: 0.78rem;
        font-weight: 700;
        color: var(--accent-navy);
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-bottom: 0.45rem;
    }
</style>
"""


# =============================================================================
# 1. PARAMETER-DATACLASSES (INKL. MAKRO-ZYKLEN, STEUERDYNAMIK & BOOTSTRAP-REALISMUS)
# =============================================================================

@dataclass(frozen=True)
class MakroParameter:
    inflation_pa: float = 0.020
    dynamik_sparrate_pa: float = 0.020
    dynamik_entnahme_pa: float = 0.020
    dynamik_foerdergrenze_pa: float = 0.000
    basiszins_vorabpauschale_pa: float = 0.025
    dividendenrendite_pa: float = 0.020
    # Optionale dynamische Makro-Zyklen (abwählbar!)
    dynamische_makro_zyklen: bool = True
    makro_zyklus_seed: int = 101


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
    """Realismus-Korrekturen für Methode B gegen unrealistische 16–100-Mio-Euro-Ausreißer."""
    drift_daempfung_pa: float = 0.015       # Konservative Zukunftsdämpfung (z. B. -1,5 % p.a. ggü. 1972-2023)
    mean_reversion_aktiv: bool = True       # Bewertungskorridor (sanfte Rückkehr zum Trend)
    mean_reversion_staerke_pa: float = 0.08 # ca. 8 % Rückstellkraft p.a. auf logarithmische Trendabweichung


@dataclass(frozen=True)
class SteuerParameter:
    steuersatz_anspar: float = 0.42
    steuersatz_alter: float = 0.42
    soli_auf_est: bool = False
    kirchensteuer_satz: float = 0.0
    abgeltungssteuer: float = 0.26375
    teilfreistellung_depot: float = 0.30
    teilfreistellung_schicht3: float = 0.15
    halbeinkuenfte_faktor: float = 0.50
    sparer_pauschbetrag_pa: float = 1000.0
    steuererstattung_monat: int = 7
    # Optionale steuerrechtliche Dynamik (beide unabhängig an-/abwählbar!)
    progressiver_est_tarif: bool = True
    sonstiges_einkommen_alter_real: float = 18000.0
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
    s3_brutto_alpha_quote: float = 0.025
    s3_brutto_alpha_monate: int = 60
    s3_brutto_beta_quote: float = 0.05
    s3_brutto_gamma_pa: float = 0.0020
    s3_brutto_stueckkosten_pa: float = 36.0
    s3_brutto_rentenfaktor_10k: float = 23.0
    av_rentenfaktor_10k: float = 25.0


# =============================================================================
# 2. STEUER-HILFSFUNKTIONEN (§ 32a EStG) & DYNAMISCHE MAKRO-ZYKLEN
# =============================================================================

def est_tarif_real(zve_real: float) -> float:
    """
    Progressiver deutscher Einkommensteuertarif in heutiger Kaufkraft (angelehnt an § 32a EStG 2026:
    Grundfreibetrag 12.348 Euro, Eingangssteuersatz 14 %, linear-progressiv bis 42 % ab 69.878 Euro,
    Reichensteuer 45 % ab 277.825 Euro).
    """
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
    """
    Liefert den effektiven Einkommensteuersatz auf zusätzliches steuerpflichtiges Renteneinkommen:
    - bei aktiviertem Progressiv-Tarif exakt aus § 32a EStG über dem sonstigen Alterseinkommen,
    - sonst den pauschalen Grenzsteuersatz `steuersatz_alter`.
    """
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
) -> Tuple[np.ndarray, np.ndarray, Dict[int, float], np.ndarray]:
    """
    Erzeugt monatliche Zeitreihen für:
    - `infl_arr`: kumulierter Inflationsfaktor (Länge n_total_m + 1)
    - `m_tg_zins_arr`: monatlicher Tagesgeldzins (Länge n_total_m)
    - `vap_basis_by_year`: Basiszins der Vorabpauschale je Kalenderjahr
    - `div_adj_arr`: kumulierter relativer Dividenden-Anpassungsfaktor (Länge n_total_m + 1)

    Bei `makro.dynamische_makro_zyklen=False` sind alle Raten exakt konstant.
    Bei `True` folgen Inflation, Tagesgeldzins, Vorabpauschalen-Basiszins und Dividendenrendite
    einem realistischen, reproduzierbaren Mean-Reverting-AR(1)-Makrozyklus um die gewählten Mittelwerte.
    """
    jahre_arr = np.arange(n_total_m + 1, dtype=float) / 12.0
    unique_years = sorted(set(int(y) for y in years))

    if not makro.dynamische_makro_zyklen:
        infl_arr = (1.0 + makro.inflation_pa) ** jahre_arr
        m_tg = (1.0 + tagesgeld_zins_pa) ** (1.0 / 12.0) - 1.0
        m_tg_zins_arr = np.full(n_total_m, m_tg, dtype=float)
        vap_basis_by_year = {y: makro.basiszins_vorabpauschale_pa for y in unique_years}
        div_adj_arr = np.ones(n_total_m + 1, dtype=float)
        return infl_arr, m_tg_zins_arr, vap_basis_by_year, div_adj_arr

    # Reproduzierbarer jährlicher AR(1)-Zins- & Inflationszyklus
    rng = np.random.default_rng(seed)
    n_yrs = len(unique_years)
    infl_y = np.zeros(n_yrs, dtype=float)
    tg_y = np.zeros(n_yrs, dtype=float)
    vap_y = np.zeros(n_yrs, dtype=float)
    div_delta_y = np.zeros(n_yrs, dtype=float)

    real_spread = tagesgeld_zins_pa - makro.inflation_pa
    cur_inf = makro.inflation_pa
    cur_tg = tagesgeld_zins_pa

    for idx in range(n_yrs):
        # Inflationsprozess: Persistenz 0.72, Schwankung ~1.1 Prozentpunkte um Zielwert
        shock_inf = rng.normal(0.0, 0.011)
        cur_inf = float(np.clip(0.72 * cur_inf + 0.28 * makro.inflation_pa + shock_inf, 0.00, 0.075))
        infl_y[idx] = cur_inf

        # Geldmarktzins / Tagesgeld reagiert verzögert auf Inflation + Realzins-Spread
        ziel_tg = cur_inf + real_spread
        shock_tg = rng.normal(0.0, 0.006)
        cur_tg = float(np.clip(0.68 * cur_tg + 0.32 * ziel_tg + shock_tg, 0.00, 0.085))
        tg_y[idx] = cur_tg

        # Basiszins der Vorabpauschale orientiert sich am langfristigen Zinsniveau
        vap_y[idx] = float(np.clip(makro.basiszins_vorabpauschale_pa + 0.80 * (cur_tg - tagesgeld_zins_pa), 0.00, 0.065))

        # Dividendenrendite schwankt leicht zyklisch um den Mittelwert (±0,4 Prozentpunkte)
        div_delta_y[idx] = float(np.clip(rng.normal(0.0, 0.003), -0.006, 0.006))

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
# 3. DATENLADEN (URSPRUNGSEXCEL msci_world_timeseries.xlsx)
# =============================================================================

def lade_historische_kurse(
    dateipfad: str | Path,
    sheet_name: str | int = "Tabelle1",
    skalierungsfaktor: float = 1e6,
    dividendenrendite_pa: float = 0.020,
    bereinige_ausreisser: bool = True,
) -> Tuple[pd.Series, List[str], Dict[str, object]]:
    pfad = Path(dateipfad)
    if not pfad.exists():
        raise FileNotFoundError(f"Datei nicht gefunden: {pfad}")

    if pfad.suffix.lower() in {".xlsx", ".xls"}:
        xls = pd.ExcelFile(pfad)
        blatt = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(pfad, sheet_name=blatt)
    else:
        blatt = "CSV"
        df = pd.read_csv(pfad)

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
        """Anteil der Brutto-Auszahlung, der dem Einkommensteuertarif unterliegt."""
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

    def netto_liquidationswert(self, nav_kurs: float, est_satz: float) -> float:
        return (self.anteile * nav_kurs) * (1.0 - self.eff_steuersatz(nav_kurs, est_satz))

    def entnehme_netto(self, ziel_netto: float, nav_kurs: float, est_satz: float) -> Tuple[float, float, float]:
        """Liefert (erhalten_netto, gezahlte_steuer, stpfl_einkommen_nom)."""
        wert = self.anteile * nav_kurs
        if ziel_netto <= 0.0 or wert <= 0.0:
            return 0.0, 0.0, 0.0
        stpfl_q = self.stpfl_anteil_quote(nav_kurs)
        tau = stpfl_q * est_satz
        avail = wert * (1.0 - tau)
        if avail <= ziel_netto:
            self.anteile = 0.0
            self.kostenbasis = 0.0
            return avail, wert - avail, wert * stpfl_q
        brutto_entn = ziel_netto / (1.0 - tau)
        frac = min(1.0, brutto_entn / wert)
        self.anteile *= (1.0 - frac)
        self.kostenbasis *= (1.0 - frac)
        return ziel_netto, brutto_entn - ziel_netto, brutto_entn * stpfl_q


def _baue_mantel_mischindex(
    m_preise: np.ndarray,
    w_monat: np.ndarray,
    ter_pa: float,
    mantel_gebuehr_pa: float,
    m_tg_zins_arr: np.ndarray,
) -> np.ndarray:
    n_total_m = len(m_preise) - 1
    m_eq_ret = (m_preise[1:] / m_preise[:-1]) * ((1.0 - ter_pa) ** (1.0 / 12.0)) - 1.0
    port_ret = w_monat * m_eq_ret + (1.0 - w_monat) * m_tg_zins_arr
    mantel_drag = (1.0 - mantel_gebuehr_pa) ** (1.0 / 12.0)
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
) -> Dict[str, Dict]:
    n_total_m = len(m_preise) - 1
    n_entn_m = n_total_m - n_anspar_monate
    n_total_yrs = n_total_m // 12

    jahre_arr = np.arange(n_total_m + 1, dtype=float) / 12.0
    infl_arr, m_tg_zins_arr, vap_basis_by_year, div_adj_arr = baue_makro_zeitreihen(
        n_total_m, years, makro, allokation.tagesgeld_zins_pa, seed=makro.makro_zyklus_seed + makro_seed_offset
    )
    m_preise_eff = m_preise * div_adj_arr

    w_monat_standard, schritt_map_etf = baue_aktienquoten_zeitplan(
        n_anspar_monate, n_entn_m, allokation, gleitpfad_erlaubt=True
    )
    w_monat_vers, _ = baue_aktienquoten_zeitplan(
        n_anspar_monate, n_entn_m, allokation, gleitpfad_erlaubt=allokation.versicherung_ablaufmanagement
    )

    nav_etf = m_preise_eff * ((1.0 - kosten.ter_pa - kosten.etf_depotgebuehr_pa) ** jahre_arr)
    nav_av = _baue_mantel_mischindex(m_preise_eff, w_monat_standard, kosten.ter_pa, kosten.av_depotgebuehr_pa, m_tg_zins_arr)
    nav_s3_n = _baue_mantel_mischindex(m_preise_eff, w_monat_vers, kosten.ter_pa, kosten.s3_netto_gamma_pa, m_tg_zins_arr)
    nav_s3_b = _baue_mantel_mischindex(m_preise_eff, w_monat_vers, kosten.ter_pa, kosten.s3_brutto_gamma_pa, m_tg_zins_arr)

    etf_y_start: Dict[int, float] = {}
    etf_y_end: Dict[int, float] = {}
    for idx_m in range(n_total_m + 1):
        y = int(years[idx_m])
        if y not in etf_y_start:
            etf_y_start[y] = float(nav_etf[idx_m])
        etf_y_end[y] = float(nav_etf[idx_m])

    # Wenn dynamische Makro-Zyklen aktiv sind und Dynamik == Ziel-Inflation, skaliere real-konstant mit infl_arr!
    if makro.dynamische_makro_zyklen and abs(makro.dynamik_sparrate_pa - makro.inflation_pa) < 1e-6:
        budgets_nom = start_budget_real * infl_arr[:n_anspar_monate]
    else:
        budgets_nom = start_budget_real * ((1.0 + makro.dynamik_sparrate_pa) ** jahre_arr[:n_anspar_monate])

    if makro.dynamische_makro_zyklen and abs(makro.dynamik_entnahme_pa - makro.inflation_pa) < 1e-6:
        ziele_nom = ziel_entnahme_real * infl_arr[n_anspar_monate:n_total_m]
    else:
        ziele_nom = ziel_entnahme_real * ((1.0 + makro.dynamik_entnahme_pa) ** jahre_arr[n_anspar_monate:n_total_m])

    planned_sum = float(np.sum(budgets_nom))
    alpha_monate = min(kosten.s3_brutto_alpha_monate, n_anspar_monate)
    alpha_pm = (planned_sum * kosten.s3_brutto_alpha_quote) / alpha_monate if alpha_monate > 0 else 0.0

    foerder_lims = 150.0 * ((1.0 + makro.dynamik_foerdergrenze_pa) ** jahre_arr[:n_anspar_monate])
    zulage_maxs = 45.0 * ((1.0 + makro.dynamik_foerdergrenze_pa) ** jahre_arr[:n_anspar_monate])

    eff_est_anspar = steuer.eff_est_anspar
    ea = ERTRAGSANTEIL_TABELLE.get(renteneintritt_alter, 0.17)
    ref_mon = steuer.steuererstattung_monat
    ord_keep = 1.0 - kosten.etf_ordergebuehr_quote
    cf_reb = allokation.cashflow_rebalancing_etf
    reform_m_idx = steuer.steuerreform_ab_jahr * 12 if steuer.steuerreform_aktiv else 10**9

    # Realistischer Referenz-Steuersatz für die monatliche Netto-Liquidationsbewertung im Ruhestand
    est_ref_plan_real = 12.0 * ziel_entnahme_real * 0.65

    configs = [
        ("Hybrid (Altersvorsorgedepot und ETF)", "hybrid", nav_av, nav_etf, None, 0.0, 0.0, 0.0),
        ("Freies ETF-Depot", "etf", nav_etf, nav_etf, None, 0.0, 0.0, 0.0),
        ("Altersvorsorgedepot komplett", "av", nav_av, nav_av, kosten.av_rentenfaktor_10k, 0.0, 0.0, 0.0),
        ("Schicht 3 Nettopolice", "netto_s3", nav_s3_n, nav_s3_n, kosten.s3_netto_rentenfaktor_10k, 0.0, 0.0, kosten.s3_netto_stueckkosten_pa),
        ("HARF22 Bruttopolice", "brutto_s3", nav_s3_b, nav_s3_b, kosten.s3_brutto_rentenfaktor_10k, alpha_pm, kosten.s3_brutto_beta_quote, kosten.s3_brutto_stueckkosten_pa),
    ]
    if strategien_filter is not None:
        filter_set = set(strategien_filter)
        configs = [c for c in configs if c[0] in filter_set]

    out: Dict[str, Dict] = {}
    for name, mode, p1, p2, rf_10k, a_pm, b_q, stueck_pa in configs:
        etf_k = FastFifoEtfKonto(steuer) if mode in ("etf", "hybrid") else None
        av_g = FastMantelKonto("av_gefoerdert", steuer) if mode in ("av", "hybrid") else None
        av_u = FastMantelKonto("av_ungefoerdert", steuer) if mode == "av" else None
        s3_k = FastMantelKonto("schicht3", steuer) if mode in ("netto_s3", "brutto_s3") else None

        pending_refund: Dict[int, float] = {}
        cum_eigen_real = 0.0
        cum_eigen_nom = 0.0
        cum_zulagen_real = 0.0
        cum_zulagen_nom = 0.0
        cum_vap_zins_real = 0.0
        cum_vap_zins_nom = 0.0
        cum_entn_steuer_real = 0.0
        cum_entn_steuer_nom = 0.0
        cum_dir_kosten_real = 0.0
        cum_dir_kosten_nom = 0.0
        tot_entn_real = 0.0
        tot_entn_nom = 0.0
        erschoepft_monat: Optional[int] = None
        leibrente_real: Optional[float] = None
        leibrente_nom: Optional[float] = None

        yr_netto_real = np.zeros(n_total_yrs + 1) if record_yearly_full else None
        yr_netto_nom = np.zeros(n_total_yrs + 1) if record_yearly_full else None

        m_brutto_real = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_netto_real = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_brutto_nom = np.zeros(n_total_m + 1) if record_monthly_full else None
        m_netto_nom = np.zeros(n_total_m + 1) if record_monthly_full else None

        def _abg_at(idx_m: int) -> float:
            return steuer.steuerreform_abg_neu if idx_m >= reform_m_idx else steuer.abgeltungssteuer

        def _est_snapshot_at(idx_m: int) -> float:
            return berechne_eff_est_satz_alter(steuer, est_ref_plan_real, reform_aktiv_jetzt=(idx_m >= reform_m_idx))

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
                    if mode == "hybrid":
                        ok = etf_k.kaufe_portfolio(yr, mo, ref, k2, w_now, ord_keep, cashflow_rebalancing=cf_reb)
                        cum_dir_kosten_nom += ok
                        cum_dir_kosten_real += ok / inf
                    elif mode == "av":
                        av_u.kaufe(ref, ref, k1)

            budget = float(budgets_nom[i])
            cum_eigen_nom += budget
            cum_eigen_real += budget / inf

            if mode == "etf":
                ok = etf_k.kaufe_portfolio(yr, mo, budget, k2, w_now, ord_keep, cashflow_rebalancing=cf_reb)
                cum_dir_kosten_nom += ok
                cum_dir_kosten_real += ok / inf
            elif mode in ("hybrid", "av"):
                f_lim, z_max = float(foerder_lims[i]), float(zulage_maxs[i])
                eigen_gef = budget if budget < f_lim else f_lim
                zul = z_max * (eigen_gef / f_lim) if f_lim > 0.0 else 0.0
                rest = budget - eigen_gef
                av_g.kaufe(eigen_gef + zul, eigen_gef, k1)
                cum_zulagen_nom += zul
                cum_zulagen_real += zul / inf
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
                abz = budget * b_q + (a_pm if i < alpha_monate else 0.0)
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

        # --- AUSZAHLPHASE (MIT PROGRESSIVER JAHRES-EST-VERFOLGUNG) ---
        w_aus = allokation.aktienquote_auszahl
        jahres_stpfl_est_real = 0.0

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
                if s3_k is not None and stueck_pa > 0.0:
                    abz = s3_k.ziehe_gebuehr_ab(stueck_pa, k1)
                    cum_dir_kosten_nom += abz
                    cum_dir_kosten_real += abz / inf

            if mo == ref_mon:
                ref = pending_refund.pop(yr - 1, 0.0)
                if ref > 0.0:
                    if mode == "hybrid":
                        ok = etf_k.kaufe_portfolio(yr, mo, ref, k2, w_aus, ord_keep, cashflow_rebalancing=cf_reb)
                        cum_dir_kosten_nom += ok
                        cum_dir_kosten_real += ok / inf
                    elif mode == "av":
                        av_u.kaufe(ref, ref, k1)

            # Aktueller Grenzsteuersatz im laufenden Steuerjahr (inkl. Progression über sonstige Rente + bisherige Jahres-Entnahmen)
            if steuer.progressiver_est_tarif:
                erwartete_jahres_stpfl = max(jahres_stpfl_est_real + ziel_entnahme_real, 12.0 * ziel_entnahme_real * 0.55)
                est_now = berechne_eff_est_satz_alter(steuer, erwartete_jahres_stpfl, ref_now)
            else:
                est_now = berechne_eff_est_satz_alter(steuer, 0.0, ref_now)

            ziel_nom = float(ziele_nom[m_rel])
            v_etf = etf_k.netto_liquidationswert(k2, abg_now, True) if (etf_k and etf_k.brutto_wert(k2) > 1e-6) else 0.0
            v_avg = av_g.netto_liquidationswert(k1, est_now) if (av_g and av_g.anteile > 1e-12) else 0.0
            v_avu = av_u.netto_liquidationswert(k1, est_now) if (av_u and av_u.anteile > 1e-12) else 0.0
            v_s3 = s3_k.netto_liquidationswert(k1, est_now) if (s3_k and s3_k.anteile > 1e-12) else 0.0
            avail = v_etf + v_avg + v_avu + v_s3

            if avail <= 1e-6:
                if erschoepft_monat is None:
                    erschoepft_monat = m_rel
            else:
                if avail <= ziel_nom and erschoepft_monat is None:
                    erschoepft_monat = m_rel
                eff_z = ziel_nom if ziel_nom < avail else avail
                inv_avail = eff_z / avail
                got_sum = 0.0
                tax_sum = 0.0
                stpfl_mon_nom = 0.0
                if v_etf > 0.0:
                    g, tx = etf_k.entnehme_portfolio_netto(v_etf * inv_avail, k2, w_aus, abg_now)
                    got_sum += g
                    tax_sum += tx
                if v_avg > 0.0:
                    g, tx, sp = av_g.entnehme_netto(v_avg * inv_avail, k1, est_now)
                    got_sum += g
                    tax_sum += tx
                    stpfl_mon_nom += sp
                if v_avu > 0.0:
                    g, tx, sp = av_u.entnehme_netto(v_avu * inv_avail, k1, est_now)
                    got_sum += g
                    tax_sum += tx
                    stpfl_mon_nom += sp
                if v_s3 > 0.0:
                    g, tx, sp = s3_k.entnehme_netto(v_s3 * inv_avail, k1, est_now)
                    got_sum += g
                    tax_sum += tx
                    stpfl_mon_nom += sp
                jahres_stpfl_est_real += stpfl_mon_nom / inf
                tot_entn_nom += got_sum
                tot_entn_real += got_sum / inf
                cum_entn_steuer_nom += tax_sum
                cum_entn_steuer_real += tax_sum / inf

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
            "rest_netto_real": rest_netto_real,
            "rest_netto_nom": n_f,
            "kum_entn_real": tot_entn_real,
            "kum_entn_nom": tot_entn_nom,
            "gesamt_netto_real": tot_entn_real + rest_netto_real,
            "gesamt_netto_nom": tot_entn_nom + n_f,
            "erschoepft_monat": erschoepft_monat,
            "leibrente_real": leibrente_real,
            "leibrente_nom": leibrente_nom,
            "yr_netto_real": yr_netto_real,
            "yr_netto_nom": yr_netto_nom,
            "m_brutto_real": m_brutto_real,
            "m_netto_real": m_netto_real,
            "m_brutto_nom": m_brutto_nom,
            "m_netto_nom": m_netto_nom,
        }
    return out


# =============================================================================
# 5. ANALYSE-METHODEN: DETERMINISTISCH + TORNADO, ROLLIEREND, BOOTSTRAP (KALIBRIERT)
# =============================================================================

def berechne_deterministisch_und_sensitivitaet(
    feste_rendite_pa: float,
    anspar_jahre: int,
    entnahme_jahre: int,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renteneintritt_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    gebuehren_grid: Sequence[float],
    steuer_grid: Sequence[float],
) -> Tuple[Dict[str, Dict], np.ndarray, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12

    dates = pd.date_range("2026-01-01", periods=n_tot_m + 1, freq="MS")
    jahre_x = np.arange(n_tot_m + 1, dtype=float) / 12.0
    p_arr = 100.0 * ((1.0 + feste_rendite_pa) ** jahre_x)
    y_arr = dates.year.to_numpy()
    mo_arr = dates.month.to_numpy()
    reine_aktien_allo = PortfolioAllokation(1.0, 1.0, 0.0, 0, 1)

    det_res = simuliere_pfad(
        p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
        start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
        renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
        allokation=reine_aktien_allo, record_monthly_full=True,
    )

    # 2D-Sensitivitätsmatrix (hier bewusst mit expliziten Steuersätzen aus steuer_grid, ohne Progressiv-Override)
    mat_hyb_real = np.zeros((len(steuer_grid), len(gebuehren_grid)))
    mat_av_real = np.zeros((len(steuer_grid), len(gebuehren_grid)))
    mat_hyb_nom = np.zeros((len(steuer_grid), len(gebuehren_grid)))
    mat_av_nom = np.zeros((len(steuer_grid), len(gebuehren_grid)))
    gew = np.empty((len(steuer_grid), len(gebuehren_grid)), dtype=object)

    for ri, st_a in enumerate(steuer_grid):
        st_c = replace(steuer, steuersatz_alter=st_a, progressiver_est_tarif=False)
        for ci, gb in enumerate(gebuehren_grid):
            k_c = replace(kosten, av_depotgebuehr_pa=gb)
            erg = simuliere_pfad(
                p_arr, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
                start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
                renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=st_c, kosten=k_c,
                allokation=reine_aktien_allo,
                strategien_filter=[
                    "Hybrid (Altersvorsorgedepot und ETF)",
                    "Altersvorsorgedepot komplett",
                    "Freies ETF-Depot",
                ],
            )
            vh_r = erg["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_real"]
            va_r = erg["Altersvorsorgedepot komplett"]["gesamt_netto_real"]
            ve_r = erg["Freies ETF-Depot"]["gesamt_netto_real"]
            mat_hyb_real[ri, ci] = (vh_r - ve_r) / 1000.0
            mat_av_real[ri, ci] = (va_r - ve_r) / 1000.0

            vh_n = erg["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_nom"]
            va_n = erg["Altersvorsorgedepot komplett"]["gesamt_netto_nom"]
            ve_n = erg["Freies ETF-Depot"]["gesamt_netto_nom"]
            mat_hyb_nom[ri, ci] = (vh_n - ve_n) / 1000.0
            mat_av_nom[ri, ci] = (va_n - ve_n) / 1000.0

            cand = {
                "Hybrid (Altersvorsorgedepot und ETF)": vh_r,
                "Altersvorsorgedepot komplett": va_r,
                "Freies ETF-Depot": ve_r,
            }
            gew[ri, ci] = max(cand, key=cand.get)

    # Tornado-Einflussanalyse: Wie stark ändert jede Schlüsselvariable das Ergebnis (Hybrid real & Vorteil ggü. ETF)?
    base_hyb_real = det_res["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_real"]
    base_hyb_nom = det_res["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_nom"]
    base_delta_real = base_hyb_real - det_res["Freies ETF-Depot"]["gesamt_netto_real"]
    base_delta_nom = base_hyb_nom - det_res["Freies ETF-Depot"]["gesamt_netto_nom"]

    def _eval_case(r_pa=feste_rendite_pa, sb=start_budget_real, m_c=makro, st_c=steuer, k_c=kosten) -> Tuple[float, float, float, float]:
        pa_case = 100.0 * ((1.0 + r_pa) ** jahre_x)
        e = simuliere_pfad(
            pa_case, y_arr, mo_arr, n_anspar_monate=n_anspar_m,
            start_budget_real=sb, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renteneintritt_alter, makro=m_c, steuer=st_c, kosten=k_c,
            allokation=reine_aktien_allo,
            strategien_filter=["Hybrid (Altersvorsorgedepot und ETF)", "Freies ETF-Depot"],
        )
        hr = e["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_real"]
        hn = e["Hybrid (Altersvorsorgedepot und ETF)"]["gesamt_netto_nom"]
        dr = hr - e["Freies ETF-Depot"]["gesamt_netto_real"]
        dn = hn - e["Freies ETF-Depot"]["gesamt_netto_nom"]
        return hr, hn, dr, dn

    tornado_specs = [
        (
            "Feste Jahresrendite",
            f"{max(0.01, feste_rendite_pa - 0.02) * 100:.1f} %",
            f"{(feste_rendite_pa + 0.02) * 100:.1f} %",
            dict(r_pa=max(0.01, feste_rendite_pa - 0.02)),
            dict(r_pa=feste_rendite_pa + 0.02),
        ),
        (
            "Monatliche Sparrate (real)",
            f"{max(100.0, start_budget_real - 100.0):,.0f} Euro".replace(",", "."),
            f"{(start_budget_real + 100.0):,.0f} Euro".replace(",", "."),
            dict(sb=max(100.0, start_budget_real - 100.0)),
            dict(sb=start_budget_real + 100.0),
        ),
        (
            "Inflation pro Jahr",
            f"{max(0.0, makro.inflation_pa - 0.01) * 100:.1f} %",
            f"{(makro.inflation_pa + 0.01) * 100:.1f} %",
            dict(m_c=replace(makro, inflation_pa=max(0.0, makro.inflation_pa - 0.01), dynamik_sparrate_pa=max(0.0, makro.inflation_pa - 0.01), dynamik_entnahme_pa=max(0.0, makro.inflation_pa - 0.01))),
            dict(m_c=replace(makro, inflation_pa=makro.inflation_pa + 0.01, dynamik_sparrate_pa=makro.inflation_pa + 0.01, dynamik_entnahme_pa=makro.inflation_pa + 0.01)),
        ),
        (
            "Depotgebühr Altersvorsorgedepot",
            "0,0 %",
            "0,8 %",
            dict(k_c=replace(kosten, av_depotgebuehr_pa=0.0)),
            dict(k_c=replace(kosten, av_depotgebuehr_pa=0.008)),
        ),
        (
            "Steuersatz im Ruhestand",
            "24 % (flach)",
            "42 % (flach)",
            dict(st_c=replace(steuer, steuersatz_alter=0.24, progressiver_est_tarif=False)),
            dict(st_c=replace(steuer, steuersatz_alter=0.42, progressiver_est_tarif=False)),
        ),
        (
            "Basiszins Vorabpauschale",
            "0,5 %",
            "4,0 %",
            dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.005)),
            dict(m_c=replace(makro, basiszins_vorabpauschale_pa=0.040)),
        ),
    ]

    tornado_rows = []
    for var_name, lbl_low, lbl_high, kw_low, kw_high in tornado_specs:
        hr_l, hn_l, dr_l, dn_l = _eval_case(**kw_low)
        hr_h, hn_h, dr_h, dn_h = _eval_case(**kw_high)
        tornado_rows.append({
            "Variable": var_name,
            "Label_Niedrig": lbl_low,
            "Label_Hoch": lbl_high,
            "Hyb_Real_Niedrig": hr_l - base_hyb_real,
            "Hyb_Real_Hoch": hr_h - base_hyb_real,
            "Hyb_Nom_Niedrig": hn_l - base_hyb_nom,
            "Hyb_Nom_Hoch": hn_h - base_hyb_nom,
            "Delta_Real_Niedrig": dr_l - base_delta_real,
            "Delta_Real_Hoch": dr_h - base_delta_real,
            "Delta_Nom_Niedrig": dn_l - base_delta_nom,
            "Delta_Nom_Hoch": dn_h - base_delta_nom,
            "Basis_Hyb_Real": base_hyb_real,
            "Basis_Hyb_Nom": base_hyb_nom,
            "Basis_Delta_Real": base_delta_real,
            "Basis_Delta_Nom": base_delta_nom,
        })
    df_tornado = pd.DataFrame(tornado_rows)

    cols = [f"{g * 100:.1f} %" for g in gebuehren_grid]
    idx = [f"{s * 100:.0f} %" for s in steuer_grid]
    return (
        det_res,
        jahre_x,
        pd.DataFrame(mat_hyb_real, index=idx, columns=cols),
        pd.DataFrame(mat_av_real, index=idx, columns=cols),
        pd.DataFrame(mat_hyb_nom, index=idx, columns=cols),
        pd.DataFrame(mat_av_nom, index=idx, columns=cols),
        pd.DataFrame(gew, index=idx, columns=cols),
        df_tornado,
    )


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
    Verbesserter Moving-Block-Bootstrap:
    - Konservative Drift-Dämpfung (z. B. -1,5 % p.a. gegenüber 1972-2023 Historie)
    - Optionale sanfte Mean-Reversion (Bewertungskorridor gegen 16–100-Mio-Euro-Ausreißer)
    """
    m_vals = kurse_m.to_numpy()
    m_ret = m_vals[1:] / m_vals[:-1]
    log_ret = np.log(m_ret)
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12

    max_start = len(log_ret) - block_monate
    n_blocks = int(np.ceil(n_tot_m / block_monate))
    synth_dates = pd.date_range("2025-01-01", periods=n_tot_m + 1, freq="MS")
    rng = np.random.default_rng(seed)

    base_mu_m = float(np.mean(log_ret))
    target_mu_m = base_mu_m - np.log(1.0 + max(0.0, kalibrierung.drift_daempfung_pa)) / 12.0
    drift_shift_m = target_mu_m - base_mu_m
    kappa_m = kalibrierung.mean_reversion_staerke_pa / 12.0

    paths = np.empty((n_pfade, n_tot_m + 1), dtype=float)
    for idx in range(n_pfade):
        starts = rng.integers(0, max_start + 1, size=n_blocks)
        sampled_log = np.concatenate([log_ret[s : s + block_monate] for s in starts])[:n_tot_m] + drift_shift_m

        if kalibrierung.mean_reversion_aktiv:
            log_p = np.empty(n_tot_m + 1, dtype=float)
            log_p[0] = 0.0
            for t in range(n_tot_m):
                dev = log_p[t] - target_mu_m * t
                log_p[t + 1] = log_p[t] + sampled_log[t] - kappa_m * dev
            paths[idx, :] = 100.0 * np.exp(log_p)
        else:
            paths[idx, 0] = 100.0
            paths[idx, 1:] = 100.0 * np.exp(np.cumsum(sampled_log))

    return paths, synth_dates.year.to_numpy(), synth_dates.month.to_numpy()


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
        )
        best_val = max(v["gesamt_netto_real"] for v in erg.values())
        for s in STRATEGIEN_REIHENFOLGE:
            v = erg[s]
            pfade_real[s][w_i, :] = v["yr_netto_real"]
            pfade_nom[s][w_i, :] = v["yr_netto_nom"]
            em = v["erschoepft_monat"]
            if em is not None:
                pleite_entn[s][w_i, :] = (np.arange(entnahme_jahre + 1) * 12) > em
            rows.append({
                "Startdatum": m_dates[w],
                "Strategie": s,
                "Rentenbeg_Real": v["rentenbeg_netto_real"],
                "Rentenbeg_Nom": v["rentenbeg_netto_nom"],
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
            "Median Gesamtvermögen nach Steuern (Euro)",
            "Mittelwert Gesamtvermögen nach Steuern (Euro)",
            "Minimum Gesamtvermögen nach Steuern (Euro)",
            "10. Perzentil Gesamtvermögen nach Steuern (Euro)",
            "90. Perzentil Gesamtvermögen nach Steuern (Euro)",
            "Maximum Gesamtvermögen nach Steuern (Euro)",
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

    return {
        "roh": roh,
        "summary_real": _agg_summary(True),
        "summary_nom": _agg_summary(False),
        "pfade_real": pfade_real,
        "pfade_nom": pfade_nom,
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
    rentenbeg_real_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    rentenbeg_nom_mat = {s: np.zeros(n_pfade) for s in STRATEGIEN_REIHENFOLGE}
    lr_start_real = {s: np.full(n_pfade, np.nan) for s in STRATEGIEN_REIHENFOLGE}
    lr_start_nom = {s: np.full(n_pfade, np.nan) for s in STRATEGIEN_REIHENFOLGE}

    for p_idx in range(n_pfade):
        erg = simuliere_pfad(
            paths[p_idx], s_years, s_months, n_anspar_monate=n_anspar_m,
            start_budget_real=start_budget_real, ziel_entnahme_real=ziel_entnahme_real,
            renteneintritt_alter=renten_alter, makro=makro, steuer=steuer, kosten=kosten,
            allokation=allokation, record_yearly_full=True, makro_seed_offset=p_idx,
        )
        for s in STRATEGIEN_REIHENFOLGE:
            v = erg[s]
            pfade_real[s][p_idx, :] = v["yr_netto_real"]
            pfade_nom[s][p_idx, :] = v["yr_netto_nom"]
            gesamt_real_mat[s][p_idx] = v["gesamt_netto_real"]
            gesamt_nom_mat[s][p_idx] = v["gesamt_netto_nom"]
            rentenbeg_real_mat[s][p_idx] = v["rentenbeg_netto_real"]
            rentenbeg_nom_mat[s][p_idx] = v["rentenbeg_netto_nom"]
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
        r_map = rentenbeg_real_mat if is_real else rentenbeg_nom_mat
        l_map = lr_start_real if is_real else lr_start_nom
        rows = []
        for s in STRATEGIEN_REIHENFOLGE:
            g = g_map[s]
            row = {
                "Strategie": s,
                "Median Kapital zu Rentenbeginn nach Steuern (Euro)": round(float(np.median(r_map[s]))),
                "Median Gesamtvermögen nach Steuern (Euro)": round(float(np.median(g))),
                "Mittelwert Gesamtvermögen nach Steuern (Euro)": round(float(np.mean(g))),
                "Minimum Gesamtvermögen nach Steuern (Euro)": round(float(np.min(g))),
                "10. Perzentil Gesamtvermögen nach Steuern (Euro)": round(float(np.percentile(g, 10))),
                "90. Perzentil Gesamtvermögen nach Steuern (Euro)": round(float(np.percentile(g, 90))),
                "Maximum Gesamtvermögen nach Steuern (Euro)": round(float(np.max(g))),
                "Pleitewahrscheinlichkeit bis Endalter (Prozent)": round(float(pleite_df.iloc[-1][s]), 1),
                "Median Start-Leibrente pro Monat nach Steuern (Euro)": (
                    round(float(np.nanmedian(l_map[s]))) if not np.all(np.isnan(l_map[s])) else None
                ),
            }
            if 85 in pleite_df.index:
                row["Pleitewahrscheinlichkeit bis Alter 85 (Prozent)"] = round(float(pleite_df.loc[85, s]), 1)
            rows.append(row)
        return pd.DataFrame(rows).sort_values("Median Gesamtvermögen nach Steuern (Euro)", ascending=False).reset_index(drop=True)

    return {
        "summary_real": _build_boot_summary(True),
        "summary_nom": _build_boot_summary(False),
        "pfade_real": pfade_real,
        "pfade_nom": pfade_nom,
        "pleite_kurve": pleite_df,
        "alter_full": alter_full,
        "alter_entn": alter_entn,
        "anspar_jahre": anspar_j,
        "entnahme_jahre": entn_j,
        "start_alter": start_alter,
        "renten_alter": renten_alter,
        "end_alter": end_alter,
        "n_pfade": n_pfade,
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
    is_real: bool = True,
) -> pd.DataFrame:
    n_anspar_m = anspar_jahre * 12
    n_tot_m = (anspar_jahre + entnahme_jahre) * 12
    max_pfade = 36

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
        step = max(1, max_w // max_pfade)
        pfade = [
            (m_vals[w : w + n_tot_m + 1], m_years[w : w + n_tot_m + 1], m_months[w : w + n_tot_m + 1], idx_p)
            for idx_p, w in enumerate(range(0, max_w, step))
        ]
    else:
        paths_all, y_arr, mo_arr = _generiere_bootstrap_pfade_kalibriert(
            kurse_m, anspar_jahre, entnahme_jahre, n_boot_pfade, block_monate, seed, kalibrierung
        )
        if paths_all.shape[0] <= max_pfade:
            idx_sel = np.arange(paths_all.shape[0])
        else:
            order = np.argsort(paths_all[:, -1])
            idx_sel = order[np.linspace(0, paths_all.shape[0] - 1, max_pfade, dtype=int)]
        pfade = [(paths_all[i], y_arr, mo_arr, int(i)) for i in idx_sel]

    infl_start = (1.0 + makro.inflation_pa) ** anspar_jahre
    infl_ende = (1.0 + makro.inflation_pa) ** (anspar_jahre + entnahme_jahre)
    spar_dyn_10 = (1.0 + makro.dynamik_sparrate_pa) ** min(10, anspar_jahre)
    spar_dyn_ende = (1.0 + makro.dynamik_sparrate_pa) ** anspar_jahre

    rows = []
    for s in strategien:
        def _pleite_quote(sparrate: float, rente: float) -> float:
            pleiten = 0
            for p_arr, y_a, mo_a, seed_off in pfade:
                erg = simuliere_pfad(
                    p_arr, y_a, mo_a, n_anspar_monate=n_anspar_m,
                    start_budget_real=sparrate, ziel_entnahme_real=rente,
                    renteneintritt_alter=renteneintritt_alter, makro=makro, steuer=steuer, kosten=kosten,
                    allokation=allokation, strategien_filter=[s], makro_seed_offset=seed_off,
                )
                if erg[s]["erschoepft_monat"] is not None:
                    pleiten += 1
            return 100.0 * pleiten / len(pfade)

        lo_s, hi_s = 25.0, max(1200.0, wunsch_rente_real * 0.6)
        while _pleite_quote(hi_s, wunsch_rente_real) > max_pleite_pct and hi_s < 15000.0:
            hi_s *= 1.8
        for _ in range(8):
            mid = 0.5 * (lo_s + hi_s)
            if _pleite_quote(mid, wunsch_rente_real) <= max_pleite_pct:
                hi_s = mid
            else:
                lo_s = mid
        req_sparrate_real = hi_s

        lo_r, hi_r = 100.0, max(3000.0, aktuelle_sparrate_real * 12.0)
        while _pleite_quote(aktuelle_sparrate_real, hi_r) <= max_pleite_pct and hi_r < 25000.0:
            hi_r *= 1.6
        for _ in range(8):
            mid = 0.5 * (lo_r + hi_r)
            if _pleite_quote(aktuelle_sparrate_real, mid) <= max_pleite_pct:
                lo_r = mid
            else:
                hi_r = mid
        sichere_rente_real = lo_r

        if is_real:
            rows.append({
                "Strategie": s,
                "Sichere monatliche Netto-Rente bei aktueller Sparrate (Euro, real)": round(sichere_rente_real),
                "Erforderliche monatliche Start-Sparrate für Wunschrente (Euro, real)": round(req_sparrate_real),
                "Gesamter realer Eigenaufwand für Wunschrente (Euro, real)": round(req_sparrate_real * 12 * anspar_jahre),
            })
        else:
            rows.append({
                "Strategie": s,
                "Sichere monatliche Netto-Rente zu Rentenbeginn (Euro, nominal)": round(sichere_rente_real * infl_start),
                "Sichere monatliche Netto-Rente am Ende der Entnahme (Euro, nominal)": round(sichere_rente_real * infl_ende),
                "Erforderliche monatliche Sparrate zu Beginn (Euro, nominal)": round(req_sparrate_real),
                f"Erforderliche monatliche Sparrate nach {min(10, anspar_jahre)} Jahren (Euro, nominal)": round(req_sparrate_real * spar_dyn_10),
                "Erforderliche monatliche Sparrate im letzten Sparjahr (Euro, nominal)": round(req_sparrate_real * spar_dyn_ende),
            })
    return pd.DataFrame(rows)


# =============================================================================
# 6. PLOTLY-VISUALISIERUNGEN (INKL. ZERLEGUNGS-BALKEN, TORNADO & PERZENTIL-VERGLEICH)
# =============================================================================

def _fmt_eur(val: float) -> str:
    return f"{val:,.0f} Euro".replace(",", ".")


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


def _base_plotly_layout(
    title_main: str,
    title_sub: str,
    x_title: str,
    y_title: str,
    height: int = 560,
    bottom_margin: int = 145,
    legend_y: float = -0.22,
) -> Dict[str, Any]:
    title_html = (
        f"<b>{title_main}</b>"
        f"<br><span style='font-size:12px;font-weight:normal;color:#1E293B'>{title_sub}</span>"
    )
    return {
        "template": "plotly_white",
        "separators": ",.",
        "title": {
            "text": title_html,
            "font": {
                "size": 15,
                "color": "#0F172A",
                "family": "Inter, Segoe UI, sans-serif",
            },
            "x": 0.0,
            "xanchor": "left",
            "y": 0.96,
            "yanchor": "top",
        },
        "font": {
            "family": "Inter, Segoe UI, sans-serif",
            "size": 12,
            "color": "#0F172A",
        },
        "paper_bgcolor": "#FFFFFF",
        "plot_bgcolor": "#FFFFFF",
        "height": height,
        "hovermode": "x unified",
        "hoverlabel": {
            "bgcolor": "#FFFFFF",
            "bordercolor": "#94A3B8",
            "font": {"size": 12, "color": "#0F172A"},
        },
        "margin": {"l": 92, "r": 28, "t": 82, "b": bottom_margin},
        "xaxis": {
            "title": {
                "text": x_title,
                "font": {"size": 12, "color": "#0F172A"},
                "standoff": 12,
            },
            "showgrid": True,
            "gridcolor": "#CBD5E1",
            "gridwidth": 1,
            "zeroline": False,
            "linecolor": "#64748B",
            "tickfont": {"color": "#0F172A"},
        },
        "yaxis": {
            "title": {
                "text": y_title,
                "font": {"size": 12, "color": "#0F172A"},
                "standoff": 10,
            },
            "showgrid": True,
            "gridcolor": "#CBD5E1",
            "gridwidth": 1,
            "zeroline": True,
            "zerolinecolor": "#64748B",
            "linecolor": "#64748B",
            "tickfont": {"color": "#0F172A"},
            "tickformat": ",.0f",
        },
        "legend": {
            "orientation": "h",
            "yanchor": "top",
            "y": legend_y,
            "xanchor": "left",
            "x": 0.0,
            "bgcolor": "#F8FAFC",
            "bordercolor": "#94A3B8",
            "borderwidth": 1,
            "font": {"size": 11, "color": "#0F172A"},
            "tracegroupgap": 6,
        },
    }


def plot_deterministischer_verlauf_plotly(
    det_res: Dict[str, Dict], jahre_x: np.ndarray, anspar_jahre: int, feste_rendite_pa: float, is_real: bool
) -> go.Figure:
    sort_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
    order = sorted(det_res.keys(), key=lambda k: det_res[k][sort_key], reverse=True)
    key_m = "m_netto_real" if is_real else "m_netto_nom"
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"

    fig = go.Figure()
    fig.add_vrect(x0=0, x1=anspar_jahre, fillcolor="#EFF6FF", opacity=0.52, layer="below", line_width=0)
    fig.add_vrect(x0=anspar_jahre, x1=float(jahre_x[-1]), fillcolor="#FEFCE8", opacity=0.52, layer="below", line_width=0)
    fig.add_vline(x=anspar_jahre, line_dash="dash", line_color="#475569", line_width=1.3)

    fig.add_annotation(x=0.015, y=0.96, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="top",
                       font=dict(size=11, color="#1E3A8A"), bgcolor="rgba(255,255,255,0.85)", bordercolor="#BFDBFE", borderpad=3)
    fig.add_annotation(x=0.985, y=0.96, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="top",
                       font=dict(size=11, color="#854D0E"), bgcolor="rgba(255,255,255,0.85)", bordercolor="#FDE68A", borderpad=3)

    for s in order:
        fig.add_trace(go.Scatter(
            x=jahre_x, y=det_res[s][key_m], mode="lines", name=s,
            line=dict(color=COLORS[s], dash=PLOTLY_DASH[s], width=2.8 if "Hybrid" in s else 2.2),
            hovertemplate="%{y:,.0f} Euro",
        ))

    layout = _base_plotly_layout(
        title_main="Deterministischer Netto-Kapitalstock bei fester Verzinsung",
        title_sub=f"Feste Jahresrendite: {feste_rendite_pa * 100:.2f} Prozent vor Produktkosten | Darstellung: {unit_lbl}".replace(".", ","),
        x_title="Simulationsjahr (0 = Beginn der Einzahlphase)",
        y_title=f"Netto-Kapitalstock ({unit_lbl})",
        height=560, bottom_margin=140, legend_y=-0.22,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    layout["xaxis"]["hoverformat"] = ".1f"
    fig.update_layout(**layout)
    return fig


def plot_vermoegens_und_abzugszerlegung_plotly(det_res: Dict[str, Dict], is_real: bool) -> go.Figure:
    """
    NEUE ANSICHT 1: Zweiseitiger Balkenvergleich – links Gesamtvermögen nach Steuern
    (Auszahlungen + Restkapital), rechts direkte Kosten und Steuerabzüge.
    """
    unit_lbl = "real" if is_real else "nominal"
    g_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
    order = sorted(det_res.keys(), key=lambda k: det_res[k][g_key], reverse=False)  # unten nach oben

    entn = [det_res[k]["kum_entn_real" if is_real else "kum_entn_nom"] for k in order]
    rest = [det_res[k]["rest_netto_real" if is_real else "rest_netto_nom"] for k in order]
    dir_k = [det_res[k]["direkte_kosten_real" if is_real else "direkte_kosten_nom"] for k in order]
    vap_s = [det_res[k]["vap_steuer_real" if is_real else "vap_steuer_nom"] for k in order]
    ent_s = [det_res[k]["entn_steuer_real" if is_real else "entn_steuer_nom"] for k in order]
    lat_s = [det_res[k]["latente_reststeuer_real" if is_real else "latente_reststeuer_nom"] for k in order]

    fig = make_subplots(
        rows=1, cols=2,
        shared_yaxes=True,
        horizontal_spacing=0.10,
        subplot_titles=(
            f"<b>Gesamtvermögen nach Steuern</b><br><span style='font-size:11.5px;color:#475569'>Entnahmen plus Restkapital ({unit_lbl})</span>",
            f"<b>Steuern und direkte Produktkosten</b><br><span style='font-size:11.5px;color:#475569'>Ohne laufende prozentuale Guthabengebühren ({unit_lbl})</span>",
        ),
    )

    fig.add_trace(go.Bar(y=order, x=entn, orientation="h", name="Kumulierte Netto-Auszahlungen",
                         marker_color="#0284C7", hovertemplate="%{x:,.0f} Euro"), row=1, col=1)
    fig.add_trace(go.Bar(y=order, x=rest, orientation="h", name="Restkapital nach Steuern",
                         marker_color="#0F766E", hovertemplate="%{x:,.0f} Euro"), row=1, col=1)

    fig.add_trace(go.Bar(y=order, x=dir_k, orientation="h", name="Direkte Kosten (Abschluss, Beitrag, Stück)",
                         marker_color="#BE123C", hovertemplate="%{x:,.0f} Euro"), row=1, col=2)
    fig.add_trace(go.Bar(y=order, x=vap_s, orientation="h", name="Laufende Steuern (Vorabpauschale und Zinsen)",
                         marker_color="#6D28D9", hovertemplate="%{x:,.0f} Euro"), row=1, col=2)
    fig.add_trace(go.Bar(y=order, x=ent_s, orientation="h", name="Auszahlungssteuern",
                         marker_color="#D97706", hovertemplate="%{x:,.0f} Euro"), row=1, col=2)
    fig.add_trace(go.Bar(y=order, x=lat_s, orientation="h", name="Latente Steuer auf Restkapital",
                         marker_color="#94A3B8", hovertemplate="%{x:,.0f} Euro"), row=1, col=2)

    fig.update_layout(
        template="plotly_white",
        separators=",.",
        barmode="stack",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#1E293B"),
        height=500,
        margin=dict(l=220, r=30, t=80, b=135),
        legend=dict(
            orientation="h", yanchor="top", y=-0.22, xanchor="left", x=0.0,
            bgcolor="#F8FAFC", bordercolor="#DCE3EC", borderwidth=1,
            font=dict(size=11, color="#1E293B"),
        ),
    )
    for ann in fig.layout.annotations:
        ann.yshift = 10
        ann.font.size = 13

    fig.update_xaxes(title_text=f"Euro ({unit_lbl})", tickformat=",.0f", showgrid=True, gridcolor="#E2E8F0", row=1, col=1)
    fig.update_xaxes(title_text=f"Euro ({unit_lbl})", tickformat=",.0f", showgrid=True, gridcolor="#E2E8F0", row=1, col=2)
    return fig


def plot_tornado_einfluss_plotly(df_tornado: pd.DataFrame, ziel_modus: str, is_real: bool) -> go.Figure:
    """
    NEUE ANSICHT 2: Tornado-Diagramm zur übersichtlichen Darstellung der Variablen-Abhängigkeiten.
    """
    unit_lbl = "real" if is_real else "nominal"
    if ziel_modus.startswith("Vorteil"):
        col_l = "Delta_Real_Niedrig" if is_real else "Delta_Nom_Niedrig"
        col_h = "Delta_Real_Hoch" if is_real else "Delta_Nom_Hoch"
        basis_v = float(df_tornado["Basis_Delta_Real" if is_real else "Basis_Delta_Nom"].iloc[0])
        title_m = "Einfluss-Analyse (Tornado): Treiber des Vorteils Hybrid gegenüber freiem ETF-Depot"
    else:
        col_l = "Hyb_Real_Niedrig" if is_real else "Hyb_Nom_Niedrig"
        col_h = "Hyb_Real_Hoch" if is_real else "Hyb_Nom_Hoch"
        basis_v = float(df_tornado["Basis_Hyb_Real" if is_real else "Basis_Hyb_Nom"].iloc[0])
        title_m = "Einfluss-Analyse (Tornado): Treiber des Gesamtvermögens (Hybrid-Modell)"

    df_s = df_tornado.copy()
    df_s["Span"] = (df_s[col_h] - df_s[col_l]).abs()
    df_s = df_s.sort_values("Span", ascending=True)

    fig = go.Figure()
    fig.add_vline(x=0.0, line_color="#1E293B", line_width=1.6)

    fig.add_trace(go.Bar(
        y=df_s["Variable"],
        x=df_s[col_l],
        orientation="h",
        name="Niedrigerer Parameterwert",
        marker_color="#2563EB",
        customdata=df_s["Label_Niedrig"],
        hovertemplate="%{y}<br>Wert: %{customdata}<br>Änderung gegen Basis: %{x:+,.0f} Euro<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=df_s["Variable"],
        x=df_s[col_h],
        orientation="h",
        name="Höherer Parameterwert",
        marker_color="#0F766E",
        customdata=df_s["Label_Hoch"],
        hovertemplate="%{y}<br>Wert: %{customdata}<br>Änderung gegen Basis: %{x:+,.0f} Euro<extra></extra>",
    ))

    layout = _base_plotly_layout(
        title_main=title_m,
        title_sub=f"Abweichung vom aktuellen Basisszenario ({_fmt_eur(basis_v)}, {unit_lbl}) bei Einzelvariation jeder Variable",
        x_title=f"Veränderung gegenüber aktuellem Basisszenario (Euro, {unit_lbl})",
        y_title="",
        height=490, bottom_margin=120, legend_y=-0.24,
    )
    layout["barmode"] = "overlay"
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 215
    layout["xaxis"]["tickformat"] = "+,.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_strategie_verteilung_vergleich_plotly(
    summary_df: pd.DataFrame, methode_label: str, unit_lbl: str
) -> go.Figure:
    """
    NEUE ANSICHT 3 (Methoden A & B): Perzentil-Vergleich (P10 – Median – P90) aller 5 Strategien auf einen Blick.
    """
    df_s = summary_df.sort_values("Median Gesamtvermögen nach Steuern (Euro)", ascending=True)
    y_lbls = df_s["Strategie"].tolist()
    p10 = df_s["10. Perzentil Gesamtvermögen nach Steuern (Euro)"].to_numpy()
    med = df_s["Median Gesamtvermögen nach Steuern (Euro)"].to_numpy()
    p90 = df_s["90. Perzentil Gesamtvermögen nach Steuern (Euro)"].to_numpy()
    pleite_col = [c for c in df_s.columns if "Pleitewahrscheinlichkeit" in c][0]
    pleiten = df_s[pleite_col].to_numpy()

    fig = go.Figure()
    # Balken von P10 bis P90
    fig.add_trace(go.Bar(
        y=y_lbls,
        x=p90 - p10,
        base=p10,
        orientation="h",
        name="Kernbereich (10. bis 90. Perzentil)",
        marker=dict(color="rgba(15, 118, 110, 0.24)", line=dict(color="#0F766E", width=1.4)),
        customdata=np.column_stack([p10, med, p90, pleiten]),
        hovertemplate=(
            "<b>%{y}</b><br>"
            "10. Perzentil (Pechpfad): %{customdata[0]:,.0f} Euro<br>"
            "Median: %{customdata[1]:,.0f} Euro<br>"
            "90. Perzentil (Glückspfad): %{customdata[2]:,.0f} Euro<br>"
            "Pleitewahrscheinlichkeit: %{customdata[3]:.1f} Prozent<extra></extra>"
        ),
    ))
    fig.add_trace(go.Scatter(
        y=y_lbls,
        x=med,
        mode="markers+text",
        name="Median (mittleres Ergebnis)",
        marker=dict(color="#0F766E", size=12, line=dict(color="#FFFFFF", width=1.5)),
        text=[f"Median: {_fmt_eur(m)}" for m in med],
        textposition="top center",
        textfont=dict(size=10.5, color="#1E293B"),
        hoverinfo="skip",
    ))

    layout = _base_plotly_layout(
        title_main=f"{methode_label}: Vergleich der Schwankungsbreite aller Strategien",
        title_sub=f"Balken = Kernbereich vom 10. bis 90. Perzentil | Punkt = Median ({unit_lbl})",
        x_title=f"Gesamtvermögen nach Steuern (Euro, {unit_lbl})",
        y_title="",
        height=470, bottom_margin=120, legend_y=-0.24,
    )
    layout["hovermode"] = "closest"
    layout["margin"]["l"] = 225
    layout["xaxis"]["tickformat"] = ",.0f"
    layout["xaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["tickformat"] = ""
    fig.update_layout(**layout)
    return fig


def plot_heatmap_duo_plotly(
    df_hyb: pd.DataFrame, df_av: pd.DataFrame, df_gew: pd.DataFrame, unit_label: str
) -> go.Figure:
    vmin = min(-10.0, float(df_av.to_numpy().min()), float(df_hyb.to_numpy().min()))
    vmax = max(10.0, float(df_av.to_numpy().max()), float(df_hyb.to_numpy().max()))
    z_lim = max(abs(vmin), abs(vmax))

    fig = make_subplots(
        rows=1, cols=2,
        shared_yaxes=True,
        horizontal_spacing=0.11,
        subplot_titles=(
            f"<b>Hybrid minus Freies ETF-Depot</b><br><span style='font-size:11.5px;color:#475569'>Unterschied in Tausend Euro ({unit_label})</span>",
            f"<b>Altersvorsorgedepot komplett minus Freies ETF-Depot</b><br><span style='font-size:11.5px;color:#475569'>Unterschied in Tausend Euro ({unit_label})</span>",
        ),
    )

    colorscale = [
        [0.0, "#B91C1C"], [0.25, "#F87171"], [0.45, "#FEF3C7"],
        [0.50, "#FFFFFF"],
        [0.55, "#DCFCE7"], [0.75, "#34D399"], [1.0, "#0F766E"],
    ]

    for col_idx, mat in [(1, df_hyb), (2, df_av)]:
        vals = mat.to_numpy()
        text_vals = [[f"{v:+.0f}" for v in row] for row in vals]
        custom_gew = df_gew.to_numpy()
        fig.add_trace(
            go.Heatmap(
                z=vals, x=list(mat.columns), y=list(mat.index),
                text=text_vals, texttemplate="%{text}",
                textfont=dict(size=11, color="#0F172A"),
                customdata=custom_gew, colorscale=colorscale,
                zmid=0.0, zmin=-z_lim, zmax=z_lim,
                showscale=(col_idx == 2),
                colorbar=dict(
                    title=dict(text=f"Vorteil in Tausend Euro<br>({unit_label})", side="right"),
                    ticksuffix=" T Euro", thickness=16, len=0.92,
                ) if col_idx == 2 else None,
                xgap=2, ygap=2,
                hovertemplate=(
                    "Depotgebühr: %{x}<br>"
                    "Ruhestands-Steuersatz: %{y}<br>"
                    "Unterschied zu freiem ETF-Depot: %{z:+.1f} Tausend Euro<br>"
                    "Bestes Modell in dieser Zelle: %{customdata}<extra></extra>"
                ),
            ),
            row=1, col=col_idx,
        )

    fig.update_layout(
        template="plotly_white", separators=",.", paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#1E293B"),
        height=520, margin=dict(l=78, r=55, t=88, b=78),
    )
    for ann in fig.layout.annotations:
        ann.yshift = 12
        ann.font.size = 13

    fig.update_xaxes(title_text="Jährliche Depotgebühr<br>Altersvorsorgedepot", title_standoff=10, row=1, col=1)
    fig.update_xaxes(title_text="Jährliche Depotgebühr<br>Altersvorsorgedepot", title_standoff=10, row=1, col=2)
    fig.update_yaxes(title_text="Persönlicher Steuersatz<br>im Ruhestand", autorange="reversed", row=1, col=1)
    fig.update_yaxes(autorange="reversed", row=1, col=2)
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

    c_main = COLORS.get(strategie, "#0F766E")
    fig = go.Figure()

    u_start = max(float(x_grid[0]), split_x - float(umschichtung_jahre)) if (hat_umschichtung and umschichtung_jahre > 0) else split_x
    fig.add_vrect(x0=float(x_grid[0]), x1=u_start, fillcolor="#EFF6FF", opacity=0.45, layer="below", line_width=0)
    if u_start < split_x:
        fig.add_vrect(x0=u_start, x1=split_x, fillcolor="#F3E8FF", opacity=0.55, layer="below", line_width=0)
        fig.add_vline(x=u_start, line_dash="dot", line_color="#7C3AED", line_width=1.2)
    fig.add_vrect(x0=split_x, x1=float(x_grid[-1]), fillcolor="#FEFCE8", opacity=0.48, layer="below", line_width=0)
    fig.add_vline(x=split_x, line_dash="dash", line_color="#475569", line_width=1.4)

    fig.add_annotation(x=0.015, y=0.96, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="top",
                       font=dict(size=11, color="#1E3A8A"), bgcolor="rgba(255,255,255,0.88)", bordercolor="#BFDBFE", borderpad=3)
    if u_start < split_x:
        mid_u = (u_start + split_x) / 2.0
        x_frac = (mid_u - float(x_grid[0])) / max(1.0, float(x_grid[-1] - x_grid[0]))
        if 0.18 < x_frac < 0.82:
            fig.add_annotation(x=x_frac, y=0.96, xref="paper", yref="paper", text="<b>Umschichtung</b>",
                               showarrow=False, xanchor="center", yanchor="top",
                               font=dict(size=10.5, color="#5B21B6"), bgcolor="rgba(255,255,255,0.90)", bordercolor="#DDD6FE", borderpad=3)
    fig.add_annotation(x=0.985, y=0.96, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="top",
                       font=dict(size=11, color="#854D0E"), bgcolor="rgba(255,255,255,0.88)", bordercolor="#FDE68A", borderpad=3)

    step = max(1, n_pfade // max_spaghetti)
    spag_x, spag_y = [], []
    for row in pfad_matrix[::step]:
        spag_x.extend(x_grid.tolist() + [None])
        spag_y.extend(row.tolist() + [None])
    fig.add_trace(go.Scatter(
        x=spag_x, y=spag_y, mode="lines",
        name=f"Einzelne Simulationen (Auswahl aus {n_pfade})",
        line=dict(color="rgba(148, 163, 184, 0.30)", width=1.0), hoverinfo="skip",
    ))

    fig.add_trace(go.Scatter(x=x_grid, y=p90, mode="lines", name=f"90. Perzentil (Ende: {_fmt_eur(p90[-1])})",
                             line=dict(color="#0284C7", dash="dash", width=1.6), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p10, mode="lines", name=f"10. Perzentil (Ende: {_fmt_eur(p10[-1])})",
                             line=dict(color="#C2410C", dash="dash", width=1.6), fill="tonexty",
                             fillcolor="rgba(15, 118, 110, 0.12)", hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_max, mode="lines", name=f"Maximum (Ende: {_fmt_eur(p_max[-1])})",
                             line=dict(color="#15803D", dash="dot", width=1.5), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_mean, mode="lines", name=f"Mittelwert (Ende: {_fmt_eur(p_mean[-1])})",
                             line=dict(color="#D97706", dash="dashdot", width=2.2), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p50, mode="lines", name=f"Median (Ende: {_fmt_eur(p50[-1])})",
                             line=dict(color=c_main, dash="solid", width=3.0), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=x_grid, y=p_min, mode="lines", name=f"Minimum (Ende: {_fmt_eur(p_min[-1])})",
                             line=dict(color="#B91C1C", dash="dot", width=1.6), hovertemplate="%{y:,.0f} Euro"))

    layout = _base_plotly_layout(
        title_main=f"{methode_label}: Simulierte Zeitreihen und Schwankungsbreite",
        title_sub=f"Strategie: {strategie} | Darstellung: {wert_typ} | {n_pfade} Simulationen",
        x_title=x_label, y_title=f"Netto-Kapitalstock ({wert_typ})",
        height=630, bottom_margin=175, legend_y=-0.20,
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
        height=520, bottom_margin=155, legend_y=-0.24,
    )
    layout["yaxis"]["tickformat"] = ".0f"
    layout["yaxis"]["ticksuffix"] = " %"
    layout["yaxis"]["range"] = [0, max(15.0, float(pleite_df.to_numpy().max()) * 1.16)]
    fig.update_layout(**layout)
    return fig


def plot_einzelprodukt_verlauf_plotly(
    produkt_name: str, res_produkt: Dict, res_benchmark: Dict,
    jahre_x: np.ndarray, anspar_jahre: int, feste_rendite_pa: float, is_real: bool
) -> go.Figure:
    key_b = "m_brutto_real" if is_real else "m_brutto_nom"
    key_n = "m_netto_real" if is_real else "m_netto_nom"
    unit_lbl = "real, heutige Kaufkraft" if is_real else "nominal, künftige Euro"
    c_main = COLORS.get(produkt_name, "#0F766E")

    fig = go.Figure()
    fig.add_vrect(x0=0, x1=anspar_jahre, fillcolor="#EFF6FF", opacity=0.45, layer="below", line_width=0)
    fig.add_vrect(x0=anspar_jahre, x1=float(jahre_x[-1]), fillcolor="#FEFCE8", opacity=0.45, layer="below", line_width=0)
    fig.add_vline(x=anspar_jahre, line_dash="dash", line_color="#475569", line_width=1.3)

    fig.add_annotation(x=0.015, y=0.96, xref="paper", yref="paper", text="<b>Einzahlphase</b>",
                       showarrow=False, xanchor="left", yanchor="top",
                       font=dict(size=11, color="#1E3A8A"), bgcolor="rgba(255,255,255,0.85)", bordercolor="#BFDBFE", borderpad=3)
    fig.add_annotation(x=0.985, y=0.96, xref="paper", yref="paper", text="<b>Auszahlphase</b>",
                       showarrow=False, xanchor="right", yanchor="top",
                       font=dict(size=11, color="#854D0E"), bgcolor="rgba(255,255,255,0.85)", bordercolor="#FDE68A", borderpad=3)

    fig.add_trace(go.Scatter(x=jahre_x, y=res_produkt[key_b], mode="lines",
                             name=f"{produkt_name} – Brutto vor Auszahlungssteuer",
                             line=dict(color=c_main, dash="dash", width=1.9), hovertemplate="%{y:,.0f} Euro"))
    fig.add_trace(go.Scatter(x=jahre_x, y=res_produkt[key_n], mode="lines",
                             name=f"{produkt_name} – Netto nach latenten Steuern",
                             line=dict(color=c_main, dash="solid", width=2.8), fill="tonexty",
                             fillcolor="rgba(15, 118, 110, 0.10)", hovertemplate="%{y:,.0f} Euro"))
    if produkt_name != "Freies ETF-Depot":
        fig.add_trace(go.Scatter(x=jahre_x, y=res_benchmark[key_n], mode="lines",
                                 name="Vergleich: Freies ETF-Depot (Netto)",
                                 line=dict(color="#64748B", dash="dot", width=2.1), hovertemplate="%{y:,.0f} Euro"))

    layout = _base_plotly_layout(
        title_main=f"Kapitalstock-Verlauf: {produkt_name}",
        title_sub=f"Feste Rendite: {feste_rendite_pa * 100:.2f} Prozent vor Produktkosten | Darstellung: {unit_lbl}".replace(".", ","),
        x_title="Simulationsjahr", y_title=f"Kapitalstock ({unit_lbl})",
        height=520, bottom_margin=135, legend_y=-0.24,
    )
    layout["yaxis"]["ticksuffix"] = " Euro"
    layout["yaxis"]["rangemode"] = "tozero"
    fig.update_layout(**layout)
    return fig


# =============================================================================
# 7. PRODUKT-DOSSIERS
# =============================================================================

def _step_html(titel: str, text: str) -> str:
    return f'<div class="step-card"><div class="step-title">{titel}</div>{text}</div>'


def render_produkt_detailseite(
    produkt_name: str,
    det_res: Dict[str, Dict],
    jahre_x: np.ndarray,
    det_anspar_j: int,
    feste_rendite_pa: float,
    start_budget_real: float,
    ziel_entnahme_real: float,
    renten_alter: int,
    makro: MakroParameter,
    steuer: SteuerParameter,
    kosten: ProduktKosten,
    allokation: PortfolioAllokation,
    is_real: bool,
) -> None:
    r = det_res[produkt_name]
    r_etf = det_res["Freies ETF-Depot"]
    unit_short = "real" if is_real else "nominal"
    plan_txt = beschreibe_umschichtungsplan(allokation)
    est_eff_alt = berechne_eff_est_satz_alter(steuer, 12.0 * ziel_entnahme_real * 0.65, False)

    av_eigen_m1 = min(150.0, start_budget_real)
    av_zulage_m1 = 45.0 * (av_eigen_m1 / 150.0)
    av_ersparnis_m1 = (av_eigen_m1 + av_zulage_m1) * steuer.eff_est_anspar
    av_erstattung_m1 = max(0.0, av_ersparnis_m1 - av_zulage_m1)
    rest_m1 = max(0.0, start_budget_real - av_eigen_m1)

    st.subheader(f"Produkt-Dossier: {produkt_name}")

    rb_b = r["rentenbeg_brutto_real"] if is_real else r["rentenbeg_brutto_nom"]
    rb_n = r["rentenbeg_netto_real"] if is_real else r["rentenbeg_netto_nom"]
    gn = r["gesamt_netto_real"] if is_real else r["gesamt_netto_nom"]
    gn_etf = r_etf["gesamt_netto_real"] if is_real else r_etf["gesamt_netto_nom"]
    status_txt = "Stabil über gesamte Dauer" if r["erschoepft_monat"] is None else f"Erschöpft nach {r['erschoepft_monat'] / 12:.1f} Jahren"

    _render_kpi_grid([
        (f"Kapital zu Rentenbeginn vor Steuern ({unit_short})", _fmt_eur(rb_b), f"Bei {feste_rendite_pa * 100:.2f} Prozent fester Rendite".replace(".", ","), False),
        (f"Kapital zu Rentenbeginn nach Steuern ({unit_short})", _fmt_eur(rb_n), "Sofortiger Liquidationswert", False),
        (f"Gesamtvermögen nach Steuern ({unit_short})", _fmt_eur(gn), "Summe aus Entnahmen und Restkapital", produkt_name == "Hybrid (Altersvorsorgedepot und ETF)"),
        (f"Unterschied zum freien ETF-Depot ({unit_short})", f"{(gn - gn_etf):+,.0f} Euro".replace(",", "."), status_txt, False),
    ])

    st.plotly_chart(
        plot_einzelprodukt_verlauf_plotly(produkt_name, r, r_etf, jahre_x, det_anspar_j, feste_rendite_pa, is_real),
        use_container_width=True, config=PLOTLY_CONFIG, theme=None,
    )

    steuer_modus_txt = (
        f"Progressiver Einkommensteuertarif nach § 32a EStG (über {steuer.sonstiges_einkommen_alter_real:,.0f} Euro sonstigem Renteneinkommen → effektiv ca. {est_eff_alt * 100:.1f} Prozent)".replace(",", ".")
        if steuer.progressiver_est_tarif
        else f"Pauschaler Grenzsteuersatz von {steuer.eff_est_alter_flach * 100:.1f} Prozent".replace(".", ",")
    )

    if produkt_name == "Hybrid (Altersvorsorgedepot und ETF)":
        st.markdown("### 1. Grundidee, Umschichtung und Steuerlogik")
        st.markdown(
            _step_html(
                "Aufbau und monatlicher Geldfluss",
                f"Bei deiner Start-Sparrate von <b>{start_budget_real:,.0f} Euro pro Monat</b> fließen <b>{av_eigen_m1:,.2f} Euro</b> "
                f"Eigenbeitrag plus <b>{av_zulage_m1:,.2f} Euro</b> Grundzulage in das Altersvorsorgedepot. Die übrigen "
                f"<b>{rest_m1:,.2f} Euro</b> sowie die Steuererstattung (anfangs {av_erstattung_m1 * 12:,.0f} Euro pro Jahr "
                f"im Monat {steuer.steuererstattung_monat}) fließen in das kostenlose freie ETF-Depot.<br>"
                f"<b>Gleitpfad (Methoden A und B):</b> {plan_txt} Der Altersvorsorgedepot-Anteil schichtet steuerfrei um; "
                f"im freien ETF-Teil vermeidet Cashflow-Rebalancing unnötige FIFO-Verkäufe.<br>"
                f"<b>Aktive Ruhestands-Besteuerung:</b> {steuer_modus_txt}.".replace(",", "."),
            ),
            unsafe_allow_html=True,
        )
        st.markdown("### 2. Abweichungen zur Realität")
        st.dataframe(pd.DataFrame([
            ("Entnahmereihenfolge im Alter", "Proportionale Entnahme aus beiden Töpfen.", "Zeitlich gestaffeltes Entsparen kann die Steuerlast in der Praxis weiter senken.", "Leicht zu vorsichtig"),
            ("Auszahlungsregeln ab 2027", "Vollständig flexible monatliche Entnahme.", "Gesetzlich sind Auszahlungsplan bis mindestens Alter 85 oder Leibrente vorgesehen.", "Im Modell flexibler"),
        ], columns=["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"]), use_container_width=True, hide_index=True)

    elif produkt_name == "Altersvorsorgedepot komplett":
        st.markdown("### 1. Grundidee, Umschichtung und Steuerlogik")
        st.markdown(
            _step_html(
                "Aufbau und steuerfreier Gleitpfad",
                f"Die gesamte Sparrate fließt in ein Altersvorsorgedepot (geförderter Kern bis 150 Euro pro Monat plus "
                f"ungeförderter Topf). Alle Umschichtungen entlang des Gleitpfads ({plan_txt}) erfolgen vollständig steuerfrei; "
                f"die Depotgebühr von <b>{kosten.av_depotgebuehr_pa * 100:.2f} Prozent pro Jahr</b> wirkt auf das gesamte Guthaben.<br>"
                f"<b>Aktive Ruhestands-Besteuerung:</b> {steuer_modus_txt} (gefördert 100 Prozent, ungefördert Hälfteregel 50 Prozent auf den Gewinn).".replace(".", ","),
            ),
            unsafe_allow_html=True,
        )
        st.markdown("### 2. Abweichungen zur Realität")
        st.dataframe(pd.DataFrame([
            ("Einzahlungshöchstgrenze", "Unbegrenzte Überzahlungen zugelassen.", "Im Reformkonzept sind jährliche Höchstgrenzen (zum Beispiel 6.840 Euro pro Jahr) vorgesehen.", "Bei hohen Sparraten zu optimistisch"),
            ("BMF-Anwendungsschreiben ab 2027", "Pauschale Hälfteregel für ungeförderte Auszahlpläne.", "Endgültige Verwaltungsregeln stehen noch aus.", "Rechtliche Detailunsicherheit"),
        ], columns=["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"]), use_container_width=True, hide_index=True)

    elif produkt_name == "Freies ETF-Depot":
        eff_etf_tax = (1.0 - steuer.teilfreistellung_depot) * steuer.abgeltungssteuer * 100.0
        st.markdown("### 1. Grundidee, Umschichtung und Steuerlogik")
        st.markdown(
            _step_html(
                "Aufbau, FIFO und Cashflow-Rebalancing",
                f"Volle Flexibilität ohne Produktgebühren. Jeder ETF-Kauf wird als eigene FIFO-Tranche geführt; am 1. Januar "
                f"wird die Vorabpauschale gebucht. Tagesgeldzinsen und ETF-Gewinne teilen sich den Sparer-Pauschbetrag "
                f"({steuer.sparer_pauschbetrag_pa:,.0f} Euro pro Jahr); darüber greifen effektiv <b>{eff_etf_tax:.2f} Prozent</b> "
                f"auf ETF-Gewinne und <b>{steuer.abgeltungssteuer * 100:.3f} Prozent</b> auf Tagesgeldzinsen.<br>"
                f"<b>Gleitpfad (Methoden A und B):</b> {plan_txt}".replace(",", "."),
            ),
            unsafe_allow_html=True,
        )
        st.markdown("### 2. Abweichungen zur Realität")
        st.dataframe(pd.DataFrame([
            ("Keine FIFO-Optimierung über mehrere ETFs", "Alle Käufe liegen in einem einzigen ETF.", "In der Praxis lassen sich über ETF-Wechsel oder Teildepotüberträge jüngere Tranchen zuerst verkaufen.", "Leicht zu vorsichtig für das freie Depot"),
            ("Kirchensteuer auf Kapitalerträge", "Standardmäßig 26,375 Prozent (anpassbar).", "Mit Kirchensteuer steigt der Satz auf rund 27,82 beziehungsweise 27,99 Prozent.", "Ohne Anpassung leicht zu optimistisch"),
        ], columns=["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"]), use_container_width=True, hide_index=True)

    elif produkt_name == "Schicht 3 Nettopolice":
        eff_s3_tax = (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor * est_eff_alt * 100.0
        st.markdown("### 1. Grundidee, Umschichtung und Steuerlogik")
        st.markdown(
            _step_html(
                "Honorar-Mantel und steuerfreies Ablaufmanagement",
                f"100 Prozent deiner Sparrate fließen ohne Abschluss- oder Beitragsabzüge in den Vertrag. Laufend wirken "
                f"<b>{kosten.s3_netto_gamma_pa * 100:.2f} Prozent Guthabenkosten</b> (zzgl. Fondskosten) und "
                f"<b>{kosten.s3_netto_stueckkosten_pa:,.0f} Euro Stückkosten</b> pro Jahr. Bei aktiviertem Ablaufmanagement "
                f"erfolgt der Gleitpfad ({plan_txt}) komplett steuerfrei. Nach der 12/62-Regel greifen aktuell rund "
                f"<b>{eff_s3_tax:.2f} Prozent Steuer auf den Gewinn</b> ({steuer_modus_txt}).".replace(",", "."),
            ),
            unsafe_allow_html=True,
        )
        st.markdown("### 2. Abweichungen zur Realität")
        st.dataframe(pd.DataFrame([
            ("Einmaliges Vermittlungshonorar", "Nicht vom Startkapital abgezogen.", "In der Praxis fällt meist ein einmaliges Honorar (150 bis 1.500 Euro) an.", "Leicht zu optimistisch"),
            ("Mindestentnahmen", "Auf den Euro genau flexibel modelliert.", "Versicherer verlangen oft Mindestentnahmen (500 bis 1.000 Euro) oder ein Mindestrestguthaben.", "Im Modell flexibler"),
        ], columns=["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"]), use_container_width=True, hide_index=True)

    else:
        eff_s3_tax = (1.0 - steuer.teilfreistellung_schicht3) * steuer.halbeinkuenfte_faktor * est_eff_alt * 100.0
        st.markdown("### 1. Grundidee, Umschichtung und Steuerlogik")
        st.markdown(
            _step_html(
                "Provisions-Mantel (Alpha, Beta, Gamma) und Ablaufmanagement",
                f"Abschlusskosten von <b>{kosten.s3_brutto_alpha_quote * 100:.2f} Prozent</b> der Beitragssumme werden über "
                f"die ersten {kosten.s3_brutto_alpha_monate} Monate abgezogen; hinzu kommen <b>{kosten.s3_brutto_beta_quote * 100:.1f} Prozent</b> "
                f"Beitragskosten, <b>{kosten.s3_brutto_gamma_pa * 100:.2f} Prozent</b> Guthabenkosten und "
                f"<b>{kosten.s3_brutto_stueckkosten_pa:,.0f} Euro</b> Stückkosten. Bei aktiviertem Ablaufmanagement läuft "
                f"der Gleitpfad ({plan_txt}) steuerfrei. Steuerlich greifen aktuell rund <b>{eff_s3_tax:.2f} Prozent auf den Gewinn</b> "
                f"oberhalb der eingezahlten Bruttobeiträge.".replace(",", "."),
            ),
            unsafe_allow_html=True,
        )
        st.markdown("### 2. Abweichungen zur Realität")
        st.dataframe(pd.DataFrame([
            ("Dynamik-Abschlusskosten", "Alpha wird einmalig auf die ersten 60 Monate verteilt.", "Reale Bruttopolicen berechnen oft bei jeder jährlichen Beitragsdynamik erneut Abschlusskosten.", "Noch etwas zu optimistisch"),
            ("Individuelle Tarifkonditionen", "Typische Näherungswerte voreingestellt.", "Verbindlich ist ausschließlich das individuelle Produktinformationsblatt (im Seitenmenü anpassbar).", "Individuell konfigurierbar"),
        ], columns=["Aspekt", "Abbildung im Modell", "Realität in Deutschland", "Verzerrungsrichtung"]), use_container_width=True, hide_index=True)


# =============================================================================
# 8. HAUPTANWENDUNG (KLARE SIDEBAR-HIERARCHIE: LAUFZEITEN OBEN, DATENQUELLE UNTEN)
# =============================================================================

def main() -> None:
    st.set_page_config(
        page_title="Altersvorsorge-Analyse-Suite",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

    # --- SIDEBAR: 7 KLAR GETRENNTE BEREICHE (LAUFZEITEN & METHODEN GANZ OBEN!) ---
    st.sidebar.markdown("### Simulationsparameter")
    st.sidebar.markdown('<div class="sidebar-caption">Alle Stellschrauben live anpassbar</div>', unsafe_allow_html=True)

    with st.sidebar.expander("1. Laufzeiten und Methoden-Parameter", expanded=True):
        st.markdown("**Deterministischer Vergleich (feste Rendite)**")
        det_rendite_pct = st.slider("Feste Jahresrendite vor Produktkosten (Prozent)", 0.0, 12.0, 7.0, 0.25)
        det_anspar_j = st.slider("Anspardauer deterministisch (Jahre)", 10, 45, 30, 1)
        det_entn_j = st.slider("Entnahmedauer deterministisch (Jahre)", 10, 35, 20, 1)
        st.markdown("---")
        st.markdown("**Methode A: Rollierende Startmonate**")
        roll_anspar_j = st.slider("Anspardauer rollierend (Jahre)", 15, 35, 25, 1)
        roll_entn_j = st.slider("Entnahmedauer rollierend (Jahre)", 10, 25, 15, 1)
        roll_step_m = st.selectbox("Schrittweite der Startmonate (Monate)", [1, 3, 6], index=0)
        st.markdown("---")
        st.markdown("**Methode B: Historischer Block-Bootstrap**")
        boot_start_alter = st.slider("Startalter bei Sparbeginn (Jahre)", 18, 45, 25, 1)
        boot_renten_alter = st.selectbox("Renteneintrittsalter (Jahre)", [62, 65, 67, 70], index=1)
        boot_end_alter = st.slider("Endalter für Langlebigkeitstest (Jahre)", 85, 105, 100, 1)
        boot_n_pfade = st.slider("Anzahl der Bootstrap-Pfade", 50, 350, 125, 25)
        boot_block_m = st.slider("Blocklänge (Monate)", 12, 60, 36, 6)
        boot_drift_daempfung_pct = st.slider(
            "Konservative Rendite-Dämpfung (Prozentpunkte p.a.)", 0.0, 3.5, 1.5, 0.25,
            help="Reduziert den außergewöhnlich hohen historischen Rückenwind (1972–2023) für realistischere Zukunftspfade.",
        )
        boot_mean_reversion = st.checkbox(
            "Bewertungskorridor (Mean-Reversion) aktivieren", value=True,
            help="Verhindert unrealistische 16–100-Mio-Euro-Ausreißer durch zufällige 75-Jahres-Bullenmarkt-Verkettungen.",
        )
        boot_seed = st.number_input("Zufalls-Seed für Reproduzierbarkeit", value=42, step=1)

    with st.sidebar.expander("2. Sparrate, Wunschrente und Basis-Makro", expanded=True):
        start_budget_real = st.slider("Monatliche Sparrate heute (real, Euro)", 100, 2000, 350, 25)
        ziel_entnahme_real = st.slider("Ziel-Netto-Rente heute (real, Euro)", 500, 6000, 2000, 100)
        inflation_pct = st.slider("Ziel-Inflation pro Jahr (Prozent)", 0.0, 4.5, 2.0, 0.1)
        dyn_spar_pct = st.slider("Dynamik der Sparrate pro Jahr (Prozent)", 0.0, 4.5, 2.0, 0.1)
        dyn_entn_pct = st.slider("Dynamik der Entnahme pro Jahr (Prozent)", 0.0, 4.5, 2.0, 0.1)
        dyn_foerd_pct = st.slider("Dynamik der Fördergrenze pro Jahr (Prozent)", 0.0, 3.0, 0.0, 0.1)
        basiszins_pct = st.slider("Ziel-Basiszins Vorabpauschale (Prozent)", 0.0, 4.5, 2.5, 0.1)

    with st.sidebar.expander("3. Portfolio-Gewichtung und Umschichtung (Methoden A und B)", expanded=False):
        aktien_einzahl_pct = st.slider("Aktienquote MSCI World in der Einzahlphase (Prozent)", 0, 100, 100, 5)
        st.caption(f"Tagesgeld-Anteil Einzahlphase: {100 - aktien_einzahl_pct} Prozent")
        aktien_auszahl_pct = st.slider("Aktienquote MSCI World in der Auszahlphase (Prozent)", 0, 100, 70, 5)
        st.caption(f"Tagesgeld-Anteil Auszahlphase: {100 - aktien_auszahl_pct} Prozent")
        tagesgeld_zins_pct = st.slider("Ziel-Verzinsung Tagesgeld pro Jahr (Prozent)", 0.0, 6.0, 2.5, 0.25)
        st.markdown("---")
        umsch_jahre_vor = st.slider("Beginn der Umschichtung vor Rentenbeginn (Jahre)", 0, 15, 5, 1)
        umsch_schritte = st.slider("Anzahl der Umschichtungsschritte", 1, 60, 5, 1)
        cf_rebalancing_etf = st.checkbox("Cashflow-Rebalancing im freien ETF-Depot", value=True)
        vers_ablaufmanagement = st.checkbox("Ablaufmanagement in Schicht-3-Policen nutzen", value=True)

    with st.sidebar.expander("4. Realistische Makro-Zyklen und Steuerdynamik (abwählbar)", expanded=False):
        st.caption("Alle realistischen Erweiterungen können hier einzeln aktiviert oder wieder abgewählt werden.")
        dyn_makro_aktiv = st.checkbox(
            "Dynamische Zins-, Inflations- und Dividendenzyklen", value=True,
            help="Inflation, Tagesgeldzins, Vorabpauschalen-Basiszins und Dividenden schwanken realistisch um die Zielwerte statt starr konstant zu bleiben.",
        )
        st.markdown("---")
        prog_est_aktiv = st.checkbox(
            "Progressiver Einkommensteuertarif im Alter (§ 32a EStG)", value=True,
            help="Berücksichtigt Grundfreibetrag (12.348 Euro real) und ansteigende Progression statt eines pauschalen 42-Prozent-Satzes.",
        )
        sonst_einkommen_real = st.slider(
            "Sonstiges steuerpflichtiges Alterseinkommen (Euro/Jahr, real)", 0, 80000, 18000, 1000,
            help="Zum Beispiel steuerpflichtiger Teil der gesetzlichen Rente. Nur aktiv bei eingeschaltetem Progressiv-Tarif.",
            disabled=not prog_est_aktiv,
        )
        st.markdown("---")
        reform_aktiv = st.checkbox(
            "Künftige Steuerreform simulieren (Stresstest)", value=False,
            help="Prüft die Robustheit gegen künftige Steuererhöhungen auf Kapitalerträge und Renten.",
        )
        reform_ab_jahr = st.slider("Steuerreform greift ab Simulationsjahr", 5, 40, 15, 1, disabled=not reform_aktiv)
        reform_abg_pct = st.slider("Neue Abgeltungssteuer ab Reformjahr (Prozent)", 25.0, 38.0, 30.0, 0.5, disabled=not reform_aktiv)
        reform_est_zuschlag_pct = st.slider("Einkommensteuer-Zuschlag ab Reformjahr (Prozentpunkte)", 0.0, 6.0, 2.0, 0.5, disabled=not reform_aktiv)

    with st.sidebar.expander("5. Steuern (Basisparameter)", expanded=False):
        st_anspar_pct = st.slider("Grenzsteuersatz in der Ansparphase (Prozent)", 14, 45, 42, 1)
        st_alter_pct = st.slider("Pauschaler Steuersatz im Alter (falls Progressiv-Tarif aus, Prozent)", 14, 45, 42, 1)
        soli_auf_est = st.checkbox("Solidaritätszuschlag (5,5 Prozent) auf Einkommensteuer", value=False)
        kist_satz = st.selectbox("Kirchensteuersatz", [0.0, 0.08, 0.09], format_func=lambda x: f"{x * 100:.0f} Prozent")
        abg_pct = st.slider("Abgeltungssteuer einschließlich Solidaritätszuschlag (Prozent)", 20.0, 30.0, 26.375, 0.125)
        tfs_etf_pct = st.slider("Teilfreistellung für Aktien-ETF (Prozent)", 0, 50, 30, 5)
        tfs_s3_pct = st.slider("Teilfreistellung für Schicht 3 (Prozent)", 0, 30, 15, 5)
        pauschbetrag = st.slider("Jährlicher Sparer-Pauschbetrag (Euro)", 0, 2000, 1000, 100)
        erstattung_mon = st.selectbox("Monat der Steuererstattung im Folgejahr", list(range(1, 13)), index=6)

    with st.sidebar.expander("6. Produktkosten und Rentenfaktoren", expanded=False):
        ter_pct = st.slider("Jährliche Fondskosten ETF (Prozent)", 0.0, 0.8, 0.20, 0.05)
        av_geb_pct = st.slider("Jährliche Depotgebühr Altersvorsorgedepot (Prozent)", 0.0, 1.0, 0.30, 0.05)
        etf_geb_pct = st.slider("Jährliche Depotgebühr freies ETF-Depot (Prozent)", 0.0, 0.5, 0.00, 0.05)
        etf_ord_pct = st.slider("Ordergebühr im freien ETF-Depot (Prozent)", 0.0, 1.5, 0.00, 0.10)
        s3_n_gamma_pct = st.slider("Nettopolice laufende Guthabenkosten (Prozent)", 0.0, 0.8, 0.20, 0.05)
        s3_n_stueck = st.slider("Nettopolice jährliche Stückkosten (Euro)", 0, 120, 36, 6)
        s3_n_rf = st.slider("Nettopolice Rentenfaktor je 10.000 Euro", 18.0, 35.0, 26.5, 0.5)
        s3_b_alpha_pct = st.slider("HARF22 Abschlusskosten (Prozent)", 0.0, 5.0, 2.5, 0.25)
        s3_b_alpha_m = st.slider("HARF22 Verteilung der Abschlusskosten (Monate)", 12, 84, 60, 12)
        s3_b_beta_pct = st.slider("HARF22 laufende Beitragskosten (Prozent)", 0.0, 12.0, 5.0, 0.5)
        s3_b_gamma_pct = st.slider("HARF22 laufende Guthabenkosten (Prozent)", 0.0, 0.8, 0.20, 0.05)
        s3_b_stueck = st.slider("HARF22 jährliche Stückkosten (Euro)", 0, 120, 36, 6)
        s3_b_rf = st.slider("HARF22 Rentenfaktor je 10.000 Euro", 18.0, 35.0, 23.0, 0.5)
        av_rf = st.slider("Altersvorsorgedepot Rentenfaktor je 10.000 Euro", 18.0, 35.0, 25.0, 0.5)

    with st.sidebar.expander("7. Datenquelle (Ursprungsdatei)", expanded=False):
        excel_pfad = st.text_input("Dateipfad (Excel oder CSV)", value=str(DEFAULT_EXCEL))
        sheet_name = st.text_input("Tabellenblatt", value="Tabelle1")
        skalierung = st.number_input("Skalierungsfaktor der Rohdaten", value=1_000_000.0, format="%.1f")
        bereinige_spikes = st.checkbox("Eintages-Datenfehler (03.04.2001) glätten", value=True)
        dividenden_pct = st.slider("Basis-Dividendenrendite MSCI World (Prozent)", 0.0, 3.5, 2.0, 0.1)

    makro = MakroParameter(
        inflation_pa=inflation_pct / 100.0,
        dynamik_sparrate_pa=dyn_spar_pct / 100.0,
        dynamik_entnahme_pa=dyn_entn_pct / 100.0,
        dynamik_foerdergrenze_pa=dyn_foerd_pct / 100.0,
        basiszins_vorabpauschale_pa=basiszins_pct / 100.0,
        dividendenrendite_pa=dividenden_pct / 100.0,
        dynamische_makro_zyklen=bool(dyn_makro_aktiv),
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
        drift_daempfung_pa=boot_drift_daempfung_pct / 100.0,
        mean_reversion_aktiv=bool(boot_mean_reversion),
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
        s3_brutto_beta_quote=s3_b_beta_pct / 100.0,
        s3_brutto_gamma_pa=s3_b_gamma_pct / 100.0,
        s3_brutto_stueckkosten_pa=float(s3_b_stueck),
        s3_brutto_rentenfaktor_10k=float(s3_b_rf),
        av_rentenfaktor_10k=float(av_rf),
    )

    @st.cache_data(show_spinner="Lade historische Kursdaten...")
    def _c_load(pf: str, sh: str, sk: float, div: float, sp: bool):
        return lade_historische_kurse(pf, sh, sk, div, sp)

    @st.cache_data(show_spinner="Berechne deterministischen Vergleich, Tornado und Sensitivitätsmatrix...")
    def _c_det(r_pa: float, aj: int, ej: int, sb: float, ze: float, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten):
        geb_grid = [0.000, 0.001, 0.002, 0.003, 0.004, 0.005, 0.006, 0.007, 0.008]
        st_grid = [0.20, 0.24, 0.28, 0.32, 0.36, 0.40, 0.42]
        return berechne_deterministisch_und_sensitivitaet(r_pa, aj, ej, sb, ze, ra, m, st_p, k_p, geb_grid, st_grid)

    @st.cache_data(show_spinner="Berechne rollierende historische Zeitfenster...")
    def _c_roll(km: pd.Series, aj: int, ej: int, sm: int, sb: float, ze: float, ra: int, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, allo: PortfolioAllokation):
        return berechne_rollierende_analyse(km, aj, ej, sm, sb, ze, ra, m, st_p, k_p, allo)

    @st.cache_data(show_spinner="Berechne Block-Bootstrap-Pfade...")
    def _c_boot(km: pd.Series, sa: int, ra: int, ea: int, npf: int, bm: int, sb: float, ze: float, m: MakroParameter, st_p: SteuerParameter, k_p: ProduktKosten, allo: PortfolioAllokation, kal: BootstrapKalibrierung, sd: int):
        return berechne_bootstrap_analyse(km, sa, ra, ea, npf, bm, sb, ze, m, st_p, k_p, allo, kal, sd)

    try:
        kurse_m, glitches, meta = _c_load(excel_pfad, sheet_name, skalierung, makro.dividendenrendite_pa, bereinige_spikes)
    except Exception as exc:
        st.error(f"Fehler beim Laden der Datei: {exc}")
        st.stop()

    # --- KOPFBEREICH MIT AKTIVEN REALISMUS-BADGES ---
    st.title("Altersvorsorge-Analyse-Suite")
    c_head1, c_head2 = st.columns([2.4, 1.2])
    c_head1.caption(
        f"Historische Datenbasis (Methoden A und B): {Path(excel_pfad).name} ({meta['min_datum']} bis {meta['max_datum']}, "
        f"Jahresrendite Kursindex: {meta['cagr_kurs_pct']:.2f} Prozent, mit Basis-Dividenden: {meta['cagr_pct']:.2f} Prozent)"
    )
    darstellung = c_head2.radio(
        "Globale Wertdarstellung (Grafiken und Tabellen)",
        ["Real (heutige Kaufkraft)", "Nominal (künftige Euro)"],
        horizontal=True,
    )
    is_real = darstellung.startswith("Real")
    unit_short = "real" if is_real else "nominal"
    hat_umsch = abs(allokation.aktienquote_einzahl - allokation.aktienquote_auszahl) > 1e-6
    plan_txt = beschreibe_umschichtungsplan(allokation)

    # Status-Leiste für die abwählbaren Realismus-Module
    badges = [
        ("Makro-Zyklen: Dynamisch" if dyn_makro_aktiv else "Makro-Zyklen: Konstant", dyn_makro_aktiv),
        (f"ESt im Alter: Progressiv (§ 32a über {sonst_einkommen_real:,.0f} Euro)".replace(",", ".") if prog_est_aktiv else f"ESt im Alter: Flach ({st_alter_pct} %)", prog_est_aktiv),
        (f"Steuerreform-Stresstest: Aktiv ab Jahr {reform_ab_jahr}" if reform_aktiv else "Steuerreform-Stresstest: Aus", reform_aktiv),
        (f"Bootstrap: -{boot_drift_daempfung_pct:.2f} % Dämpfung" + (" + Mean-Reversion" if boot_mean_reversion else ""), boot_drift_daempfung_pct > 0 or boot_mean_reversion),
    ]
    badge_html = "".join(
        f'<span class="status-badge {"active" if act else ""}">{txt}</span>' for txt, act in badges
    )
    st.markdown(f'<div class="badge-row">{badge_html}</div>', unsafe_allow_html=True)

    # --- HAUPTREITER ---
    tab_det, tab_roll, tab_boot, tab_calc, tab_prod, tab_docs = st.tabs([
        "Deterministisch und Sensitivität",
        "Methode A: Rollierende Startmonate",
        "Methode B: Block-Bootstrap",
        "Sparraten- und Rentenrechner",
        "Produkt-Dossiers",
        "Methodik und Limitationen",
    ])

    det_res, det_jahre_x, df_hyb_r, df_av_r, df_hyb_n, df_av_n, df_gew_hm, df_tornado = _c_det(
        det_rendite_pct / 100.0, det_anspar_j, det_entn_j,
        float(start_budget_real), float(ziel_entnahme_real), int(boot_renten_alter),
        makro, steuer, kosten,
    )

    try:
        roll_data = _c_roll(
            kurse_m, roll_anspar_j, roll_entn_j, int(roll_step_m),
            float(start_budget_real), float(ziel_entnahme_real), int(boot_renten_alter),
            makro, steuer, kosten, allokation,
        )
        roll_error = None
    except ValueError as exc:
        roll_data = None
        roll_error = str(exc)

    boot_data = _c_boot(
        kurse_m, int(boot_start_alter), int(boot_renten_alter), int(boot_end_alter),
        int(boot_n_pfade), int(boot_block_m), float(start_budget_real), float(ziel_entnahme_real),
        makro, steuer, kosten, allokation, kalibrierung, int(boot_seed),
    )

    # =========================================================================
    # REITER 1: DETERMINISTISCHER VERGLEICH, ZERLEGUNG, HEATMAP & TORNADO
    # =========================================================================
    with tab_det:
        infl_start = (1.0 + makro.inflation_pa) ** det_anspar_j
        infl_ende = (1.0 + makro.inflation_pa) ** (det_anspar_j + det_entn_j)
        st.markdown(
            f'<div class="info-panel"><b>Deterministisches Referenzmodell mit fester Verzinsung ({det_rendite_pct:.2f} Prozent p.a.):</b> '
            f'Die Ziel-Rente von <b>{ziel_entnahme_real:,.0f} Euro pro Monat (real)</b> entspricht bei im Mittel '
            f'{inflation_pct:.1f} Prozent Inflation nominal rund <b>{ziel_entnahme_real * infl_start:,.0f} Euro</b> zu '
            f'Rentenbeginn und <b>{ziel_entnahme_real * infl_ende:,.0f} Euro</b> am Ende. '
            f'Alle Werte unten werden einheitlich in <b>{darstellung}</b> ausgewiesen.</div>'.replace(",", "."),
            unsafe_allow_html=True,
        )

        g_key = "gesamt_netto_real" if is_real else "gesamt_netto_nom"
        order_det = sorted(det_res.keys(), key=lambda k: det_res[k][g_key], reverse=True)
        best_val = det_res[order_det[0]][g_key]

        kpi_cards = []
        for idx_k, s in enumerate(order_det):
            val = det_res[s][g_key]
            diff = val - best_val
            sub = "Platz 1 im aktuellen Szenario" if idx_k == 0 else f"Platz {idx_k + 1} ({diff:,.0f} Euro gegenüber Platz 1)".replace(",", ".")
            kpi_cards.append((f"{s} (Gesamtvermögen {unit_short})", _fmt_eur(val), sub, idx_k == 0))
        _render_kpi_grid(kpi_cards)

        st.header("1. Kapitalstock-Verlauf bei fester Verzinsung")
        st.plotly_chart(
            plot_deterministischer_verlauf_plotly(det_res, det_jahre_x, det_anspar_j, det_rendite_pct / 100.0, is_real),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None
        )

        st.header(f"2. Zerlegung von Gesamtvermögen, Steuern und Produktkosten ({darstellung})")
        st.markdown(
            _step_html(
                "Warum schneiden die Modelle unterschiedlich ab?",
                "Links siehst du, wie sich dein gesamtes Netto-Ergebnis aus entnommenen Renten und dem Restkapital "
                "zusammensetzt. Rechts wird unmittelbar sichtbar, welche Steuern und direkten Produktkosten "
                "(Abschluss-, Beitrags-, Stückkosten, Vorabpauschale und Auszahlungssteuern) je Produkt anfallen.",
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_vermoegens_und_abzugszerlegung_plotly(det_res, is_real),
            use_container_width=True, config=PLOTLY_CONFIG,
        )

        st.header(f"3. Ergebnis-Tabelle ({darstellung})")
        det_rows = []
        for s in order_det:
            r = det_res[s]
            lr_val = r["leibrente_real"] if is_real else r["leibrente_nom"]
            det_rows.append({
                "Strategie": s,
                f"Eigener Netto-Aufwand (Euro, {unit_short})": round(r["eigen_real"] if is_real else r["eigen_nom"]),
                f"Kapital zu Rentenbeginn nach Steuern (Euro, {unit_short})": round(r["rentenbeg_netto_real"] if is_real else r["rentenbeg_netto_nom"]),
                f"Laufende Steuern auf Vorabpauschale und Zinsen (Euro, {unit_short})": round(r["vap_steuer_real"] if is_real else r["vap_steuer_nom"]),
                f"Steuer in der Auszahlphase (Euro, {unit_short})": round(r["entn_steuer_real"] if is_real else r["entn_steuer_nom"]),
                f"Kumulierte Netto-Auszahlungen (Euro, {unit_short})": round(r["kum_entn_real"] if is_real else r["kum_entn_nom"]),
                f"Restkapital am Ende nach Steuern (Euro, {unit_short})": round(r["rest_netto_real"] if is_real else r["rest_netto_nom"]),
                f"Gesamtvermögen nach Steuern (Euro, {unit_short})": round(r[g_key]),
                f"Start-Leibrente pro Monat nach Steuern (Euro, {unit_short})": round(lr_val) if lr_val is not None else None,
                "Status in der Auszahlphase": "Stabil über gesamte Dauer" if r["erschoepft_monat"] is None else f"Erschöpft nach {r['erschoepft_monat'] / 12:.1f} Jahren",
            })
        st.dataframe(pd.DataFrame(det_rows), use_container_width=True, hide_index=True)

        st.header(f"4. Einfluss-Analyse nach Variablen (Tornado-Diagramm, {darstellung})")
        st.markdown(
            _step_html(
                "Welche Stellschraube hat den größten Einfluss?",
                "Jede der sechs wichtigsten Variablen wird einzeln nach unten (blau) und nach oben (petrol) variiert, "
                "während alle übrigen Parameter unverändert bleiben. Je breiter der Balken, desto stärker bestimmt "
                "diese Variable dein Ergebnis.",
            ),
            unsafe_allow_html=True,
        )
        tornado_ziel = st.radio(
            "Zielgröße der Einfluss-Analyse",
            ["Vorteil Hybrid gegenüber freiem ETF-Depot", "Absolutes Gesamtvermögen (Hybrid-Modell)"],
            horizontal=True,
        )
        st.plotly_chart(
            plot_tornado_einfluss_plotly(df_tornado, tornado_ziel, is_real),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None
        )

        st.header(f"5. Zweidimensionale Sensitivitätsmatrix ({darstellung})")
        st.markdown(
            _step_html(
                "Lesehilfe für die Sensitivitätsmatrix",
                f"Untersucht die Kombination aus jährlicher Depotgebühr des Altersvorsorgedepots und pauschalen "
                f"Steuersätzen im Ruhestand bei {det_rendite_pct:.2f} Prozent fester Jahresrendite. "
                f"<b>Grüne Zellen</b> bedeuten einen Vorteil gegenüber dem kostenlosen freien ETF-Depot, <b>rote Zellen</b> einen Nachteil.".replace(".", ","),
            ),
            unsafe_allow_html=True,
        )
        st.plotly_chart(
            plot_heatmap_duo_plotly(df_hyb_r if is_real else df_hyb_n, df_av_r if is_real else df_av_n, df_gew_hm, unit_short),
            use_container_width=True, config=PLOTLY_CONFIG, theme=None
        )
        with st.expander("Gewinner-Matrix je Parameter-Kombination anzeigen"):
            st.dataframe(df_gew_hm, use_container_width=True)

    # =========================================================================
    # REITER 2: METHODE A – ROLLIERENDE STARTMONATE
    # =========================================================================
    with tab_roll:
        st.markdown(
            _step_html(
                "Methode A: Rollierende historische Startmonate",
                f"<b>Aktiver Umschichtungsplan:</b> {plan_txt}<br>"
                f"<b>Tagesgeld-Verzinsung (Zielwert):</b> {tagesgeld_zins_pct:.2f} Prozent p.a. | "
                f"<b>Makro-Zyklen:</b> {'Dynamisch' if dyn_makro_aktiv else 'Konstant'} | "
                f"<b>Ruhestands-ESt:</b> {'Progressiv (§ 32a EStG)' if prog_est_aktiv else f'Flach ({st_alter_pct} %)'}.".replace(".", ","),
            ),
            unsafe_allow_html=True,
        )

        if roll_error is not None:
            st.warning(roll_error)
        else:
            st.caption(
                f"Ausgewertet: {roll_data['n_fenster']} historische Zeitfenster zu je {roll_anspar_j + roll_entn_j} Jahren "
                f"(Startmonate {roll_data['start_min'].strftime('%m/%Y')} bis {roll_data['start_max'].strftime('%m/%Y')})."
            )

            st.header(f"1. Vergleich der Schwankungsbreite aller Strategien ({darstellung})")
            st.plotly_chart(
                plot_strategie_verteilung_vergleich_plotly(
                    roll_data["summary_real"] if is_real else roll_data["summary_nom"],
                    "Methode A (Rollierende Startmonate)", unit_short, theme=None
                ),
                use_container_width=True, config=PLOTLY_CONFIG,
            )

            st.header("2. Simulierte Zeitreihen im Detail (Fan-Chart)")
            c_r1, c_r2 = st.columns([1.8, 1.4])
            strat_roll = c_r1.selectbox("Strategie für Zeitreihen-Streuung (Methode A)", STRATEGIEN_REIHENFOLGE, index=0)
            yskala_roll = c_r2.selectbox(
                "Skalierung der vertikalen Achse (Methode A)",
                ["Volle Skala (einschließlich Maximum)", "Kernbereich (Zoom bis 95. Perzentil)", "Logarithmisch"],
                index=0,
            )

            mat_roll = roll_data["pfade_real"][strat_roll] if is_real else roll_data["pfade_nom"][strat_roll]
            hat_umsch_strat = hat_umsch and (vers_ablaufmanagement or ("Nettopolice" not in strat_roll and "Bruttopolice" not in strat_roll))
            st.plotly_chart(
                plot_fan_chart_plotly(
                    mat_roll, roll_data["jahre_grid"], split_x=float(roll_anspar_j),
                    umschichtung_jahre=int(umsch_jahre_vor), hat_umschichtung=hat_umsch_strat,
                    strategie=strat_roll, methode_label="Methode A (Rollierende Startmonate)",
                    wert_typ=unit_short, x_label="Simulationsjahr (0 = Beginn der Einzahlphase)",
                    y_skala=yskala_roll, theme=None
                ),
                use_container_width=True, config=PLOTLY_CONFIG,
            )

            st.header("3. Pleitewahrscheinlichkeit in der Auszahlphase (Methode A)")
            st.plotly_chart(
                plot_pleite_kurve_plotly(
                    roll_data["pleite_kurve"],
                    x_label="Jahre seit Rentenbeginn",
                    titel_haupt="Pleitewahrscheinlichkeit in der Auszahlphase (Methode A)",
                    titel_unter=f"Anteil erschöpfter historischer Fenster bei {ziel_entnahme_real:,.0f} Euro realer Monatsrente".replace(",", "."), 
                    theme=None
                ),
                use_container_width=True, config=PLOTLY_CONFIG,
            )

            st.header(f"4. Statistische Kennzahlen über alle historischen Fenster ({darstellung})")
            st.dataframe(roll_data["summary_real"] if is_real else roll_data["summary_nom"], use_container_width=True, hide_index=True)

    # =========================================================================
    # REITER 3: METHODE B – BLOCK-BOOTSTRAP (KALIBRIERT GEGEN AUSREISSER)
    # =========================================================================
    with tab_boot:
        st.markdown(
            _step_html(
                f"Methode B: Kalibrierter Block-Bootstrap von Alter {boot_start_alter} bis Alter {boot_end_alter}",
                f"<b>Aktiver Umschichtungsplan:</b> {plan_txt}<br>"
                f"<b>Bootstrap-Kalibrierung (links unter Punkt 1 anpassbar):</b> {boot_n_pfade} Pfade aus "
                f"<b>{boot_block_m}-Monats-Blöcken</b> | Rendite-Dämpfung: <b>-{boot_drift_daempfung_pct:.2f} Prozentpunkte p.a.</b> | "
                f"Bewertungskorridor (Mean-Reversion): <b>{'Aktiv' if boot_mean_reversion else 'Deaktiviert'}</b>.<br>"
                f"<b>Warum diese Kalibrierung?</b> Ein ungedämpfter Bootstrap über 75 Jahre verkettet zufällig reine "
                f"Bullenmarkt-Blöcke zu unrealistischen zweistelligen Millionenbeträgen. Drift-Dämpfung und "
                f"Bewertungskorridor begrenzen Extrem-Ausreißer, ohne reale Crash-Risiken zu verharmlosen.".replace(".", ","),
            ),
            unsafe_allow_html=True,
        )

        st.header(f"1. Vergleich der Schwankungsbreite aller Strategien ({darstellung})")
        st.plotly_chart(
            plot_strategie_verteilung_vergleich_plotly(
                boot_data["summary_real"] if is_real else boot_data["summary_nom"],
                "Methode B (Kalibrierter Block-Bootstrap)", unit_short, theme=None
            ),
            use_container_width=True, config=PLOTLY_CONFIG,
        )

        st.header("2. Simulierte Zeitreihen im Detail (Fan-Chart)")
        c_b1, c_b2 = st.columns([1.8, 1.4])
        strat_boot = c_b1.selectbox("Strategie für simulierte Zeitreihen (Methode B)", STRATEGIEN_REIHENFOLGE, index=0)
        yskala_boot = c_b2.selectbox(
            "Skalierung der vertikalen Achse (Methode B)",
            ["Kernbereich (Zoom bis 95. Perzentil)", "Volle Skala (einschließlich Maximum)", "Logarithmisch"],
            index=0,
        )

        mat_boot = boot_data["pfade_real"][strat_boot] if is_real else boot_data["pfade_nom"][strat_boot]
        hat_umsch_boot = hat_umsch and (vers_ablaufmanagement or ("Nettopolice" not in strat_boot and "Bruttopolice" not in strat_boot))
        st.plotly_chart(
            plot_fan_chart_plotly(
                mat_boot, boot_data["alter_full"], split_x=float(boot_renten_alter),
                umschichtung_jahre=int(umsch_jahre_vor), hat_umschichtung=hat_umsch_boot,
                strategie=strat_boot, methode_label="Methode B (Block-Bootstrap)",
                wert_typ=unit_short, x_label="Lebensalter (Jahre)",
                y_skala=yskala_boot, theme=None
            ),
            use_container_width=True, config=PLOTLY_CONFIG,
        )

        st.header("3. Pleitewahrscheinlichkeit nach Lebensalter (Methode B)")
        st.plotly_chart(
            plot_pleite_kurve_plotly(
                boot_data["pleite_kurve"],
                x_label="Lebensalter (Jahre)",
                titel_haupt="Pleitewahrscheinlichkeit nach Lebensalter (Methode B)",
                titel_unter=f"Auszahlplan bei {ziel_entnahme_real:,.0f} Euro realer Monatsrente ({boot_n_pfade} Block-Bootstrap-Pfade)".replace(",", "."),
                theme=None
            ),
            use_container_width=True, config=PLOTLY_CONFIG,
        )

        st.header(f"4. Statistische Kennzahlen über alle Bootstrap-Pfade ({darstellung})")
        st.dataframe(boot_data["summary_real"] if is_real else boot_data["summary_nom"], use_container_width=True, hide_index=True)

    # =========================================================================
    # REITER 4: SPARRATEN- UND RENTENRECHNER
    # =========================================================================
    with tab_calc:
        st.markdown(
            _step_html(
                "Vorwärts- und Rückwärtsrechnung getrennt für Methode A und Methode B",
                f"<b>Aktiver Gleitpfad:</b> {plan_txt}<br>"
                f"Anspardauer und Entnahmedauer sind hier direkt für beide Methoden einstellbar. "
                f"Alle gewählten Makro-, Steuer- und Bootstrap-Optionen fließen konsistent in die Optimierung ein.",
            ),
            unsafe_allow_html=True,
        )

        c_top1, c_top2, c_top3 = st.columns(3)
        calc_aktuelle_sparrate = c_top1.slider("Aktuelle monatliche Sparrate heute (real, Euro)", 100, 2500, int(start_budget_real), 25, key="calc_spar")
        calc_wunsch_rente = c_top2.slider("Gewünschte monatliche Netto-Rente heute (real, Euro)", 500, 5000, int(ziel_entnahme_real), 100, key="calc_rente")
        calc_max_pleite = c_top3.slider("Maximal akzeptable Pleitewahrscheinlichkeit (Prozent)", 5, 40, 10, 5, key="calc_pleite")

        st.markdown("### Einstellbare Laufzeiten je Simulationsmethode")
        c_m1, c_m2 = st.columns(2)

        with c_m1:
            st.markdown("**Methode A: Rollierende historische Startmonate**")
            max_hist_jahre = int(meta["jahre_verfuegbar"])
            calc_roll_anspar = st.slider("Anspardauer Methode A (Jahre)", 10, max(15, max_hist_jahre - 10), min(roll_anspar_j, max_hist_jahre - 15), 1, key="calc_roll_a")
            max_roll_entn = max(5, max_hist_jahre - calc_roll_anspar)
            calc_roll_entn = st.slider("Entnahmedauer Methode A (Jahre)", 5, max_roll_entn, min(roll_entn_j, max_roll_entn), 1, key="calc_roll_e")
            f_rs = (1.0 + makro.inflation_pa) ** calc_roll_anspar
            f_re = (1.0 + makro.inflation_pa) ** (calc_roll_anspar + calc_roll_entn)
            st.markdown(
                f'<div class="info-panel">Gesamtdauer: <b>{calc_roll_anspar + calc_roll_entn} Jahre</b> '
                f'(maximal verfügbar: {max_hist_jahre} Jahre).<br>'
                f'Wunschrente real: <b>{calc_wunsch_rente:,.0f} Euro pro Monat</b> | '
                f'Nominal zu Rentenbeginn (Ziel-Inflation): <b>{calc_wunsch_rente * f_rs:,.0f} Euro</b> | '
                f'Am Ende: <b>{calc_wunsch_rente * f_re:,.0f} Euro</b>.</div>'.replace(",", "."),
                unsafe_allow_html=True,
            )

        with c_m2:
            st.markdown("**Methode B: Kalibrierter Block-Bootstrap**")
            calc_boot_anspar = st.slider("Anspardauer Methode B (Jahre)", 10, 50, max(10, boot_renten_alter - boot_start_alter), 1, key="calc_boot_a")
            calc_boot_entn = st.slider("Entnahmedauer Methode B (Jahre)", 10, 45, max(10, boot_end_alter - boot_renten_alter), 1, key="calc_boot_e")
            f_bs = (1.0 + makro.inflation_pa) ** calc_boot_anspar
            f_be = (1.0 + makro.inflation_pa) ** (calc_boot_anspar + calc_boot_entn)
            st.markdown(
                f'<div class="info-panel">Gesamtdauer: <b>{calc_boot_anspar + calc_boot_entn} Jahre</b> '
                f'(entspricht zum Beispiel Alter 25 bis {25 + calc_boot_anspar + calc_boot_entn}).<br>'
                f'Wunschrente real: <b>{calc_wunsch_rente:,.0f} Euro pro Monat</b> | '
                f'Nominal zu Rentenbeginn (Ziel-Inflation): <b>{calc_wunsch_rente * f_bs:,.0f} Euro</b> | '
                f'Am Ende: <b>{calc_wunsch_rente * f_be:,.0f} Euro</b>.</div>'.replace(",", "."),
                unsafe_allow_html=True,
            )

        if st.button("Sparraten- und Rentenrechnung für beide Methoden starten", type="primary"):
            with st.spinner("Berechne sichere Monatsrenten und erforderliche Sparraten für beide Methoden..."):
                try:
                    df_calc_roll = berechne_sparraten_und_renten_rechner(
                        "rollierend", STRATEGIEN_REIHENFOLGE, float(calc_aktuelle_sparrate), float(calc_wunsch_rente),
                        float(calc_max_pleite), kurse_m, int(calc_roll_anspar), int(calc_roll_entn),
                        int(boot_renten_alter), makro, steuer, kosten, allokation, kalibrierung, is_real=is_real,
                    )
                except ValueError as exc:
                    df_calc_roll = None
                    st.warning(str(exc))

                df_calc_boot = berechne_sparraten_und_renten_rechner(
                    "bootstrap", STRATEGIEN_REIHENFOLGE, float(calc_aktuelle_sparrate), float(calc_wunsch_rente),
                    float(calc_max_pleite), kurse_m, int(calc_boot_anspar), int(calc_boot_entn),
                    int(boot_renten_alter), makro, steuer, kosten, allokation, kalibrierung,
                    block_monate=int(boot_block_m), n_boot_pfade=int(boot_n_pfade), seed=int(boot_seed), is_real=is_real,
                )

            st.subheader(
                f"Ergebnis Methode A: Rollierende Startmonate ({calc_roll_anspar} Jahre Einzahlung, {calc_roll_entn} Jahre Entnahme, "
                f"maximal {calc_max_pleite} Prozent Pleitewahrscheinlichkeit, {darstellung})"
            )
            if df_calc_roll is not None:
                st.dataframe(df_calc_roll, use_container_width=True, hide_index=True)

            st.subheader(
                f"Ergebnis Methode B: Kalibrierter Block-Bootstrap ({calc_boot_anspar} Jahre Einzahlung, {calc_boot_entn} Jahre Entnahme, "
                f"maximal {calc_max_pleite} Prozent Pleitewahrscheinlichkeit, {darstellung})"
            )
            st.dataframe(df_calc_boot, use_container_width=True, hide_index=True)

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

    # =========================================================================
    # REITER 5: PRODUKT-DOSSIERS
    # =========================================================================
    with tab_prod:
        st.caption(
            f"Alle Berechnungen, Grafiken und Beispielwerte in den Produkt-Dossiers passen sich live an deine "
            f"Regler-Einstellungen (feste Rendite: {det_rendite_pct:.2f} Prozent, Darstellung: {darstellung}) an.".replace(".", ",")
        )
        p_tabs = st.tabs(STRATEGIEN_REIHENFOLGE)
        for p_tab, p_name in zip(p_tabs, STRATEGIEN_REIHENFOLGE):
            with p_tab:
                render_produkt_detailseite(
                    p_name, det_res, det_jahre_x, det_anspar_j, det_rendite_pct / 100.0,
                    float(start_budget_real), float(ziel_entnahme_real), int(boot_renten_alter),
                    makro, steuer, kosten, allokation, is_real=is_real,
                )

    # =========================================================================
    # REITER 6: METHODIK, ABWÄHLBARE REALISMUS-MODULE & LIMITATIONEN
    # =========================================================================
    with tab_docs:
        st.header("1. Abwählbare Realismus-Module (Punkt 4 der Seitenleiste)")
        st.dataframe(pd.DataFrame([
            ("Dynamische Zins-, Inflations- und Dividendenzyklen", "Aktiv" if dyn_makro_aktiv else "Abgewählt", "Inflation folgt einem AR(1)-Zyklus (0 bis 7,5 %) um deinen Zielwert; Tagesgeldzins und Vorabpauschalen-Basiszins reagieren zeitverzögert darauf; Dividenden schwanken leicht zyklisch."),
            ("Progressiver Einkommensteuertarif (§ 32a EStG)", "Aktiv" if prog_est_aktiv else "Abgewählt", f"Berücksichtigt Grundfreibetrag (12.348 Euro real) und ansteigende Progression oberhalb deines sonstigen Alterseinkommens ({sonst_einkommen_real:,.0f} Euro real).".replace(",", ".")),
            ("Steuerreform-Stresstest", f"Aktiv ab Jahr {reform_ab_jahr}" if reform_aktiv else "Abgewählt", f"Simuliert eine künftige Anhebung der Abgeltungssteuer auf {reform_abg_pct:.1f} % sowie +{reform_est_zuschlag_pct:.1f} Prozentpunkte auf die Einkommensteuer.".replace(".", ",")),
            ("Kalibrierter Block-Bootstrap (Methode B)", f"-{boot_drift_daempfung_pct:.2f} % Drift" + (" + Mean-Reversion" if boot_mean_reversion else ""), "Dämpft den außergewöhnlichen historischen 1972–2023-Rückenwind und begrenzt unrealistische 16–100-Mio-Euro-Ausreißer."),
        ], columns=["Modul", "Aktueller Status", "Wirkungsweise im Programmcode"]), use_container_width=True, hide_index=True)

        st.header("2. Verbleibende Limitationen gegenüber der Realität")
        st.dataframe(pd.DataFrame([
            ("Währungsrisiko zwischen US-Dollar und Euro", "Die Ursprungsdatei notiert in US-Dollar; historische Wechselkursschwankungen zum Euro beziehungsweise zur D-Mark fehlen."),
            ("Keine individuellen Sterbetafeln", "Die Auszahlphase läuft bis zum eingestellten Endalter ohne individuelle Sterbewahrscheinlichkeiten."),
            ("Vereinfachte gesetzliche Rente", "Sonstiges Alterseinkommen dient nur zur korrekten Einordnung in den Einkommensteuertarif, wird aber nicht als separate Auszahlungsquelle im Kapitalstock geführt."),
        ], columns=["Bereich", "Verbleibende Vereinfachung"]), use_container_width=True, hide_index=True)

        st.header("3. Legende und Begriffserklärungen")
        st.markdown(
            '<div class="legend-box">'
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
