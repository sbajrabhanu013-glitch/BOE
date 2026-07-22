# -*- coding: utf-8 -*-
"""BOE Intelligence Studio — advanced Streamlit presentation layer.

This file deliberately keeps ``Extract_BoE_2026.py`` separate and unchanged.
It imports the original extraction functions, adds an upload/generate/review/
download workflow, and performs non-destructive validation after extraction.

Run locally:
    streamlit run BOE_Advanced_UI.py
"""

from __future__ import annotations

import contextlib
import hashlib
import html
import importlib.util
import io
import re
import tempfile
import threading
import traceback
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from types import ModuleType
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import load_workbook


# -----------------------------------------------------------------------------
# Application configuration
# -----------------------------------------------------------------------------
APP_TITLE = "BOE Intelligence Studio"
APP_SUBTITLE = "Bill of Entry extraction, validation and Excel delivery"
APP_VERSION = "3.0"
MAX_FILE_SIZE_MB = 50
MAX_FILES_PER_BATCH = 20
EXPECTED_ENGINE_FUNCTIONS = (
    "safe_text_from_page",
    "safe_tables_from_page",
    "extract_header_from_first_page_table",
    "extract_exchange_rate",
    "extract_invoice_items",
    "extract_duty_items",
    "write_excel",
)
_ENGINE_LOCK = threading.Lock()

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        "About": (
            "BOE Intelligence Studio uses the existing Extract_BoE_2026.py "
            "engine without modifying its extraction rules."
        )
    },
)


# -----------------------------------------------------------------------------
# Engine discovery — prevents a raw ModuleNotFoundError on Streamlit Cloud
# -----------------------------------------------------------------------------
def _normalise_stem(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def discover_extractor_file() -> Tuple[Optional[Path], List[Path]]:
    """Find the unchanged extractor beside this UI file.

    The exact filename is preferred. A conservative filename scan is used only
    to give a useful diagnostic when GitHub altered spaces/capitalisation.
    """
    app_dir = Path(__file__).resolve().parent
    exact = app_dir / "Extract_BoE_2026.py"
    inspected: List[Path] = []

    if exact.is_file():
        return exact, [exact]

    target_stems = {
        "extractboe2026",
        "boeextract2026",
        "extractboe",
    }
    for candidate in sorted(app_dir.glob("*.py")):
        if candidate.resolve() == Path(__file__).resolve():
            continue
        inspected.append(candidate)
        stem = _normalise_stem(candidate.stem)
        if stem in target_stems or (
            "extract" in stem and "boe" in stem and "2026" in stem
        ):
            return candidate, inspected

    return None, inspected


def load_extractor_engine(path: Path) -> ModuleType:
    spec = importlib.util.spec_from_file_location("boe_original_extractor", path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Unable to create an import specification for {path.name}.")

    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)

    missing = [name for name in EXPECTED_ENGINE_FUNCTIONS if not hasattr(module, name)]
    if missing:
        raise ImportError(
            "Extractor file was found, but required functions are missing: "
            + ", ".join(missing)
        )
    return module


EXTRACTOR_PATH, INSPECTED_ENGINE_FILES = discover_extractor_file()
EXTRACTOR: Optional[ModuleType] = None
ENGINE_ERROR: Optional[str] = None

if EXTRACTOR_PATH is not None:
    try:
        EXTRACTOR = load_extractor_engine(EXTRACTOR_PATH)
    except Exception as exc:  # shown as a polished in-app diagnostic below
        ENGINE_ERROR = f"{type(exc).__name__}: {exc}"
else:
    ENGINE_ERROR = "Extract_BoE_2026.py was not found beside the Streamlit app."


# -----------------------------------------------------------------------------
# Data models
# -----------------------------------------------------------------------------
@dataclass(frozen=True)
class CheckResult:
    category: str
    label: str
    status: str  # pass | warning | fail
    detail: str
    recommendation: str = ""
    weight: float = 1.0


@dataclass
class ExtractionResult:
    source_name: str
    source_size: int
    source_hash: str
    output_name: str = "BOE.xlsx"
    output_bytes: bytes = b""
    page_count: int = 0
    pages_with_text: int = 0
    table_count: int = 0
    pages_with_tables: int = 0
    port_code: Optional[str] = None
    be_no: Optional[str] = None
    be_date: Optional[str] = None
    exchange_rate: Optional[float] = None
    document_be_id: Optional[str] = None
    header_item_count: Optional[int] = None
    extracted_item_count: int = 0
    invoice_complete_count: int = 0
    duty_complete_count: int = 0
    complete_join_count: int = 0
    total_amount_foreign: float = 0.0
    total_amount_inr: float = 0.0
    total_customs_duty: float = 0.0
    total_igst: float = 0.0
    total_shipment_value: float = 0.0
    preview: pd.DataFrame = field(default_factory=pd.DataFrame)
    summary: pd.DataFrame = field(default_factory=pd.DataFrame)
    mapping_sheet: Optional[str] = None
    workbook_sheets: List[str] = field(default_factory=list)
    checks: List[CheckResult] = field(default_factory=list)
    technical_log: str = ""
    error: Optional[str] = None

    @property
    def pass_count(self) -> int:
        return sum(check.status == "pass" for check in self.checks)

    @property
    def warning_count(self) -> int:
        return sum(check.status == "warning" for check in self.checks)

    @property
    def fail_count(self) -> int:
        return sum(check.status == "fail" for check in self.checks)

    @property
    def quality_score(self) -> int:
        if self.error or not self.checks:
            return 0
        values = {"pass": 1.0, "warning": 0.50, "fail": 0.0}
        numerator = sum(values.get(c.status, 0.0) * c.weight for c in self.checks)
        denominator = sum(c.weight for c in self.checks) or 1.0
        return int(round(100 * numerator / denominator))

    @property
    def grade(self) -> str:
        score = self.quality_score
        if self.error:
            return "Failed"
        if score >= 90:
            return "Excellent"
        if score >= 75:
            return "Good"
        if score >= 55:
            return "Review"
        return "High risk"


# -----------------------------------------------------------------------------
# Visual system
# -----------------------------------------------------------------------------
CSS = r"""
<style>
:root {
    --boe-primary: #6d5dfc;
    --boe-primary-2: #00c2ff;
    --boe-success: #16c79a;
    --boe-warning: #ffb020;
    --boe-danger: #ff5d7a;
    --boe-ink: #0b1020;
    --boe-muted: #64748b;
    --boe-line: rgba(148, 163, 184, 0.22);
    --boe-panel: rgba(255,255,255,0.74);
    --boe-panel-strong: rgba(255,255,255,0.90);
    --boe-shadow: 0 22px 70px rgba(15, 23, 42, 0.14);
    --boe-radius-xl: 28px;
    --boe-radius-lg: 20px;
    --boe-radius-md: 14px;
}

@media (prefers-color-scheme: dark) {
    :root {
        --boe-ink: #f8fafc;
        --boe-muted: #a5b4c7;
        --boe-line: rgba(148, 163, 184, 0.18);
        --boe-panel: rgba(15, 23, 42, 0.70);
        --boe-panel-strong: rgba(15, 23, 42, 0.90);
        --boe-shadow: 0 24px 80px rgba(0, 0, 0, 0.34);
    }
}

html { scroll-behavior: smooth; }

.stApp {
    overflow-x: hidden;
    background:
      radial-gradient(circle at 8% -4%, rgba(109,93,252,.19), transparent 28%),
      radial-gradient(circle at 97% 2%, rgba(0,194,255,.15), transparent 24%),
      radial-gradient(circle at 78% 82%, rgba(22,199,154,.08), transparent 24%),
      linear-gradient(180deg, rgba(248,250,252,.78), rgba(241,245,249,.44));
}

@media (prefers-color-scheme: dark) {
    .stApp {
      background:
        radial-gradient(circle at 8% -4%, rgba(109,93,252,.20), transparent 28%),
        radial-gradient(circle at 97% 2%, rgba(0,194,255,.13), transparent 24%),
        radial-gradient(circle at 78% 82%, rgba(22,199,154,.08), transparent 24%),
        linear-gradient(180deg, #070b14, #0b1120 68%, #070b14);
    }
}

.stApp::before {
    content: "";
    position: fixed;
    inset: 0;
    pointer-events: none;
    opacity: .22;
    z-index: 0;
    background-image:
       linear-gradient(rgba(148,163,184,.08) 1px, transparent 1px),
       linear-gradient(90deg, rgba(148,163,184,.08) 1px, transparent 1px);
    background-size: 56px 56px;
    -webkit-mask-image: linear-gradient(to bottom, rgba(0,0,0,.8), transparent 76%);
    mask-image: linear-gradient(to bottom, rgba(0,0,0,.8), transparent 76%);
}

.block-container {
    position: relative;
    z-index: 1;
    max-width: 1580px;
    padding-top: 1.15rem;
    padding-bottom: 5rem;
}

/* Ambient motion */
.boe-orb {
    position: fixed;
    width: 28rem;
    height: 28rem;
    border-radius: 999px;
    pointer-events: none;
    filter: blur(80px);
    opacity: .12;
    z-index: 0;
    animation: boeFloat 13s ease-in-out infinite alternate;
}
.boe-orb.one { top: -10rem; left: -8rem; background: #6d5dfc; }
.boe-orb.two { top: 28%; right: -14rem; background: #00c2ff; animation-delay: -5s; }
.boe-orb.three { bottom: -15rem; left: 28%; background: #16c79a; animation-delay: -9s; }
@keyframes boeFloat {
    from { transform: translate3d(-2%, -2%, 0) scale(.94); }
    to { transform: translate3d(5%, 7%, 0) scale(1.08); }
}

/* Top navigation */
.boe-topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1rem;
    padding: .78rem 1rem;
    margin-bottom: 1rem;
    border: 1px solid var(--boe-line);
    border-radius: 18px;
    background: var(--boe-panel);
    backdrop-filter: blur(18px) saturate(140%);
    -webkit-backdrop-filter: blur(18px) saturate(140%);
    box-shadow: 0 10px 34px rgba(15,23,42,.08);
    animation: boeDrop .55s cubic-bezier(.2,.8,.2,1) both;
}
.boe-brand { display:flex; align-items:center; gap:.72rem; min-width:0; }
.boe-brand-mark {
    width: 38px; height: 38px; border-radius: 12px;
    display:grid; place-items:center; color:white; font-size:1.05rem; font-weight:900;
    background: linear-gradient(135deg, var(--boe-primary), var(--boe-primary-2));
    box-shadow: 0 12px 28px rgba(109,93,252,.28);
}
.boe-brand-title { font-size:.98rem; font-weight:850; letter-spacing:-.02em; color:var(--boe-ink); }
.boe-brand-sub { font-size:.73rem; color:var(--boe-muted); margin-top:.04rem; }
.boe-engine-pill {
    display:inline-flex; align-items:center; gap:.45rem; white-space:nowrap;
    padding:.40rem .70rem; border-radius:999px; font-size:.75rem; font-weight:800;
    color:#047857; background:rgba(16,185,129,.11); border:1px solid rgba(16,185,129,.24);
}
.boe-engine-pill.bad { color:#be123c; background:rgba(244,63,94,.11); border-color:rgba(244,63,94,.24); }
.boe-dot { width:8px; height:8px; border-radius:50%; background:currentColor; box-shadow:0 0 0 0 currentColor; animation:boePulse 1.8s infinite; }
@keyframes boePulse { 0%{box-shadow:0 0 0 0 rgba(16,185,129,.55)} 70%{box-shadow:0 0 0 8px rgba(16,185,129,0)} 100%{box-shadow:0 0 0 0 rgba(16,185,129,0)} }
@keyframes boeDrop { from{opacity:0; transform:translateY(-12px)} to{opacity:1; transform:translateY(0)} }

/* Hero */
.boe-hero {
    position: relative;
    overflow: hidden;
    min-height: 330px;
    display: grid;
    grid-template-columns: minmax(0, 1.25fr) minmax(280px, .75fr);
    align-items: center;
    gap: 2.2rem;
    padding: clamp(1.55rem, 3vw, 3rem);
    border-radius: var(--boe-radius-xl);
    color: white;
    background:
      radial-gradient(circle at 82% 12%, rgba(0,194,255,.44), transparent 27%),
      radial-gradient(circle at 25% 120%, rgba(22,199,154,.25), transparent 35%),
      linear-gradient(135deg, #10142a 0%, #302477 52%, #075985 100%);
    box-shadow: 0 30px 90px rgba(30,41,59,.28);
    isolation: isolate;
    animation: boeRise .7s cubic-bezier(.16,1,.3,1) both;
}
.boe-hero::before {
    content:""; position:absolute; inset:-2px; z-index:-2; border-radius:inherit;
    background: linear-gradient(120deg, rgba(255,255,255,.65), transparent 22%, rgba(0,194,255,.45), transparent 68%, rgba(109,93,252,.62));
    background-size:220% 220%; animation:boeBorder 7s ease infinite;
}
.boe-hero::after {
    content:""; position:absolute; inset:1px; z-index:-1; border-radius:calc(var(--boe-radius-xl) - 1px);
    background:
      radial-gradient(circle at 82% 12%, rgba(0,194,255,.43), transparent 27%),
      radial-gradient(circle at 25% 120%, rgba(22,199,154,.22), transparent 35%),
      linear-gradient(135deg, #10142a 0%, #302477 52%, #075985 100%);
}
@keyframes boeBorder { 0%,100%{background-position:0% 50%} 50%{background-position:100% 50%} }
@keyframes boeRise { from{opacity:0; transform:translateY(22px) scale(.99)} to{opacity:1; transform:translateY(0) scale(1)} }
.boe-kicker {
    display:inline-flex; align-items:center; gap:.48rem; padding:.42rem .72rem; border-radius:999px;
    font-size:.76rem; font-weight:850; letter-spacing:.04em; text-transform:uppercase;
    color:#dcfce7; background:rgba(22,199,154,.13); border:1px solid rgba(167,243,208,.22);
}
.boe-hero h1 {
    margin:.85rem 0 .65rem; color:white; font-size:clamp(2.2rem,5vw,4.35rem);
    line-height:.98; letter-spacing:-.055em; max-width:850px;
}
.boe-hero .gradient-word {
    color:transparent; background:linear-gradient(90deg,#c4b5fd,#67e8f9,#a7f3d0);
    -webkit-background-clip:text; background-clip:text;
}
.boe-hero p { margin:0; max-width:760px; color:rgba(241,245,249,.86); font-size:clamp(.98rem,1.3vw,1.12rem); line-height:1.7; }
.boe-hero-tags { display:flex; flex-wrap:wrap; gap:.5rem; margin-top:1.15rem; }
.boe-hero-tag { padding:.38rem .62rem; border-radius:10px; font-size:.74rem; font-weight:750; color:#e2e8f0; background:rgba(255,255,255,.08); border:1px solid rgba(255,255,255,.12); }

/* Animated document visual */
.boe-visual { position:relative; min-height:245px; display:grid; place-items:center; }
.boe-ring { position:absolute; width:240px; height:240px; border-radius:50%; border:1px solid rgba(255,255,255,.16); animation:boeSpin 18s linear infinite; }
.boe-ring::before, .boe-ring::after { content:""; position:absolute; width:12px; height:12px; border-radius:50%; background:#67e8f9; box-shadow:0 0 24px #67e8f9; }
.boe-ring::before { top:22px; left:48px; }
.boe-ring::after { right:20px; bottom:58px; background:#a7f3d0; box-shadow:0 0 24px #a7f3d0; }
@keyframes boeSpin { to{transform:rotate(360deg)} }
.boe-doc {
    position:relative; width:190px; min-height:226px; padding:1rem; border-radius:22px;
    background:linear-gradient(160deg,rgba(255,255,255,.96),rgba(226,232,240,.88));
    box-shadow:0 30px 65px rgba(2,6,23,.36); transform:rotate(3deg);
    animation:boeDoc 4.6s ease-in-out infinite;
}
@keyframes boeDoc { 0%,100%{transform:translateY(0) rotate(3deg)} 50%{transform:translateY(-10px) rotate(-1deg)} }
.boe-doc-top { width:44%; height:10px; border-radius:99px; background:linear-gradient(90deg,#6d5dfc,#00c2ff); margin-bottom:15px; }
.boe-doc-line { height:7px; border-radius:99px; margin:9px 0; background:#cbd5e1; }
.boe-doc-line.w70{width:70%}.boe-doc-line.w85{width:85%}.boe-doc-line.w55{width:55%}
.boe-doc-table { margin-top:16px; display:grid; grid-template-columns:1.2fr .8fr .7fr; gap:5px; }
.boe-doc-cell { height:24px; border-radius:6px; background:#dbeafe; }
.boe-doc-cell:nth-child(3n+2){background:#e0e7ff}.boe-doc-cell:nth-child(3n){background:#d1fae5}
.boe-float-chip { position:absolute; padding:.48rem .62rem; border-radius:12px; color:white; font-size:.72rem; font-weight:850; background:rgba(15,23,42,.72); border:1px solid rgba(255,255,255,.16); backdrop-filter:blur(10px); box-shadow:0 12px 34px rgba(0,0,0,.18); }
.boe-float-chip.one{top:12%;right:0;animation:boeChip 3.8s ease-in-out infinite}.boe-float-chip.two{bottom:10%;left:0;animation:boeChip 4.3s ease-in-out infinite reverse}
@keyframes boeChip{0%,100%{transform:translateY(0)}50%{transform:translateY(-7px)}}

/* Workflow */
.boe-stepper { display:grid; grid-template-columns:repeat(4,1fr); gap:.65rem; margin:1rem 0; }
.boe-step { position:relative; display:flex; align-items:center; gap:.65rem; min-height:68px; padding:.8rem .9rem; border-radius:16px; border:1px solid var(--boe-line); background:var(--boe-panel); backdrop-filter:blur(14px); transition:.25s ease; }
.boe-step.active { border-color:rgba(109,93,252,.38); box-shadow:0 12px 30px rgba(109,93,252,.10); transform:translateY(-2px); }
.boe-step.done { border-color:rgba(22,199,154,.32); }
.boe-step-no { flex:0 0 auto; width:30px; height:30px; border-radius:10px; display:grid; place-items:center; font-weight:900; font-size:.78rem; color:var(--boe-muted); background:rgba(148,163,184,.12); }
.boe-step.active .boe-step-no { color:white; background:linear-gradient(135deg,var(--boe-primary),var(--boe-primary-2)); box-shadow:0 7px 18px rgba(109,93,252,.24); }
.boe-step.done .boe-step-no { color:white; background:var(--boe-success); }
.boe-step strong { display:block; color:var(--boe-ink); font-size:.82rem; }
.boe-step span { display:block; color:var(--boe-muted); font-size:.68rem; margin-top:.1rem; }

/* Panels and cards */
.boe-section { margin-top:1.15rem; padding:1.1rem; border:1px solid var(--boe-line); border-radius:var(--boe-radius-lg); background:var(--boe-panel); backdrop-filter:blur(18px) saturate(130%); box-shadow:0 14px 44px rgba(15,23,42,.07); animation:boeRise .55s cubic-bezier(.16,1,.3,1) both; }
div[data-testid="stVerticalBlockBorderWrapper"] { margin-top:.65rem; border:1px solid var(--boe-line) !important; border-radius:var(--boe-radius-lg) !important; background:var(--boe-panel) !important; backdrop-filter:blur(18px) saturate(130%); box-shadow:0 14px 44px rgba(15,23,42,.07); animation:boeRise .55s cubic-bezier(.16,1,.3,1) both; }
.boe-section-head { display:flex; align-items:flex-start; justify-content:space-between; gap:1rem; margin-bottom:.85rem; }
.boe-section-title { color:var(--boe-ink); font-size:1.08rem; font-weight:900; letter-spacing:-.025em; }
.boe-section-sub { color:var(--boe-muted); font-size:.78rem; margin-top:.16rem; }
.boe-mini-pill { padding:.33rem .55rem; border-radius:999px; color:#4338ca; background:rgba(109,93,252,.10); border:1px solid rgba(109,93,252,.18); font-size:.70rem; font-weight:850; white-space:nowrap; }

.boe-feature-grid { display:grid; grid-template-columns:repeat(3,1fr); gap:.75rem; margin-top:1rem; }
.boe-feature { position:relative; overflow:hidden; padding:1rem; border-radius:18px; border:1px solid var(--boe-line); background:var(--boe-panel); backdrop-filter:blur(16px); transition:transform .25s ease, box-shadow .25s ease, border-color .25s ease; animation:boeRise .65s both; }
.boe-feature:nth-child(2){animation-delay:.08s}.boe-feature:nth-child(3){animation-delay:.16s}
.boe-feature:hover { transform:translateY(-5px); border-color:rgba(109,93,252,.34); box-shadow:0 20px 42px rgba(15,23,42,.10); }
.boe-feature::after { content:""; position:absolute; inset:-70% -30%; background:linear-gradient(110deg,transparent 42%,rgba(255,255,255,.22) 50%,transparent 58%); transform:translateX(-70%); transition:transform .7s ease; }
.boe-feature:hover::after { transform:translateX(70%); }
.boe-feature-icon { width:36px; height:36px; display:grid; place-items:center; border-radius:12px; color:white; background:linear-gradient(135deg,var(--boe-primary),var(--boe-primary-2)); box-shadow:0 10px 22px rgba(109,93,252,.20); }
.boe-feature h3 { margin:.78rem 0 .28rem; color:var(--boe-ink); font-size:.95rem; }
.boe-feature p { margin:0; color:var(--boe-muted); font-size:.77rem; line-height:1.55; }

/* File cards */
.boe-file-list { display:grid; gap:.62rem; margin:.75rem 0 .15rem; }
.boe-file-card { display:grid; grid-template-columns:auto minmax(0,1fr) auto; align-items:center; gap:.8rem; padding:.78rem .9rem; border-radius:15px; border:1px solid var(--boe-line); background:rgba(148,163,184,.055); transition:.22s ease; }
.boe-file-card:hover { transform:translateX(3px); border-color:rgba(0,194,255,.32); background:rgba(0,194,255,.045); }
.boe-file-icon { width:40px; height:40px; display:grid; place-items:center; border-radius:12px; color:#be123c; font-size:.83rem; font-weight:950; background:rgba(244,63,94,.10); border:1px solid rgba(244,63,94,.14); }
.boe-file-name { color:var(--boe-ink); font-weight:820; font-size:.83rem; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.boe-file-meta { color:var(--boe-muted); font-size:.69rem; margin-top:.12rem; }
.boe-file-ready { color:#047857; font-size:.69rem; font-weight:850; padding:.28rem .48rem; border-radius:999px; background:rgba(16,185,129,.10); }

/* Metrics */
.boe-metric-grid { display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:.7rem; }
.boe-metric { position:relative; overflow:hidden; min-height:112px; padding:.9rem; border-radius:17px; border:1px solid var(--boe-line); background:var(--boe-panel); transition:.24s ease; }
.boe-metric:hover { transform:translateY(-3px); box-shadow:0 16px 32px rgba(15,23,42,.09); }
.boe-metric::before { content:""; position:absolute; left:0; top:0; bottom:0; width:3px; background:linear-gradient(var(--boe-primary),var(--boe-primary-2)); }
.boe-metric-label { color:var(--boe-muted); font-size:.68rem; font-weight:800; text-transform:uppercase; letter-spacing:.055em; }
.boe-metric-value { color:var(--boe-ink); font-size:1.28rem; font-weight:930; letter-spacing:-.035em; margin-top:.45rem; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.boe-metric-note { color:var(--boe-muted); font-size:.67rem; margin-top:.24rem; }

/* Results */
.boe-result-shell { margin-top:1rem; border:1px solid var(--boe-line); border-radius:22px; background:var(--boe-panel); box-shadow:0 18px 55px rgba(15,23,42,.09); overflow:hidden; animation:boeRise .6s both; }
.boe-result-head { display:grid; grid-template-columns:auto minmax(0,1fr) auto; align-items:center; gap:1rem; padding:1rem 1.05rem; border-bottom:1px solid var(--boe-line); background:linear-gradient(90deg,rgba(109,93,252,.07),rgba(0,194,255,.04),transparent); }
.boe-score { --score:0; width:66px; height:66px; border-radius:50%; display:grid; place-items:center; background:conic-gradient(var(--boe-primary) calc(var(--score)*1%), rgba(148,163,184,.15) 0); position:relative; box-shadow:0 12px 28px rgba(109,93,252,.16); }
.boe-score::before { content:""; position:absolute; inset:7px; border-radius:50%; background:var(--boe-panel-strong); }
.boe-score span { position:relative; color:var(--boe-ink); font-weight:950; font-size:.87rem; }
.boe-result-name { color:var(--boe-ink); font-size:1rem; font-weight:900; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.boe-result-meta { color:var(--boe-muted); font-size:.71rem; margin-top:.18rem; }
.boe-grade { padding:.38rem .62rem; border-radius:999px; font-size:.72rem; font-weight:900; color:#4338ca; background:rgba(109,93,252,.10); border:1px solid rgba(109,93,252,.16); }
.boe-grade.good { color:#047857; background:rgba(16,185,129,.10); border-color:rgba(16,185,129,.18); }
.boe-grade.warn { color:#b45309; background:rgba(245,158,11,.11); border-color:rgba(245,158,11,.18); }
.boe-grade.bad { color:#be123c; background:rgba(244,63,94,.10); border-color:rgba(244,63,94,.18); }

/* Validation */
.boe-check { display:grid; grid-template-columns:auto minmax(0,1fr); gap:.75rem; padding:.78rem .1rem; border-bottom:1px solid var(--boe-line); }
.boe-check:last-child { border-bottom:0; }
.boe-check-icon { width:30px; height:30px; display:grid; place-items:center; border-radius:10px; font-size:.75rem; font-weight:950; }
.boe-check-icon.pass { color:#047857; background:rgba(16,185,129,.11); }
.boe-check-icon.warning { color:#b45309; background:rgba(245,158,11,.12); }
.boe-check-icon.fail { color:#be123c; background:rgba(244,63,94,.11); }
.boe-check-title { color:var(--boe-ink); font-size:.80rem; font-weight:860; }
.boe-check-cat { color:var(--boe-muted); font-size:.65rem; text-transform:uppercase; letter-spacing:.05em; margin-left:.35rem; }
.boe-check-detail { color:var(--boe-muted); font-size:.73rem; line-height:1.48; margin-top:.15rem; }
.boe-check-rec { color:#6366f1; font-size:.69rem; margin-top:.22rem; }

/* Native Streamlit refinements */
div[data-testid="stFileUploader"] { padding:.38rem; border:1px dashed rgba(109,93,252,.42); border-radius:18px; background:rgba(109,93,252,.035); transition:.25s ease; }
div[data-testid="stFileUploader"]:hover { border-color:rgba(0,194,255,.70); background:rgba(0,194,255,.045); box-shadow:0 15px 36px rgba(0,194,255,.08); }
[data-testid="stFileUploaderDropzone"] { border:0 !important; border-radius:15px !important; background:transparent !important; min-height:126px; }
.stButton > button, .stDownloadButton > button { position:relative; overflow:hidden; width:100%; min-height:2.85rem; border-radius:13px !important; font-weight:850 !important; letter-spacing:-.01em; transition:transform .18s ease, box-shadow .18s ease, border-color .18s ease; }
.stButton > button:hover, .stDownloadButton > button:hover { transform:translateY(-2px); box-shadow:0 12px 28px rgba(109,93,252,.16); }
.stButton > button[kind="primary"] { color:white !important; border:0 !important; background:linear-gradient(100deg,var(--boe-primary),#4f46e5,var(--boe-primary-2)) !important; background-size:200% 100% !important; animation:boeButton 4s ease infinite; }
@keyframes boeButton { 0%,100%{background-position:0% 50%} 50%{background-position:100% 50%} }
[data-testid="stMetric"] { border:1px solid var(--boe-line); border-radius:16px; padding:.75rem .82rem; background:rgba(148,163,184,.045); }
[data-baseweb="tab-list"] { gap:.35rem; padding:.32rem; border-radius:14px; background:rgba(148,163,184,.08); }
[data-baseweb="tab"] { height:2.55rem; border-radius:11px; padding:0 .85rem; font-weight:800; }
[data-baseweb="tab-highlight"] { border-radius:11px; background:linear-gradient(90deg,var(--boe-primary),var(--boe-primary-2)); }
[data-testid="stDataFrame"] { border:1px solid var(--boe-line); border-radius:16px; overflow:hidden; }
[data-testid="stProgress"] > div > div { background:linear-gradient(90deg,var(--boe-primary),var(--boe-primary-2),var(--boe-success)); background-size:200% 100%; animation:boeButton 2.5s linear infinite; }
[data-testid="stSidebar"] { border-right:1px solid var(--boe-line); background:rgba(248,250,252,.78); backdrop-filter:blur(22px); }
@media (prefers-color-scheme: dark) { [data-testid="stSidebar"] { background:rgba(2,6,23,.78); } }
[data-testid="stSidebar"] .block-container { padding-top:1.2rem; }
.boe-side-brand { padding:.8rem; border-radius:17px; color:white; background:linear-gradient(135deg,#111827,#312e81 58%,#075985); box-shadow:0 18px 42px rgba(15,23,42,.18); margin-bottom:.9rem; }
.boe-side-brand strong { display:block; font-size:.96rem; }
.boe-side-brand span { display:block; margin-top:.18rem; color:rgba(226,232,240,.78); font-size:.69rem; }
.boe-side-status { display:flex; align-items:center; gap:.48rem; padding:.58rem .65rem; border-radius:12px; color:#047857; background:rgba(16,185,129,.09); font-size:.72rem; font-weight:820; border:1px solid rgba(16,185,129,.16); }
.boe-side-status.bad { color:#be123c; background:rgba(244,63,94,.09); border-color:rgba(244,63,94,.16); }
.boe-side-note { color:var(--boe-muted); font-size:.70rem; line-height:1.55; padding:.25rem .05rem; }

/* Empty/error states */
.boe-empty { text-align:center; padding:2rem 1rem; border:1px dashed var(--boe-line); border-radius:18px; color:var(--boe-muted); background:rgba(148,163,184,.035); }
.boe-empty-icon { width:54px; height:54px; margin:0 auto .75rem; display:grid; place-items:center; border-radius:17px; color:#6366f1; font-size:1.35rem; background:rgba(109,93,252,.09); animation:boeDoc 4.8s ease-in-out infinite; }
.boe-error { padding:1rem; border-radius:18px; border:1px solid rgba(244,63,94,.22); background:linear-gradient(135deg,rgba(244,63,94,.09),rgba(251,113,133,.035)); }
.boe-error h3 { color:#be123c; margin:0 0 .4rem; }
.boe-error p { color:var(--boe-muted); margin:.25rem 0; font-size:.78rem; }

/* Responsive */
@media (max-width: 1100px) {
    .boe-hero { grid-template-columns:1fr; }
    .boe-visual { display:none; }
    .boe-metric-grid { grid-template-columns:repeat(3,1fr); }
}
@media (max-width: 780px) {
    .boe-stepper { grid-template-columns:repeat(2,1fr); }
    .boe-feature-grid { grid-template-columns:1fr; }
    .boe-metric-grid { grid-template-columns:repeat(2,1fr); }
    .boe-result-head { grid-template-columns:auto minmax(0,1fr); }
    .boe-grade { display:none; }
    .boe-topbar { align-items:flex-start; }
}
@media (max-width: 520px) {
    .boe-stepper { grid-template-columns:1fr; }
    .boe-metric-grid { grid-template-columns:1fr; }
    .boe-engine-pill { display:none; }
    .boe-hero { min-height:auto; }
}

/* Respect reduced motion */
@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after { animation-duration:.01ms !important; animation-iteration-count:1 !important; scroll-behavior:auto !important; transition-duration:.01ms !important; }
}
</style>
<div class="boe-orb one"></div>
<div class="boe-orb two"></div>
<div class="boe-orb three"></div>
"""

st.markdown(CSS, unsafe_allow_html=True)


# -----------------------------------------------------------------------------
# Generic helpers
# -----------------------------------------------------------------------------
def human_size(size_bytes: int) -> str:
    value = float(size_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{int(value)} B" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{size_bytes} B"


def safe_uploaded_name(name: str) -> str:
    base = Path(name).name
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", base)
    return cleaned or "uploaded_boe.pdf"


def short_hash(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def batch_fingerprint(files: Sequence[Any]) -> str:
    digest = hashlib.sha256()
    for uploaded in files:
        data = uploaded.getvalue()
        digest.update(uploaded.name.encode("utf-8", errors="ignore"))
        digest.update(len(data).to_bytes(8, "big"))
        digest.update(hashlib.sha256(data).digest())
    return digest.hexdigest()


def safe_float(value: Any) -> float:
    try:
        if value is None or pd.isna(value):
            return 0.0
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def dataframe_sum(df: pd.DataFrame, column: str) -> float:
    if df.empty or column not in df.columns:
        return 0.0
    return float(pd.to_numeric(df[column], errors="coerce").fillna(0).sum())


def nonempty_count(df: pd.DataFrame, columns: Sequence[str]) -> int:
    if df.empty or not all(column in df.columns for column in columns):
        return 0
    mask = pd.Series(True, index=df.index)
    for column in columns:
        series = df[column]
        mask &= series.notna() & series.astype(str).str.strip().ne("")
    return int(mask.sum())


def values_close(left: Any, right: Any, tolerance: float = 1.0) -> bool:
    try:
        return abs(float(left) - float(right)) <= tolerance
    except (TypeError, ValueError):
        return False


def esc(value: Any) -> str:
    return html.escape("" if value is None else str(value))


def metric_value(value: Any, fallback: str = "—") -> str:
    if value is None or value == "":
        return fallback
    return str(value)


def money(value: float) -> str:
    return f"₹{value:,.2f}"


def output_filename(
    be_date: Optional[str], be_no: Optional[str], source_name: str, smart_naming: bool
) -> str:
    if not smart_naming:
        return "BOE.xlsx"
    if EXTRACTOR is not None and hasattr(EXTRACTOR, "format_output_name"):
        try:
            return str(EXTRACTOR.format_output_name(be_date, be_no, Path(source_name).stem))
        except Exception:
            pass
    if be_no:
        return f"{safe_uploaded_name(be_no)}.xlsx"
    return f"{Path(source_name).stem}_BOE.xlsx"


# -----------------------------------------------------------------------------
# Extraction and workbook helpers
# -----------------------------------------------------------------------------
def inspect_pdf(pdf_path: Path) -> Tuple[int, int, int, int]:
    if EXTRACTOR is None:
        raise RuntimeError("Extractor engine is unavailable.")

    page_count = 0
    pages_with_text = 0
    table_count = 0
    pages_with_tables = 0

    with pdfplumber.open(str(pdf_path)) as pdf:
        page_count = len(pdf.pages)
        for page in pdf.pages:
            text = EXTRACTOR.safe_text_from_page(page)
            if len(re.sub(r"\s+", "", text)) >= 60:
                pages_with_text += 1
            tables = EXTRACTOR.safe_tables_from_page(page)
            if tables:
                pages_with_tables += 1
                table_count += len(tables)

    return page_count, pages_with_text, table_count, pages_with_tables


def combine_original_rows(
    invoice_items: Sequence[Dict[str, Any]],
    duty_items: Sequence[Dict[str, Any]],
    port_code: Optional[str],
    actual_be_no: Optional[str],
    be_date: Optional[str],
    exchange_rate: Optional[float],
    document_be_id: Optional[str],
) -> List[Dict[str, Any]]:
    """Apply the original process_one_pdf joining and calculation rules."""
    invoice_map = {row["Item SNo"]: row for row in invoice_items}
    duty_map = {row["Item SNo"]: row for row in duty_items}
    all_item_nos = sorted(set(invoice_map) | set(duty_map))

    combined_rows: List[Dict[str, Any]] = []
    for sno in all_item_nos:
        inv = invoice_map.get(sno, {})
        dut = duty_map.get(sno, {})
        amount = inv.get("Amount")
        qty = inv.get("Quantity")
        amount_inr = (
            amount * exchange_rate
            if amount is not None and exchange_rate is not None
            else None
        )
        bcd_amount = dut.get("BCD Amount")
        sws_amount = dut.get("SWS Amount")

        total_shipment_value = None
        per_piece_cost = None
        if amount_inr is not None or bcd_amount is not None or sws_amount is not None:
            total_shipment_value = (amount_inr or 0) + (bcd_amount or 0) + (sws_amount or 0)
        if total_shipment_value is not None and qty not in (None, 0):
            per_piece_cost = total_shipment_value / qty

        combined_rows.append(
            {
                "Port Code": port_code,
                "BE No": actual_be_no,
                "BE Date": be_date,
                "Exchange Rate": exchange_rate,
                "Document BE ID": document_be_id,
                "Item SNo": sno,
                "CTH": inv.get("CTH") or dut.get("CTH"),
                "Description": inv.get("Description") or dut.get("Description"),
                "Unit Price": inv.get("Unit Price"),
                "Quantity": qty,
                "UQC": inv.get("UQC"),
                "Amount": amount,
                "Amount INR": amount_inr,
                "Assessable Value": dut.get("Assessable Value"),
                "Total Customs Duty": dut.get("Total Customs Duty"),
                "BCD Rate %": dut.get("BCD Rate %"),
                "BCD Amount": bcd_amount,
                "SWS Rate %": dut.get("SWS Rate %"),
                "SWS Amount": sws_amount,
                "IGST Rate %": dut.get("IGST Rate %"),
                "IGST Amount": dut.get("IGST Amount"),
                "Total Shipment Value": total_shipment_value,
                "Per Piece Cost": per_piece_cost,
                "Invoice Page": inv.get("Invoice Page"),
                "Duty Page": dut.get("Duty Page"),
            }
        )
    return combined_rows


def workbook_to_frames(
    output_bytes: bytes,
) -> Tuple[pd.DataFrame, pd.DataFrame, Optional[str], List[str]]:
    wb = load_workbook(io.BytesIO(output_bytes), data_only=False, read_only=True)
    try:
        sheet_names = list(wb.sheetnames)

        preview = pd.DataFrame()
        if "Item_Wise_Duty" in wb.sheetnames:
            ws = wb["Item_Wise_Duty"]
            headers = [ws.cell(row=3, column=column).value for column in range(1, ws.max_column + 1)]
            rows: List[List[Any]] = []
            for row_no in range(4, ws.max_row + 1):
                row = [ws.cell(row=row_no, column=column).value for column in range(1, ws.max_column + 1)]
                if any(value not in (None, "") for value in row):
                    rows.append(row)
            preview = pd.DataFrame(rows, columns=headers)

        summary = pd.DataFrame()
        if "Summary" in wb.sheetnames:
            ws = wb["Summary"]
            rows = []
            for row_no in range(4, ws.max_row + 1):
                field_name = ws.cell(row=row_no, column=1).value
                field_value = ws.cell(row=row_no, column=2).value
                if field_name not in (None, ""):
                    rows.append({"Field": field_name, "Value": field_value})
            summary = pd.DataFrame(rows)

        mapping_sheets = [
            name for name in wb.sheetnames if re.fullmatch(r"Mapping_v\d+", name, flags=re.I)
        ]
        mapping_sheet = mapping_sheets[-1] if mapping_sheets else None
        return preview, summary, mapping_sheet, sheet_names
    finally:
        wb.close()


def validate_upload(name: str, data: bytes) -> Optional[str]:
    if not name.lower().endswith(".pdf"):
        return "Only PDF files are accepted."
    if not data:
        return "The uploaded file is empty."
    if len(data) > MAX_FILE_SIZE_MB * 1024 * 1024:
        return f"File exceeds the {MAX_FILE_SIZE_MB} MB limit."
    if not data.lstrip().startswith(b"%PDF-"):
        return "The file does not contain a valid PDF signature."
    return None


def build_checks(result: ExtractionResult) -> List[CheckResult]:
    checks: List[CheckResult] = []
    preview = result.preview

    checks.append(
        CheckResult(
            "Source",
            "PDF opened",
            "pass" if result.page_count else "fail",
            f"{result.page_count} page(s) opened successfully."
            if result.page_count
            else "No readable PDF pages were found.",
            "Confirm that the upload is a valid, non-corrupt PDF." if not result.page_count else "",
            1.4,
        )
    )

    text_ratio = result.pages_with_text / result.page_count if result.page_count else 0.0
    if text_ratio >= 0.80:
        text_status = "pass"
        text_detail = f"Selectable text detected on {result.pages_with_text}/{result.page_count} pages."
        text_rec = ""
    elif text_ratio > 0:
        text_status = "warning"
        text_detail = f"Selectable text detected on only {result.pages_with_text}/{result.page_count} pages."
        text_rec = "Use the searchable ICEGATE PDF rather than a scan or image-only copy."
    else:
        text_status = "fail"
        text_detail = "No usable text layer was detected; the original engine does not run OCR."
        text_rec = "Obtain a searchable PDF or add a separate OCR stage before this extractor."
    checks.append(CheckResult("Source", "Text layer", text_status, text_detail, text_rec, 1.6))

    if result.table_count > 0:
        table_status = "pass" if result.pages_with_tables >= min(2, result.page_count) else "warning"
        table_detail = (
            f"Detected {result.table_count} table structure(s) across "
            f"{result.pages_with_tables} page(s)."
        )
        table_rec = "" if table_status == "pass" else "Review the preview for missing item or duty rows."
    else:
        table_status = "fail"
        table_detail = "No table structures were detected for the fixed-layout extraction rules."
        table_rec = "Confirm that the BOE layout is supported and contains selectable tables."
    checks.append(CheckResult("Layout", "Table detection", table_status, table_detail, table_rec, 1.6))

    headers = {
        "Port Code": result.port_code,
        "BE Number": result.be_no,
        "BE Date": result.be_date,
        "Document BE ID": result.document_be_id,
    }
    missing_headers = [label for label, value in headers.items() if value in (None, "")]
    if not missing_headers:
        header_status, header_detail, header_rec = "pass", "All principal BOE header fields were identified.", ""
    elif len(missing_headers) <= 2:
        header_status = "warning"
        header_detail = "Missing header field(s): " + ", ".join(missing_headers) + "."
        header_rec = "Check the first-page BOE header and confirm the document layout."
    else:
        header_status = "fail"
        header_detail = "Most BOE header fields were not identified: " + ", ".join(missing_headers) + "."
        header_rec = "This PDF may use an unsupported header layout."
    checks.append(CheckResult("Header", "Header identification", header_status, header_detail, header_rec, 1.5))

    checks.append(
        CheckResult(
            "Header",
            "Exchange rate",
            "pass" if result.exchange_rate is not None else "warning",
            f"Exchange rate extracted: {result.exchange_rate:,.4f}."
            if result.exchange_rate is not None
            else "Exchange rate was not identified; Amount INR can remain blank.",
            "Verify how the exchange rate is printed in this BOE format."
            if result.exchange_rate is None
            else "",
            1.0,
        )
    )

    checks.append(
        CheckResult(
            "Items",
            "Item extraction",
            "pass" if result.extracted_item_count else "fail",
            f"Extracted {result.extracted_item_count} item row(s)."
            if result.extracted_item_count
            else "No item rows were extracted.",
            "Inspect the table column positions and confirm that this BOE layout is supported."
            if not result.extracted_item_count
            else "",
            2.0,
        )
    )

    if result.header_item_count is None:
        count_status = "warning"
        count_detail = "The total item count printed in the BOE header was not identified."
        count_rec = "Manually compare the extracted rows with the BOE header."
    elif result.header_item_count == result.extracted_item_count:
        count_status = "pass"
        count_detail = f"Header and extracted item counts both equal {result.extracted_item_count}."
        count_rec = ""
    else:
        count_status = "fail"
        count_detail = (
            f"Header shows {result.header_item_count} item(s), but "
            f"{result.extracted_item_count} row(s) were extracted."
        )
        count_rec = "Do not rely on the workbook until the missing or extra items are reviewed."
    checks.append(CheckResult("Reconciliation", "Item-count reconciliation", count_status, count_detail, count_rec, 2.0))

    total = result.extracted_item_count
    if total:
        coverage_rules = [
            ("Invoice field coverage", result.invoice_complete_count, 0.95, 0.70),
            ("Duty field coverage", result.duty_complete_count, 0.95, 0.70),
            ("Invoice-duty join", result.complete_join_count, 0.95, 0.70),
        ]
        for label, count, pass_at, warn_at in coverage_rules:
            ratio = count / total
            status = "pass" if ratio >= pass_at else "warning" if ratio >= warn_at else "fail"
            recommendation = (
                "Review incomplete rows in the Item_Wise_Duty preview."
                if status != "pass"
                else ""
            )
            checks.append(
                CheckResult(
                    "Coverage",
                    label,
                    status,
                    f"Complete values found for {count}/{total} item(s) ({ratio * 100:.1f}%).",
                    recommendation,
                    1.3 if label == "Invoice-duty join" else 1.0,
                )
            )

    critical_columns = ["Item SNo", "CTH", "Description", "Quantity", "Amount"]
    if preview.empty:
        critical_status = "fail"
        critical_detail = "No item data is available for critical-field validation."
        critical_rec = "Resolve item extraction before using the workbook."
    else:
        missing_columns = [column for column in critical_columns if column not in preview.columns]
        missing_cells = 0
        for column in critical_columns:
            if column in preview.columns:
                series = preview[column]
                missing_cells += int((series.isna() | series.astype(str).str.strip().eq("")).sum())
        if not missing_columns and missing_cells == 0:
            critical_status, critical_detail, critical_rec = (
                "pass",
                "Item serial, CTH, description, quantity and amount are populated.",
                "",
            )
        else:
            critical_status = "warning" if missing_cells < max(2, len(preview)) else "fail"
            critical_detail = (
                f"Detected {missing_cells} blank critical value(s)."
                + (" Missing column(s): " + ", ".join(missing_columns) + "." if missing_columns else "")
            )
            critical_rec = "Filter blank cells in the preview and compare those rows with the PDF."
    checks.append(CheckResult("Data quality", "Critical item fields", critical_status, critical_detail, critical_rec, 1.5))

    invalid_numeric = 0
    if not preview.empty:
        for column in ("Quantity", "Amount", "Assessable Value", "Total Customs Duty"):
            if column in preview.columns:
                numeric = pd.to_numeric(preview[column], errors="coerce")
                invalid_numeric += int((numeric.notna() & (numeric < 0)).sum())
        if "Quantity" in preview.columns:
            quantity = pd.to_numeric(preview["Quantity"], errors="coerce")
            invalid_numeric += int((quantity.notna() & (quantity == 0)).sum())
    checks.append(
        CheckResult(
            "Data quality",
            "Numeric integrity",
            "pass" if invalid_numeric == 0 else "warning",
            "No zero-quantity or negative-value anomalies were detected."
            if invalid_numeric == 0
            else f"Detected {invalid_numeric} zero-quantity or negative-value anomaly/anomalies.",
            "Review the affected numeric rows against the source PDF." if invalid_numeric else "",
            1.0,
        )
    )

    conversion_mismatches = 0
    if not preview.empty and {"Amount", "Exchange Rate", "Amount INR"}.issubset(preview.columns):
        for _, row in preview.iterrows():
            amount = row.get("Amount")
            rate = row.get("Exchange Rate")
            amount_inr = row.get("Amount INR")
            if pd.notna(amount) and pd.notna(rate) and pd.notna(amount_inr):
                expected = float(amount) * float(rate)
                tolerance = max(1.0, abs(expected) * 0.0001)
                if not values_close(expected, amount_inr, tolerance):
                    conversion_mismatches += 1
    checks.append(
        CheckResult(
            "Calculation",
            "Amount conversion",
            "pass" if conversion_mismatches == 0 else "warning",
            "No Amount × Exchange Rate mismatch was detected."
            if conversion_mismatches == 0
            else f"Detected {conversion_mismatches} Amount INR mismatch(es).",
            "Compare the foreign amount, exchange rate and INR amount on the affected rows."
            if conversion_mismatches
            else "",
            1.2,
        )
    )

    expected_sheets = {"Item_Wise_Duty", "Summary"}
    has_expected = expected_sheets.issubset(set(result.workbook_sheets))
    checks.append(
        CheckResult(
            "Workbook",
            "Core workbook sheets",
            "pass" if has_expected else "fail",
            "Item_Wise_Duty and Summary sheets are present."
            if has_expected
            else "One or more required workbook sheets are missing.",
            "Regenerate the workbook and inspect the technical log." if not has_expected else "",
            1.5,
        )
    )

    checks.append(
        CheckResult(
            "Workbook",
            "Mapping template",
            "pass" if result.mapping_sheet else "fail",
            f"Created {result.mapping_sheet} with the original dropdown rules."
            if result.mapping_sheet
            else "No Mapping_v sheet was created.",
            "Confirm that the original write_mapping_sheet function completed."
            if not result.mapping_sheet
            else "",
            1.0,
        )
    )
    return checks


def process_uploaded_pdf(
    uploaded_name: str,
    uploaded_bytes: bytes,
    smart_naming: bool,
) -> ExtractionResult:
    source_name = safe_uploaded_name(uploaded_name)
    source_hash = short_hash(uploaded_bytes)
    result = ExtractionResult(
        source_name=source_name,
        source_size=len(uploaded_bytes),
        source_hash=source_hash,
    )

    validation_error = validate_upload(source_name, uploaded_bytes)
    if validation_error:
        result.error = validation_error
        return result
    if EXTRACTOR is None:
        result.error = ENGINE_ERROR or "Extractor engine is unavailable."
        return result

    log_buffer = io.StringIO()
    try:
        with tempfile.TemporaryDirectory(prefix="boe_studio_") as temp_dir:
            work_dir = Path(temp_dir)
            pdf_path = work_dir / source_name
            pdf_path.write_bytes(uploaded_bytes)

            with contextlib.redirect_stdout(log_buffer), contextlib.redirect_stderr(log_buffer):
                (
                    result.page_count,
                    result.pages_with_text,
                    result.table_count,
                    result.pages_with_tables,
                ) = inspect_pdf(pdf_path)

                (
                    result.port_code,
                    result.be_no,
                    result.be_date,
                    result.document_be_id,
                    result.header_item_count,
                ) = EXTRACTOR.extract_header_from_first_page_table(pdf_path)
                result.exchange_rate = EXTRACTOR.extract_exchange_rate(pdf_path)

                invoice_items = EXTRACTOR.extract_invoice_items(
                    pdf_path,
                    result.port_code,
                    result.be_no,
                    result.be_date,
                    result.exchange_rate,
                    result.document_be_id,
                )
                duty_items = EXTRACTOR.extract_duty_items(
                    pdf_path,
                    result.port_code,
                    result.be_no,
                    result.be_date,
                    result.exchange_rate,
                    result.document_be_id,
                )

                combined_rows = combine_original_rows(
                    invoice_items,
                    duty_items,
                    result.port_code,
                    result.be_no,
                    result.be_date,
                    result.exchange_rate,
                    result.document_be_id,
                )

                # The original write_excel function uses the module-level OUTPUT_FOLDER.
                # A lock and temporary folder keep simultaneous uploads isolated while
                # leaving the original file and its functions unchanged.
                with _ENGINE_LOCK:
                    original_output_folder = getattr(EXTRACTOR, "OUTPUT_FOLDER", None)
                    try:
                        EXTRACTOR.OUTPUT_FOLDER = work_dir
                        output_path = EXTRACTOR.write_excel(
                            pdf_file=pdf_path,
                            combined_rows=combined_rows,
                            actual_be_no=result.be_no,
                            be_date=result.be_date,
                            port_code=result.port_code,
                            exchange_rate=result.exchange_rate,
                            document_be_id=result.document_be_id,
                            header_item_count=result.header_item_count,
                        )
                    finally:
                        if original_output_folder is not None:
                            EXTRACTOR.OUTPUT_FOLDER = original_output_folder

                result.output_bytes = Path(output_path).read_bytes()
                result.output_name = output_filename(
                    result.be_date, result.be_no, result.source_name, smart_naming
                )
                (
                    result.preview,
                    result.summary,
                    result.mapping_sheet,
                    result.workbook_sheets,
                ) = workbook_to_frames(result.output_bytes)

                result.extracted_item_count = len(result.preview)
                result.invoice_complete_count = nonempty_count(
                    result.preview, ["Unit Price", "Quantity", "Amount"]
                )
                result.duty_complete_count = nonempty_count(
                    result.preview, ["Assessable Value", "Total Customs Duty"]
                )
                result.complete_join_count = nonempty_count(
                    result.preview,
                    ["Unit Price", "Quantity", "Amount", "Assessable Value", "Total Customs Duty"],
                )
                result.total_amount_foreign = dataframe_sum(result.preview, "Amount")
                result.total_amount_inr = dataframe_sum(result.preview, "Amount INR")
                result.total_customs_duty = dataframe_sum(result.preview, "Total Customs Duty")
                result.total_igst = dataframe_sum(result.preview, "IGST Amount")
                result.total_shipment_value = dataframe_sum(result.preview, "Total Shipment Value")

        result.checks = build_checks(result)
        result.technical_log = log_buffer.getvalue()
        return result

    except Exception as exc:
        log_buffer.write("\n" + traceback.format_exc())
        result.technical_log = log_buffer.getvalue()
        result.error = f"{type(exc).__name__}: {exc}"
        return result


def make_zip(results: Sequence[ExtractionResult]) -> bytes:
    buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        for result in results:
            if result.error or not result.output_bytes:
                continue
            output_name = result.output_name
            stem = Path(output_name).stem
            suffix = Path(output_name).suffix or ".xlsx"
            candidate = output_name
            counter = 2
            while candidate.lower() in used_names:
                candidate = f"{stem}_{counter}{suffix}"
                counter += 1
            used_names.add(candidate.lower())
            archive.writestr(candidate, result.output_bytes)
    return buffer.getvalue()


# -----------------------------------------------------------------------------
# HTML render helpers
# -----------------------------------------------------------------------------
def render_topbar() -> None:
    good = EXTRACTOR is not None
    pill_class = "boe-engine-pill" if good else "boe-engine-pill bad"
    status = "Original engine connected" if good else "Engine file missing"
    st.markdown(
        f"""
        <div class="boe-topbar">
          <div class="boe-brand">
            <div class="boe-brand-mark">BE</div>
            <div>
              <div class="boe-brand-title">{APP_TITLE}</div>
              <div class="boe-brand-sub">Version {APP_VERSION} · presentation layer</div>
            </div>
          </div>
          <div class="{pill_class}"><span class="boe-dot"></span>{esc(status)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_hero() -> None:
    st.markdown(
        """
        <section class="boe-hero">
          <div>
            <span class="boe-kicker">✦ Extraction workspace</span>
            <h1>Turn complex BOE PDFs into <span class="gradient-word">decision-ready Excel.</span></h1>
            <p>Upload one or many Bill of Entry PDFs, run the unchanged extraction engine, review visible quality controls, and download presentation-ready workbooks.</p>
            <div class="boe-hero-tags">
              <span class="boe-hero-tag">Original rules preserved</span>
              <span class="boe-hero-tag">Batch processing</span>
              <span class="boe-hero-tag">Quality scoring</span>
              <span class="boe-hero-tag">Excel + ZIP delivery</span>
            </div>
          </div>
          <div class="boe-visual" aria-hidden="true">
            <div class="boe-ring"></div>
            <div class="boe-doc">
              <div class="boe-doc-top"></div>
              <div class="boe-doc-line w85"></div>
              <div class="boe-doc-line w70"></div>
              <div class="boe-doc-line w55"></div>
              <div class="boe-doc-table">
                <div class="boe-doc-cell"></div><div class="boe-doc-cell"></div><div class="boe-doc-cell"></div>
                <div class="boe-doc-cell"></div><div class="boe-doc-cell"></div><div class="boe-doc-cell"></div>
                <div class="boe-doc-cell"></div><div class="boe-doc-cell"></div><div class="boe-doc-cell"></div>
              </div>
            </div>
            <span class="boe-float-chip one">✓ Header validated</span>
            <span class="boe-float-chip two">↧ Excel generated</span>
          </div>
        </section>
        """,
        unsafe_allow_html=True,
    )


def render_stepper(stage: int) -> None:
    steps = [
        ("Upload", "Select BOE PDFs"),
        ("Generate", "Run extraction"),
        ("Review", "Check quality"),
        ("Download", "Excel or ZIP"),
    ]
    items: List[str] = []
    for index, (title, subtitle) in enumerate(steps, start=1):
        if index < stage:
            css_class = "boe-step done"
            number = "✓"
        elif index == stage:
            css_class = "boe-step active"
            number = str(index)
        else:
            css_class = "boe-step"
            number = str(index)
        items.append(
            f'<div class="{css_class}"><div class="boe-step-no">{number}</div>'
            f'<div><strong>{title}</strong><span>{subtitle}</span></div></div>'
        )
    st.markdown('<div class="boe-stepper">' + "".join(items) + "</div>", unsafe_allow_html=True)


def render_feature_cards() -> None:
    cards = [
        ("⌁", "Unchanged extraction engine", "The original header, invoice, duty, calculation, workbook and mapping functions remain in their own file."),
        ("◈", "Visible confidence controls", "Text layer, tables, header fields, item counts, joins, calculations and workbook sheets are checked after generation."),
        ("⇩", "Production-friendly delivery", "Process multiple PDFs in isolated folders, preview extracted data and download individual Excel files or one ZIP."),
    ]
    body = []
    for icon, title, note in cards:
        body.append(
            f'<div class="boe-feature"><div class="boe-feature-icon">{icon}</div>'
            f'<h3>{esc(title)}</h3><p>{esc(note)}</p></div>'
        )
    st.markdown('<div class="boe-feature-grid">' + "".join(body) + "</div>", unsafe_allow_html=True)


def render_section_header(title: str, subtitle: str, pill: str = "") -> None:
    pill_html = f'<span class="boe-mini-pill">{esc(pill)}</span>' if pill else ""
    st.markdown(
        f"""
        <div class="boe-section-head">
          <div><div class="boe-section-title">{esc(title)}</div><div class="boe-section-sub">{esc(subtitle)}</div></div>
          {pill_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_file_cards(uploaded_files: Sequence[Any]) -> None:
    cards: List[str] = []
    for uploaded in uploaded_files:
        data = uploaded.getvalue()
        cards.append(
            f"""
            <div class="boe-file-card">
              <div class="boe-file-icon">PDF</div>
              <div>
                <div class="boe-file-name" title="{esc(uploaded.name)}">{esc(uploaded.name)}</div>
                <div class="boe-file-meta">{human_size(len(data))} · SHA {short_hash(data)[:10].upper()}</div>
              </div>
              <span class="boe-file-ready">Ready</span>
            </div>
            """
        )
    st.markdown('<div class="boe-file-list">' + "".join(cards) + "</div>", unsafe_allow_html=True)


def render_metric_grid(metrics: Sequence[Tuple[str, Any, str]]) -> None:
    cards = []
    for label, value, note in metrics:
        cards.append(
            f'<div class="boe-metric"><div class="boe-metric-label">{esc(label)}</div>'
            f'<div class="boe-metric-value" title="{esc(value)}">{esc(value)}</div>'
            f'<div class="boe-metric-note">{esc(note)}</div></div>'
        )
    st.markdown('<div class="boe-metric-grid">' + "".join(cards) + "</div>", unsafe_allow_html=True)


def grade_class(result: ExtractionResult) -> str:
    if result.error or result.quality_score < 55:
        return "boe-grade bad"
    if result.quality_score < 75:
        return "boe-grade warn"
    return "boe-grade good"


def render_result_header(result: ExtractionResult) -> None:
    st.markdown(
        f"""
        <div class="boe-result-shell">
          <div class="boe-result-head">
            <div class="boe-score" style="--score:{result.quality_score}"><span>{result.quality_score}%</span></div>
            <div>
              <div class="boe-result-name" title="{esc(result.source_name)}">{esc(result.source_name)}</div>
              <div class="boe-result-meta">{human_size(result.source_size)} · {result.page_count} page(s) · {result.extracted_item_count} item(s) · SHA {result.source_hash[:10].upper()}</div>
            </div>
            <span class="{grade_class(result)}">{esc(result.grade)}</span>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_validation(checks: Sequence[CheckResult]) -> None:
    icons = {"pass": "✓", "warning": "!", "fail": "×"}
    cards = []
    for check in checks:
        recommendation = (
            f'<div class="boe-check-rec">Next check: {esc(check.recommendation)}</div>'
            if check.recommendation
            else ""
        )
        cards.append(
            f"""
            <div class="boe-check">
              <div class="boe-check-icon {check.status}">{icons.get(check.status, '?')}</div>
              <div>
                <div><span class="boe-check-title">{esc(check.label)}</span><span class="boe-check-cat">{esc(check.category)}</span></div>
                <div class="boe-check-detail">{esc(check.detail)}</div>
                {recommendation}
              </div>
            </div>
            """
        )
    st.markdown("".join(cards), unsafe_allow_html=True)


def render_engine_error() -> None:
    inspected = ", ".join(path.name for path in INSPECTED_ENGINE_FILES) or "No other Python files"
    st.markdown(
        f"""
        <div class="boe-error">
          <h3>Extractor engine is not connected</h3>
          <p>{esc(ENGINE_ERROR)}</p>
          <p>Place <strong>Extract_BoE_2026.py</strong> in the same GitHub folder as <strong>{esc(Path(__file__).name)}</strong>.</p>
          <p>Python files inspected: {esc(inspected)}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


# -----------------------------------------------------------------------------
# Sidebar and state
# -----------------------------------------------------------------------------
if "boe_results" not in st.session_state:
    st.session_state.boe_results = []
if "boe_batch_hash" not in st.session_state:
    st.session_state.boe_batch_hash = ""

with st.sidebar:
    st.markdown(
        f'<div class="boe-side-brand"><strong>{APP_TITLE}</strong><span>Advanced Streamlit presentation · v{APP_VERSION}</span></div>',
        unsafe_allow_html=True,
    )
    engine_status_class = "boe-side-status" if EXTRACTOR is not None else "boe-side-status bad"
    engine_status_text = (
        f"Connected: {EXTRACTOR_PATH.name}" if EXTRACTOR_PATH is not None and EXTRACTOR is not None else "Extractor not connected"
    )
    st.markdown(
        f'<div class="{engine_status_class}"><span class="boe-dot"></span>{esc(engine_status_text)}</div>',
        unsafe_allow_html=True,
    )

    st.markdown("### Processing preferences")
    smart_naming = st.toggle(
        "Smart Excel filenames",
        value=True,
        help="Uses the BE date and BE number when available. The workbook structure remains unchanged.",
    )
    preview_rows = st.select_slider(
        "Default preview rows",
        options=[25, 50, 100, 250, 500],
        value=100,
    )
    show_logs = st.toggle("Show technical log tab", value=False)

    st.markdown("### Safety controls")
    st.caption(f"Maximum {MAX_FILES_PER_BATCH} PDFs per batch")
    st.caption(f"Maximum {MAX_FILE_SIZE_MB} MB per PDF")
    st.caption("PDF signature validation enabled")
    st.caption("Each PDF uses an isolated temporary folder")

    st.markdown(
        '<div class="boe-side-note">Best results come from searchable ICEGATE PDFs with selectable text. Image-only scans require OCR before the unchanged extractor can read them.</div>',
        unsafe_allow_html=True,
    )


# -----------------------------------------------------------------------------
# Main interface
# -----------------------------------------------------------------------------
render_topbar()
render_hero()
render_feature_cards()

uploaded_files = st.file_uploader(
    "Upload one or more Bill of Entry PDF files",
    type=["pdf"],
    accept_multiple_files=True,
    help="Every PDF generates a separate Excel workbook using the original engine.",
    label_visibility="collapsed",
)

has_uploads = bool(uploaded_files)
current_batch_hash = batch_fingerprint(uploaded_files) if uploaded_files else ""
has_current_results = bool(st.session_state.boe_results) and (
    st.session_state.boe_batch_hash == current_batch_hash
)
stage = 3 if has_current_results else 2 if has_uploads else 1
render_stepper(stage)

with st.container(border=True):
    render_section_header(
        "Upload workspace",
        "Select searchable BOE PDFs. Nothing is processed until Generate Excel is pressed.",
        "PDF → XLSX",
    )

    if uploaded_files:
        if len(uploaded_files) > MAX_FILES_PER_BATCH:
            st.error(
                f"You selected {len(uploaded_files)} files. The batch limit is {MAX_FILES_PER_BATCH}."
            )
        render_file_cards(uploaded_files[:MAX_FILES_PER_BATCH])

        total_size = sum(len(uploaded.getvalue()) for uploaded in uploaded_files)
        render_metric_grid(
            [
                ("Files selected", len(uploaded_files), "Current batch"),
                ("Combined size", human_size(total_size), "Before processing"),
                ("Output", "Excel .xlsx", "One workbook per PDF"),
                ("Engine", "Connected" if EXTRACTOR else "Missing", "Original extraction rules"),
                ("Naming", "Smart" if smart_naming else "BOE.xlsx", "Download filename mode"),
            ]
        )
    else:
        st.markdown(
            """
            <div class="boe-empty">
              <div class="boe-empty-icon">⇧</div>
              <strong>Drop your BOE PDFs above</strong><br>
              <span>Files remain unprocessed until you press Generate Excel.</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

if EXTRACTOR is None:
    render_engine_error()

button_left, button_right, button_space = st.columns([1.8, 1.1, 4.1])
with button_left:
    generate_clicked = st.button(
        "✦ Generate Excel workbooks",
        type="primary",
        use_container_width=True,
        disabled=(
            not uploaded_files
            or EXTRACTOR is None
            or len(uploaded_files) > MAX_FILES_PER_BATCH
        ),
    )
with button_right:
    clear_clicked = st.button(
        "Clear results",
        use_container_width=True,
        disabled=not bool(st.session_state.boe_results),
    )

if clear_clicked:
    st.session_state.boe_results = []
    st.session_state.boe_batch_hash = ""
    st.rerun()

if generate_clicked and uploaded_files:
    results: List[ExtractionResult] = []
    progress = st.progress(0, text="Preparing extraction workspace…")
    with st.status("BOE extraction in progress", expanded=True) as status:
        for index, uploaded in enumerate(uploaded_files, start=1):
            file_bytes = uploaded.getvalue()
            status.write(f"{index}/{len(uploaded_files)} · Validating {uploaded.name}")
            validation_error = validate_upload(uploaded.name, file_bytes)
            if validation_error:
                result = ExtractionResult(
                    source_name=safe_uploaded_name(uploaded.name),
                    source_size=len(file_bytes),
                    source_hash=short_hash(file_bytes),
                    error=validation_error,
                )
            else:
                status.write(f"{index}/{len(uploaded_files)} · Extracting header, items and duties")
                result = process_uploaded_pdf(uploaded.name, file_bytes, smart_naming)
            results.append(result)
            progress.progress(
                index / len(uploaded_files),
                text=f"Processed {index} of {len(uploaded_files)} file(s)",
            )
        failed = sum(result.error is not None for result in results)
        if failed:
            status.update(
                label=f"Completed with {failed} file error(s)",
                state="error" if failed == len(results) else "complete",
                expanded=True,
            )
        else:
            status.update(label="All workbooks generated", state="complete", expanded=False)

    st.session_state.boe_results = results
    st.session_state.boe_batch_hash = current_batch_hash
    st.toast(
        f"Generated {len(results) - sum(r.error is not None for r in results)} workbook(s).",
        icon="✅",
    )

results: List[ExtractionResult] = st.session_state.boe_results
if results and st.session_state.boe_batch_hash != current_batch_hash:
    st.warning("The selected upload batch has changed. Press Generate Excel to refresh the results.")

if results and st.session_state.boe_batch_hash == current_batch_hash:
    successful = [result for result in results if not result.error and result.output_bytes]
    failed = [result for result in results if result.error]
    total_items = sum(result.extracted_item_count for result in successful)
    average_quality = (
        round(sum(result.quality_score for result in successful) / len(successful))
        if successful
        else 0
    )

    with st.container(border=True):
        render_section_header(
            "Batch command centre",
            "A consolidated view of generation status and extraction confidence.",
            "Live results",
        )
        render_metric_grid(
            [
                ("Successful", len(successful), "Generated workbooks"),
                ("Failed", len(failed), "Files requiring attention"),
                ("Total items", total_items, "Across successful PDFs"),
                ("Average quality", f"{average_quality}%", "Weighted validation score"),
                ("Total value", money(sum(r.total_shipment_value for r in successful)), "Shipment value, excluding IGST per old rule"),
            ]
        )

        if len(successful) > 1:
            zip_bytes = make_zip(successful)
            st.download_button(
                "⇩ Download all Excel workbooks as ZIP",
                data=zip_bytes,
                file_name="BOE_Excel_Workbooks.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )

    for result_index, result in enumerate(results):
        if result.error:
            st.markdown(
                f"""
                <div class="boe-error" style="margin-top:1rem">
                  <h3>{esc(result.source_name)}</h3>
                  <p>{esc(result.error)}</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if result.technical_log and show_logs:
                with st.expander("Technical details"):
                    st.code(result.technical_log, language="text")
            continue

        render_result_header(result)
        tab_names = ["Executive summary", "Item explorer", "Validation", "Download"]
        if show_logs:
            tab_names.append("Technical log")
        tabs = st.tabs(tab_names)

        with tabs[0]:
            render_metric_grid(
                [
                    ("BE number", metric_value(result.be_no), "Bill of Entry"),
                    ("Port code", metric_value(result.port_code), "Customs location"),
                    ("BE date", metric_value(result.be_date), "Document date"),
                    ("Exchange rate", f"{result.exchange_rate:,.4f}" if result.exchange_rate is not None else "—", "Extracted rate"),
                    ("Items", result.extracted_item_count, f"Header count: {metric_value(result.header_item_count)}"),
                ]
            )
            st.write("")
            render_metric_grid(
                [
                    ("Foreign amount", f"{result.total_amount_foreign:,.2f}", "Invoice total"),
                    ("Amount INR", money(result.total_amount_inr), "Converted invoice amount"),
                    ("Customs duty", money(result.total_customs_duty), "Extracted duty total"),
                    ("IGST", money(result.total_igst), "Extracted IGST total"),
                    ("Shipment value", money(result.total_shipment_value), "Old rule: Amount INR + BCD + SWS"),
                ]
            )

            st.markdown("#### Extraction coverage")
            if result.extracted_item_count:
                coverage = pd.DataFrame(
                    {
                        "Coverage": ["Invoice fields", "Duty fields", "Complete invoice-duty join"],
                        "Complete items": [
                            result.invoice_complete_count,
                            result.duty_complete_count,
                            result.complete_join_count,
                        ],
                        "Total items": [result.extracted_item_count] * 3,
                    }
                )
                coverage["Coverage %"] = (
                    coverage["Complete items"] / coverage["Total items"] * 100
                ).round(1)
                st.dataframe(coverage, hide_index=True, use_container_width=True)
            else:
                st.info("No extracted items are available for coverage analysis.")

            if not result.summary.empty:
                with st.expander("Generated Summary sheet values"):
                    st.dataframe(result.summary, hide_index=True, use_container_width=True)

        with tabs[1]:
            if result.preview.empty:
                st.warning("The generated workbook contains no extracted item rows.")
            else:
                control_a, control_b, control_c = st.columns([1.5, 2.4, 1.1])
                with control_a:
                    search_text = st.text_input(
                        "Search items",
                        placeholder="CTH, description, item number…",
                        key=f"search_{result.source_hash}",
                    )
                default_columns = [
                    column
                    for column in [
                        "Item SNo",
                        "CTH",
                        "Description",
                        "Quantity",
                        "UQC",
                        "Amount",
                        "Amount INR",
                        "Total Customs Duty",
                        "IGST Amount",
                        "Total Shipment Value",
                        "Per Piece Cost",
                    ]
                    if column in result.preview.columns
                ]
                with control_b:
                    selected_columns = st.multiselect(
                        "Visible columns",
                        options=list(result.preview.columns),
                        default=default_columns,
                        key=f"columns_{result.source_hash}",
                    )
                with control_c:
                    row_limit = st.selectbox(
                        "Rows",
                        options=[25, 50, 100, 250, 500],
                        index=[25, 50, 100, 250, 500].index(preview_rows),
                        key=f"rows_{result.source_hash}",
                    )

                filtered = result.preview.copy()
                if search_text.strip():
                    query = search_text.strip()
                    searchable = filtered.astype(str).apply(
                        lambda series: series.str.contains(query, case=False, na=False, regex=False)
                    )
                    filtered = filtered[searchable.any(axis=1)]
                columns_to_show = selected_columns or list(filtered.columns)
                st.caption(
                    f"Showing {min(len(filtered), row_limit):,} of {len(filtered):,} matching row(s)."
                )
                st.dataframe(
                    filtered.loc[:, columns_to_show].head(row_limit),
                    use_container_width=True,
                    height=520,
                    hide_index=True,
                )

        with tabs[2]:
            render_metric_grid(
                [
                    ("Passed", result.pass_count, "Validation checks"),
                    ("Needs review", result.warning_count, "Warnings"),
                    ("Failed", result.fail_count, "Critical checks"),
                    ("Quality", f"{result.quality_score}%", result.grade),
                    ("Mapping", result.mapping_sheet or "Missing", "Generated sheet"),
                ]
            )
            st.write("")
            render_validation(result.checks)

        with tabs[3]:
            st.success("Workbook generated with the original sheet-writing and mapping functions.")
            st.download_button(
                "⇩ Download generated Excel workbook",
                data=result.output_bytes,
                file_name=result.output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key=f"download_{result.source_hash}_{result_index}",
            )
            st.code("\n".join(result.workbook_sheets), language=None)
            st.caption(
                "Excel formulas remain formulas in the downloaded workbook and calculate when opened in Excel."
            )

        if show_logs:
            with tabs[4]:
                st.code(result.technical_log or "No technical messages were emitted.", language="text")

st.caption(
    "BOE Intelligence Studio is a presentation and validation layer. It does not silently replace or modify the extraction conditions in Extract_BoE_2026.py."
)
