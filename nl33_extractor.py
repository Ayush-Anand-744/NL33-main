from __future__ import annotations
import logging as _log
_log.getLogger("streamlit").setLevel(_log.CRITICAL)
import streamlit as st
_log.getLogger("streamlit").setLevel(_log.WARNING)
import pandas as pd
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import io
import os
import re
import glob
import csv
import json
import argparse
import sys
from datetime import datetime
from pathlib import Path

# ── NEW: CONSOLIDATED HANDLING ────────────────────────────────────────────────
import yaml

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

try:
    from pypdf import PdfReader, PdfWriter
    _PYPDF_AVAILABLE = True
except ImportError:
    try:
        import pypdf as _pypdf_mod
        _PYPDF_AVAILABLE = True
    except ImportError:
        _PYPDF_AVAILABLE = False
# ── END NEW ───────────────────────────────────────────────────────────────────

# ══════════════════════════════════════════════════════════════════
#  CONFIGURATION
# ══════════════════════════════════════════════════════════════════

PDF_INPUT_FOLDER        = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-33"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

# ── NEW: CONFIG LOADER ────────────────────────────────────────────────────────
def _load_config(config_path: str | None = None) -> dict:
    """
    Load pipeline settings from extraction_config.yaml.
    Falls back to the hardcoded constants above if the file is missing.
    """
    if config_path is None:
        config_path = os.path.join(_SCRIPT_DIR, "extraction_config.yaml")

    defaults = {
        "base_path":                      PDF_INPUT_FOLDER,
        "output_folder":                  AUTO_SAVE_OUTPUT_FOLDER,
        "quarter":                        "Q3",
        "quarter_info":                   "Upto the Quarter",
        "year":                           2025,
        "year_info":                      "Current Year",
        "consolidated_mode":              "dynamic",
        "consolidated_filename_patterns": ["Consolidated"],
        "nl33_keywords": [
            "NL-33", "NL33",
            "REINSURANCE CEDED",
            "DETAILS OF REINSURANCE",
            "PROPORTIONAL",
            "FACULTATIVE",
            "OUTSIDE INDIA",
            "WITHIN INDIA",
            "GIC RE",
        ],
        "nl33_keyword_min_matches": 3,
        "nl33_page_overrides":      {},
        "processed_log_path":       None,   # resolved at runtime if None
    }
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            user_cfg = yaml.safe_load(f) or {}
        defaults.update({k: v for k, v in user_cfg.items() if v is not None})
    except FileNotFoundError:
        pass  # silently use defaults when no config file is present
    except Exception as e:
        print(f"⚠️ Could not parse extraction_config.yaml: {e}. Using built-in defaults.",
              file=sys.stderr)
    return defaults
# ── END NEW ───────────────────────────────────────────────────────────────────


# ══════════════════════════════════════════════════════════════════
#  COMPANY METADATA
# ══════════════════════════════════════════════════════════════════

COMPANY_MAP = {
    "bajaj":           ("BGIL",             "00-BGIL",              "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "bgil":            ("BGIL",             "00-BGIL",              "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "icici":           ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "lombard":         ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "icicilombard":    ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata":            ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tataaig":         ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata aig":        ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc":            ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfcergo":        ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc ergo":       ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "digit":           ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "godigit":         ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "go digit":        ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi":             ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbigeneral":      ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi general":     ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "star":            ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "starhealth":      ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "star health":     ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "generali":        ("GeneraliCentral",   "07-GeneraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "generalicantal":  ("GeneraliCentral",   "07-GeneraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "newindia":        ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "new india":       ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "niac":            ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "oriental":        ("ORIENTAL",          "09-ORIENTAL",          "Public Sector Insurers",   "Others",                "GI Company"),
    "indusind":        ("INDUSIND",          "10-INDUSIND",          "Private Sector Insurers",  "Others",                "GI Company"),
    "induslnd":        ("INDUSIND",          "10-INDUSIND",          "Private Sector Insurers",  "Others",                "GI Company"),
    "nic":             ("NIC",               "11-NIC",               "Public Sector Insurers",   "Others",                "GI Company"),
    "national":        ("NIC",               "11-NIC",               "Public Sector Insurers",   "Others",                "GI Company"),
    "unitedindia":     ("UNITEDINDIA",       "12-UNITEDINDIA",       "Public Sector Insurers",   "Others",                "GI Company"),
    "united india":    ("UNITEDINDIA",       "12-UNITEDINDIA",       "Public Sector Insurers",   "Others",                "GI Company"),
    "care":            ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "carehealth":      ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "care health":     ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "chola":           ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "cholams":         ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "cholamandalam":   ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "nivabupa":        ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "niva":            ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "niva bupa":       ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "iffco":           ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "iffcotokio":      ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "iffco tokio":     ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "aditya":          ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "adityabirla":     ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "aditya birla":    ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "universal":       ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "universalsompo":  ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "universal sompo": ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "royal":           ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "royalsundaram":   ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "royal sundaram":  ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "magma":           ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "magmahdi":        ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "magma hdi":       ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "liberty":         ("LIBERTY",           "21-LIBERTY",           "Private Sector Insurers",  "Others",                "GI Company"),
    "manipal":         ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "manipalcigna":    ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "manipal cigna":   ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "kotak":           ("KOTAK",             "23-KOTAK",             "Private Sector Insurers",  "Others",                "GI Company"),
    "zuno":            ("ZUNO",              "24-ZUNO",              "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja":          ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "rahejaqbe":       ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja qbe":      ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "aic":             ("AIC",               "26-AIC",               "Specialized Insurers",     "Others",                "Others"),
    "kshema":          ("KSHEMA",            "27-KSHEMA",            "Private Sector Insurers",  "Others",                "GI Company"),
    "shriram":         ("SHRIRAM",           "28-SHRIRAM",           "Private Sector Insurers",  "Others",                "GI Company"),
    "acko":            ("ACKO",              "29-ACKO",              "Private Sector Insurers",  "Others",                "GI Company"),
    "ecgc":            ("ECGC",              "30-ECGC",              "Specialized Insurers",     "Others",                "Others"),
    "navi":            ("NAVI",              "31-NAVI",              "Private Sector Insurers",  "Others",                "GI Company"),
    "future":          ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "futuregenerali":  ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "future generali": ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "reliance":        ("RELIANCE",          "33-RELIANCE",          "Private Sector Insurers",  "Others",                "GI Company"),
    "galaxy":          ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "galaxy health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "galaxy_health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "narayana":        ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
    "narayana health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
    "narayana_health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
}

COMPANY_DISPLAY_NAMES = [
    "Bajaj (BGIL)", "ICICI Lombard", "TATA AIG", "HDFC ERGO", "GO DIGIT",
    "SBI General", "Star Health", "Generali Central", "New India Assurance",
    "Oriental Insurance", "IndusInd", "NIC (National Insurance)", "United India",
    "Care Health", "Chola MS", "Niva Bupa", "IFFCO Tokio", "Aditya Birla Health",
    "Universal Sompo", "Royal Sundaram", "Magma HDI", "Liberty General",
    "Manipal Cigna", "Kotak General", "Zuno", "Raheja QBE", "AIC",
    "Kshema", "Shriram General", "Acko", "ECGC", "NAVI",
    "Future Generali", "Reliance General", "Galaxy Health", "Narayana Health",
]

DISPLAY_TO_KEY = {
    "Bajaj (BGIL)":            "bajaj",       "ICICI Lombard":           "icici",
    "TATA AIG":                "tata",        "HDFC ERGO":               "hdfc",
    "GO DIGIT":                "digit",       "SBI General":             "sbi",
    "Star Health":             "star",        "Generali Central":        "generali",
    "New India Assurance":     "newindia",    "Oriental Insurance":      "oriental",
    "IndusInd":                "indusind",    "NIC (National Insurance)": "nic",
    "United India":            "unitedindia", "Care Health":             "care",
    "Chola MS":                "chola",       "Niva Bupa":               "nivabupa",
    "IFFCO Tokio":             "iffco",       "Aditya Birla Health":     "aditya",
    "Universal Sompo":         "universal",   "Royal Sundaram":          "royal",
    "Magma HDI":               "magma",       "Liberty General":         "liberty",
    "Manipal Cigna":           "manipal",     "Kotak General":           "kotak",
    "Zuno":                    "zuno",        "Raheja QBE":              "raheja",
    "AIC":                     "aic",         "Kshema":                  "kshema",
    "Shriram General":         "shriram",     "Acko":                    "acko",
    "ECGC":                    "ecgc",        "NAVI":                    "navi",
    "Future Generali":         "future",      "Reliance General":        "reliance",
    "Galaxy Health":           "galaxy",      "Narayana Health":         "narayana",
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz": "bajaj",  "bajaj": "bajaj",      "bgil": "bgil", "bajajgeneral": "bgil",
    "icici lombard": "icici",  "tata aig": "tata",    "hdfc ergo": "hdfc",
    "go digit": "digit",       "godigit": "digit",    "sbi general": "sbi",
    "star health": "star",     "future generali": "future",
    "generali": "generali",    "new india": "newindia",
    "oriental": "oriental",    "indusind": "indusind",
    "national insurance": "nic", "united india": "unitedindia",
    "care health": "care",     "cholamandalam": "chola",
    "chola ms": "chola",       "niva bupa": "nivabupa",
    "iffco tokio": "iffco",    "aditya birla": "aditya",
    "universal sompo": "universal", "royal sundaram": "royal",
    "magma hdi": "magma",      "liberty": "liberty",
    "manipal cigna": "manipal","kotak": "kotak",
    "zuno": "zuno",            "raheja qbe": "raheja",
    "kshema": "kshema",        "shriram": "shriram",
    "acko": "acko",            "ecgc": "ecgc",
    "navi": "navi",            "reliance": "reliance",
    "galaxy": "galaxy",        "galaxy health": "galaxy",
    "narayana": "narayana",    "narayana health": "narayana",
    "agricultural insurance company": "aic",
}

_ALIASES: dict[str, str] = {
    "lombard": "icici", "icicilombard": "icici", "icici lombard": "icici",
    "tataaig": "tata",  "tata aig": "tata",
    "hdfcergo": "hdfc", "hdfc ergo": "hdfc",
    "sbigeneral": "sbi","sbi general": "sbi",
    "adityabirla": "aditya", "aditya birla": "aditya",
    "manipalcigna": "manipal", "manipal cigna": "manipal",
    "niac": "newindia", "new india": "newindia",
    "national": "nic",  "united india": "unitedindia",
    "carehealth": "care", "care health": "care",
    "cholams": "chola", "cholamandalam": "chola", "chola ms": "chola",
    "niva bupa": "nivabupa",
    "iffcotokio": "iffco", "iffco tokio": "iffco",
    "universalsompo": "universal", "universal sompo": "universal",
    "royalsundaram": "royal", "royal sundaram": "royal",
    "magmahdi": "magma", "magma hdi": "magma",
    "rahejaqbe": "raheja", "raheja qbe": "raheja",
    "induslnd": "indusind", "go digit": "digit", "godigit": "digit",
    "generalicantal": "generali",
    "futuregenerali": "future", "future generali": "future",
    "bajaj allianz": "bajaj", "bajaj": "bajaj", "bgil": "bgil", "bajajgeneral": "bgil",
    "galaxy health": "galaxy", "galaxy_health": "galaxy",
    "narayana health": "narayana", "narayana_health": "narayana",
    "aicof": "aic",
    "galaxyhealth": "galaxy",
    "indusindgeneral": "indusind",
    "libertygeneral": "liberty",
    "magmageneral": "magma",
    "magmahdigeneral": "magma",
    "narayanahealth": "narayana",
    "navigeneral": "navi",
    "shriramgeneral": "shriram",
    "nationalinsurance": "nic",
    "nationalins": "nic",
    "orientalinsurance": "oriental",
    "zurichkotak": "kotak",
    "kotakgeneral": "kotak",
}


def _canonical_company_key(key: str | None) -> str | None:
    if not key:
        return None

    k = str(key).strip().lower()
    if not k:
        return None

    k = _ALIASES.get(k, k)
    canonical_values = set(DISPLAY_TO_KEY.values())
    if k in canonical_values:
        return k

    if k in COMPANY_MAP:
        code = COMPANY_MAP[k][1]
        for cand in canonical_values:
            if cand in COMPANY_MAP and COMPANY_MAP[cand][1] == code:
                return cand

    return k

# ══════════════════════════════════════════════════════════════════
#  NL-33 OUTPUT DATA MODEL
# ══════════════════════════════════════════════════════════════════

NUM_ROW_TYPES = 5

ROW_TYPE_DEFS: list[tuple[int, str, str]] = [
    (0, "01-NUMBER OF REINSURERS",
        "NUMBER OF REINSURERS"),
    (1, "02-PROPORTIONAL",
        "PREMIUM CEDED TO REINSURERS"),
    (2, "03-NON PROPORTIONAL",
        "PREMIUM CEDED TO REINSURERS"),
    (3, "04-FACULTATIVE",
        "PREMIUM CEDED TO REINSURERS"),
    (4, "05-PREMIUM CEDED TO INSURERS / TOTAL REINSURANCE PREMIUM CEDED (%)",
        "PREMIUM CEDED TO INSURERS / TOTAL REINSURANCE PREMIUM CEDED (%)"),
]

DATA_COL_DEFS: dict[str, tuple] = {
    # ── OUTSIDE INDIA (cols M–U = 13–21) ──────────────────────────────────────
    "AAA_and_above":            (13, "OUTSIDE INDIA", "No. of Reinsurers with rating of AAA and above"),
    "AA_less_AAA":              (14, "OUTSIDE INDIA", "No. of Reinsurers with rating AA but less than AAA"),
    "A_less_AA":                (15, "OUTSIDE INDIA", "No. of Reinsurers with rating A but less than AA"),
    "BBB_less_A":               (16, "OUTSIDE INDIA", "No. of Reinsurers with rating BBB but less than A"),
    "Less_than_BBB":            (17, "OUTSIDE INDIA", "No. of Reinsurers with rating less than BBB"),
    "Ceded_to_Indian_Cos":      (18, "OUTSIDE INDIA", "Ceded to Indian Companies"),
    "GIC_Re_Subsidiary":        (19, "OUTSIDE INDIA", "No. of Reinsurers with rating -GIC Re/Subsidiary"),
    "Govt_Owned":               (20, "OUTSIDE INDIA", "Govt. Owned"),
    "Total_Outside_A":          (21, "OUTSIDE INDIA", "TOTAL (A)"),
    # ── WITHIN INDIA (cols V–AF = 22–32) ──────────────────────────────────────
    "Indian_Insurance_Cos":     (22, "WITHIN INDIA",  "Indian Insurance Companies"),
    "FRBs":                     (23, "WITHIN INDIA",  "FRBs"),
    "GIC_Re":                   (24, "WITHIN INDIA",  "GIC Re"),
    "Regional_Pool":            (25, "WITHIN INDIA",  "Regional Pool"),
    "Other_Specified":          (26, "WITHIN INDIA",  "Other (to be Specified)"),
    "Indian_Market_Terror_Pool":(27, "WITHIN INDIA",  "Other (to be Specified)"),
    "Indian_Reinsurer":         (28, "WITHIN INDIA",  "Other (to be Specified)"),
    "Valueattics":              (29, "WITHIN INDIA",  "Valueattics Reinsurance Ltd"),
    "IIO":                      (30, "WITHIN INDIA",  "IIO"),
    "Indian_Reinsurance_Co":    (31, "WITHIN INDIA",  "Indian Reinsurance Company"),
    "Total_Within_B":           (32, "WITHIN INDIA",  "Total (B)"),
    # ── GRAND TOTAL (col AG = 33) ──────────────────────────────────────────────
    "Grand_Total_C":            (33, "Grand Total (C)= (A)+(B)", None),
}
DATA_COLUMNS: list[str] = list(DATA_COL_DEFS.keys())

DATA_COL_ROW3: dict[str, str] = {
    "Indian_Market_Terror_Pool": "Indian Market Terror Pool",
    "Indian_Reinsurer":          "Indian Reinsurer",
}

META_HEADERS = [
    "CHANNELS", "Channels_Group", "Company_Name", "Company",
    "NL", "Quarter", "Quarter_info", "Year", "Year_Info",
    "Sector", "Industry Competitors", "GI Company",
]

# ══════════════════════════════════════════════════════════════════
#  LOW-LEVEL UTILITIES
# ══════════════════════════════════════════════════════════════════

def _norm(text) -> str:
    """Normalise text: lowercase, collapse whitespace/punctuation to spaces."""
    t = re.sub(r"[^a-z0-9]", " ", str(text).lower())
    return re.sub(r"\s+", " ", t).strip()


def _blank(val) -> bool:
    return val is None or str(val).strip() == ""


def _clean_num(val) -> float | None:
    """
    Convert a cell value to float.
    Handles PDF rendering artifacts such as spaced numbers ("2 8,448" → 28448)
    and bracketed negatives ("(1)" → -1).
    """
    if val is None:
        return None
    s = str(val).strip()

    # ── Fix spaced numbers (PDF kerning artifact) ─────────────────
    # "2 8,448"  → "28,448"   |  "9 58"  → "958"  |  "2 ,159" → "2,159"
    s = re.sub(r"(\d)\s+(\d)", r"\1\2", s)   # digit-space-digit
    s = re.sub(r"(\d)\s+,",    r"\1,",   s)  # digit-space-comma
    s = re.sub(r",\s+(\d)",    r",\1",   s)  # comma-space-digit

    s = s.replace(",", "").replace("\u2013", "-").replace("\u2014", "-")

    # Strip trailing space+dash — handles AIC-style merged cells where a numeric
    # value and a sub-column separator share one cell: "69,279.41 -" → "69279.41"
    # Also handles "352.37 -" after digit-merging.  A trailing dash is NEVER a
    # sign indicator; negative values use leading "-" or parentheses "(value)".
    s = re.sub(r"\s+-\s*$", "", s).strip()

    if s.strip() in ("", "-", "--", "N/A", "NA", "nil", "NIL", "na"):
        return None

    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]

    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in (".", "-"):
        return None
    try:
        v = float(s)
        return -v if neg else v
    except ValueError:
        return None


def _is_notes_row(row: list) -> bool:
    """Return True if this row looks like a footnote/note, not a data row."""
    non_blank = [str(c).strip() for c in row if not _blank(c)]
    if not non_blank:
        return False
    first = non_blank[0].lower()
    return (first.startswith("note") or first.startswith("*")) and len(non_blank) <= 3


def _is_section_header(label_norm: str) -> bool:
    """Return True if this label is a section header, not a data row."""
    return any(x in label_norm for x in [
        "outside india", "within india", "with in india",
        "reinsurance retrocession", "periodic disclosures",
        "form nl", "name of insurer", "registration no",
        "statement as on",
    ])


def _is_total_row(label_norm: str) -> bool:
    """Return True if this is a total / subtotal row."""
    return any(x in label_norm for x in [
        "total a", "total (a)", "sub total a",
        "total b", "total (b)", "sub total b",
        "grand total", "total c", "total (c)",
    ])


# ══════════════════════════════════════════════════════════════════
#  OUTSIDE INDIA ROW LABEL CLASSIFIER
#
#  Maps rating-band labels to DATA_COL keys.
# ══════════════════════════════════════════════════════════════════

def _classify_outside_india(label_norm: str) -> str | None:
    """Classify an Outside India row label to a DATA_COL key."""
    n = label_norm
    # AAA and above
    if ("aaa" in n and "above" in n) or n == "aaa":
        return "AAA_and_above"
    # AA but less than AAA
    if "aa" in n and ("less than aaa" in n or "but less than aaa" in n or (
            "aaa" in n and "less" in n)):
        return "AA_less_AAA"
    # A but less than AA  (must not have triple-A)
    if re.search(r'\ba\b', n) and "aa" not in n.replace("a but less than aa", "") and (
            "less than aa" in n or "but less than aa" in n):
        return "A_less_AA"
    # ── Less than BBB MUST come BEFORE BBB_less_A ─────────────────────────────
    # "less than bbb" contains both "bbb" AND "less", so it would be caught by
    # the BBB_less_A check below if we don't handle it first.
    if ("less than bbb" in n or "below bbb" in n or "below investment" in n or
            (n.startswith("less than") and "bbb" in n)):
        return "Less_than_BBB"
    # BBB but less than A  (now safely after Less_than_BBB)
    if "bbb" in n and "less" in n:
        return "BBB_less_A"
    # Ceded to Indian Companies (new Outside India summary row — United India style)
    if ("ceded to indian" in n or
            ("ceded" in n and "indian" in n and "compan" in n)):
        return "Ceded_to_Indian_Cos"
    # GIC Re / Subsidiary rating row (Oriental style — row 6 in their table)
    if ("gic re" in n and "subsidiary" in n) or ("-gic re" in n):
        return "GIC_Re_Subsidiary"
    # Govt. Owned (Oriental style — row 7)
    if "govt" in n and "owned" in n:
        return "Govt_Owned"
    # Total Outside India
    if "total" in n and ("a" in n or "outside" in n):
        return "Total_Outside_A"
    return None


# ══════════════════════════════════════════════════════════════════
#  WITHIN INDIA ROW LABEL CLASSIFIER  (fully dynamic, no overrides)
#
#  RULES (applied in order):
#  1. Well-known fixed entities → their own column (always)
#  2. "Indian Reinsurer" / "IIO" standalone → col V if not yet taken,
#     else col X / col Z respectively
#  3. "Other*" generic → col V
#  4. Sub-items inside an "Other" parent group → specific cols by label
#  5. Unknown label at position ≥ 3 → col V if not taken, skip otherwise
# ══════════════════════════════════════════════════════════════════

def _classify_within_india(
    label_norm: str,
    wi_pos: int,             # 0-based position within Within India section
    in_other_group: bool,    # True when inside a GODIGIT-style "Other" sub-group
    wi_assigned: set,        # set of DATA_COL keys already assigned in this section
) -> str | None:
    """
    Dynamically classify a Within India row label to a DATA_COL key.
    No hardcoded per-company rules — purely semantic + positional logic.
    """
    n = label_norm

    # ── 1. Always-fixed entities (recognised by label, any position) ──
    if any(x in n for x in ["indian insurance compan", "iic ", "i.i.c"]):
        return "Indian_Insurance_Cos"

    if any(x in n for x in ["foreign reinsurance branch", "frbs", " frbs"]) or n == "frb" or n == "frbs":
        return "FRBs"

    if any(x in n for x in ["general insurance corporation", "gic re", "gic of india"]) or n == "gic":
        return "GIC_Re"

    if "valueattics" in n:
        return "Valueattics"

    # "Indian Reinsurance Company" (longer match before "Indian Reinsurer")
    if ("indian reinsurance company" in n or
            "indian reinsurance co" in n or
            "indian re company" in n or
            "indian reinsurance corp" in n):
        return "Indian_Reinsurance_Co"

    # "Indian Market Terror Pool"
    if "terror pool" in n or "market terror" in n or "imtp" == n.strip():
        return "Indian_Market_Terror_Pool"

    # "Regional Pool" (Oriental — new Within India column)
    if "regional pool" in n:
        return "Regional_Pool"

    # ── 2. Context-sensitive: "Indian Reinsurer" ─────────────────
    is_indian_reinsurer = (
        "indian reinsurer" in n and
        "company" not in n and
        "corporation" not in n
    )
    if is_indian_reinsurer:
        if in_other_group:
            # Sub-item inside "Other" group → specific col X
            return "Indian_Reinsurer"
        else:
            # Standalone row → fill col V first, then col X
            if "Other_Specified" not in wi_assigned:
                return "Other_Specified"
            return "Indian_Reinsurer"

    # ── 3. Context-sensitive: "IIO" ──────────────────────────────
    is_iio = n.strip() in ("iio", "iios") or (
        "iio" in n and len(n) <= 8)   # short labels like "iio", "iios"
    if is_iio:
        if "Other_Specified" not in wi_assigned:
            return "Other_Specified"
        return "IIO"

    # ── 4. "Other*" generic labels → col V ───────────────────────
    # Catches: "Other (to be Specified)", "Other_IIOs", "Other IIOs",
    #          "Other (to be Specified) IIO", plain "Other", etc.
    is_generic_other = (
        n == "other" or
        n == "others" or
        ("other" in n and "to be specified" in n) or
        ("other" in n and "iio" in n) or
        ("other" in n and "gio" in n) or
        ("other" in n and "specified" in n) or
        re.match(r"^other[s_\-\s]", n)
    )
    if is_generic_other:
        return "Other_Specified"

    # ── 5. Positional fallback for positions 0–2 ─────────────────
    pos_fixed = {0: "Indian_Insurance_Cos", 1: "FRBs", 2: "GIC_Re"}
    if wi_pos in pos_fixed and pos_fixed[wi_pos] not in wi_assigned:
        return pos_fixed[wi_pos]

    # ── 6. Unknown label at position ≥ 3 → col V if available ────
    if wi_pos >= 3:
        if "Other_Specified" not in wi_assigned:
            return "Other_Specified"
        # Try further specific columns that haven't been assigned yet
        for dc in ("Indian_Market_Terror_Pool", "Indian_Reinsurer",
                   "Valueattics", "IIO", "Indian_Reinsurance_Co"):
            if dc not in wi_assigned:
                return dc

    return None


# ══════════════════════════════════════════════════════════════════
#  COLUMN STRUCTURE DETECTOR
#
#  Scans the first few rows of the raw table to build:
#    col_type_map: {pdf_col_idx → row_type_idx (0–4)}
#    label_col   : column index that holds row labels
#
#  NL-33 IRDAI standard column order (ALWAYS):
#   col0=S.No. | col1=Label | col2=Count | col3=Prop | col4=NonProp | col5=Fac | col_last=%
#  (Some tables have an extra None/empty column making 8 total instead of 7.)
# ══════════════════════════════════════════════════════════════════

def _detect_columns(raw_table: list) -> tuple[int, dict[int, int]]:
    """
    Returns (label_col, col_type_map).

    Strategy:
      1. Scan ONLY header rows — stop as soon as a row contains a section
         header like "Outside India" or "Within India".  This is critical:
         data-row labels such as "No. of Reinsurers with rating of AAA and
         above" contain the substring "no of reinsurers", which would
         otherwise be misidentified as the count-column header.
      2. Non-proportional checked BEFORE proportional (substring guard).
      3. Count-column patterns are only matched on SHORT cells (≤ 30 chars
         after normalisation) so that full row-label text is never confused
         with a column header.
      4. Fill missing row_types with positional defaults:
            count=col2, prop=col3, nonprop=col4, fac=col5, pct=last col
      5. Header-detected position always beats positional default.
    """
    total_cols = max((len(r) for r in raw_table[:8] if r), default=7)
    label_col  = 1          # always col 1 in NL-33 IRDAI format
    pct_col    = total_cols - 1

    hints: dict[int, int] = {}   # col_idx -> row_type (from header text)

    for ri in range(min(8, len(raw_table))):
        row = raw_table[ri]

        # ── Stop scanning when data territory begins ──────────────
        # Any row that contains "outside india" or "within india" is a
        # section-header row, not a column-header row.  Everything from
        # here onward consists of data rows whose labels must NOT be used
        # for column-type detection.
        row_flat = " ".join(_norm(str(c)) for c in row if c)
        if any(x in row_flat for x in [
            "outside india", "within india", "with in india",
        ]):
            break

        for ci, cell in enumerate(row):
            if not cell:
                continue
            # Full cell text normalised in one pass.
            # "No. of\nreinsurers" → "no of reinsurers"
            n = _norm(str(cell))
            if not n:
                continue

            # ── Non-Proportional BEFORE Proportional (substring guard) ─
            if any(x in n for x in [
                "non proportional", "nonproportional", "non-proportional",
                "non prop", "xol", "excess of loss",
            ]):
                hints[ci] = 2

            elif "proportional" in n and hints.get(ci) != 2:
                if len(n) <= 40:
                    hints[ci] = 1

            if "facultative" in n and len(n) <= 30:
                hints[ci] = 3

            # ── Count column: SHORT cells only (≤ 30 chars) ──────────
            # This prevents full data-row labels from matching here.
            if len(n) <= 30 and any(x in n for x in [
                "no of reinsurers", "no. of reinsurers", "no. of re",
                "number of reinsurers", "no.of reinsurers",
                "no of re insurer", "nos of reinsurers",
                "no of reinsurer",
            ]):
                hints[ci] = 0

            # ── % ceded column: only the last 1-2 columns ─────────────
            if ci >= total_cols - 2:
                if any(x in n for x in [
                    "ceded %", "% ceded", "percent", "premium ceded %",
                    "ceded (%)", "reinsurance premium ceded",
                    "total reinsurance premium",
                ]):
                    hints[ci] = 4

    # ── Positional defaults for any row_types not detected from headers ──
    defaults = {2: 0, 3: 1, 4: 2, 5: 3, pct_col: 4}
    for ci, rt in defaults.items():
        if rt not in hints.values():
            hints.setdefault(ci, rt)

    # ── Build final map (header-detected beats positional, sorted for ──
    # determinism; lowest column index wins when two columns compete)    ─
    col_type_map: dict[int, int] = {}
    assigned_rts: set[int] = set()
    for ci, rt in sorted(hints.items()):
        if rt not in assigned_rts:
            col_type_map[ci] = rt
            assigned_rts.add(rt)

    # Guarantee pct is always mapped
    if 4 not in assigned_rts:
        col_type_map[pct_col] = 4

    return label_col, col_type_map


# ══════════════════════════════════════════════════════════════════
#  DUAL-COLUMN FORMAT DETECTION  (Oriental / United India style)
#
#  Some tables have interleaved count+amount columns for each premium
#  type instead of a single count column followed by amount columns:
#
#  Standard (7-8 col):
#    S.No | Label | Count | Prop | NonProp | Fac | %
#
#  Dual-col (9+ col):
#    S.No | Label | Prop_Count | Prop_Amt | NonProp_Count |
#                  NonProp_Amt | Fac_Count | Fac_Amt | %
#
#  The user's rule for dual-col format:
#    count[0] = Prop_Count + NonProp_Count + Fac_Count  (summed)
#    prop[1]  = Prop_Amt
#    nonprop[2] = NonProp_Amt
#    fac[3]   = Fac_Amt
#    pct[4]   = %
# ══════════════════════════════════════════════════════════════════

def _detect_dual_col(raw_table: list) -> dict | None:
    """
    Detect whether raw_table uses the dual-column (Oriental) format.

    Returns a mapping dict if dual-col, else None:
        {
          "prop_cnt": col_idx,   "prop_amt": col_idx,
          "np_cnt":   col_idx,   "np_amt":   col_idx,
          "fac_cnt":  col_idx,   "fac_amt":  col_idx,
          "pct":      col_idx,
          "label_col": col_idx,
        }

    Detection heuristic: scan the first 6 rows for a row that contains
    the phrase "NO OF REINSURER" (or variant) at least TWICE — this is
    the sub-header row that appears inside Prop / NonProp / Fac columns.
    """
    _REINSURER_HINT = re.compile(r"no\s+of\s+re", re.IGNORECASE)
    _AMOUNT_HINT    = re.compile(r"amount|amt", re.IGNORECASE)
    _PROP_HINT      = re.compile(r"proportional|non.proportional|non-proportional|facultative", re.IGNORECASE)

    for ri in range(min(7, len(raw_table))):
        row = raw_table[ri]
        reinsurer_cols = [ci for ci, c in enumerate(row) if c and _REINSURER_HINT.search(str(c))]
        if len(reinsurer_cols) >= 2:
            # Found dual-col header.  Now map each position.
            # Strategy: scan rows for amount/count column labels to assign indices.
            amount_cols   = [ci for ci, c in enumerate(row) if c and _AMOUNT_HINT.search(str(c))]
            # Group: expect prop_cnt, prop_amt, np_cnt, np_amt, fac_cnt, fac_amt in order
            # Merge both lists, sort by col index, then interleave
            all_data_cols = sorted(set(reinsurer_cols + amount_cols))
            if len(all_data_cols) >= 6:
                # Find the header row with Proportional / Non-Proportional / Facultative
                prop_col = np_col = fac_col = -1
                for prev_ri in range(ri):
                    prev_row = raw_table[prev_ri]
                    for ci, c in enumerate(prev_row):
                        if not c:
                            continue
                        nc = _norm(str(c))
                        if "non proportional" in nc or "non-proportional" in nc:
                            np_col = ci
                        elif "proportional" in nc and "non" not in nc:
                            prop_col = ci
                        elif "facultative" in nc:
                            fac_col = ci

                # Assign pairs of cols to each category based on nearest label col
                # Pair them: first two data cols = prop, next two = np, next two = fac
                if len(all_data_cols) >= 6:
                    # Check if there are exactly count+amount pairs for each group
                    # by checking that the pattern cnt, amt, cnt, amt, cnt, amt holds
                    pairs = [(all_data_cols[i], all_data_cols[i+1])
                             for i in range(0, min(6, len(all_data_cols)), 2)]
                    if len(pairs) == 3:
                        pct_col = max(all_data_cols) + 1
                        # The pct col is typically the last column
                        last_col = max(len(r) for r in raw_table[:5] if r) - 1
                        return {
                            "prop_cnt":  pairs[0][0],
                            "prop_amt":  pairs[0][1],
                            "np_cnt":    pairs[1][0],
                            "np_amt":    pairs[1][1],
                            "fac_cnt":   pairs[2][0],
                            "fac_amt":   pairs[2][1],
                            "pct":       last_col,
                            "label_col": 1,
                        }
    return None


def _parse_dual_col_table(raw_table: list, dual: dict) -> dict[str, list]:
    """
    Parse a dual-column (Oriental) NL-33 table.

    For each data row:
      count  = prop_cnt + np_cnt + fac_cnt  (user's instruction: place TOTAL
               of the three individual counts in the Number of Reinsurers field)
      prop   = prop_amt
      nonprop = np_amt
      fac    = fac_amt
      pct    = % column

    Total rows don't have individual counts; count is left None for them.
    """
    if not raw_table or not dual:
        return {}

    lc        = dual["label_col"]
    pc, pa    = dual["prop_cnt"],  dual["prop_amt"]
    nc2, na   = dual["np_cnt"],    dual["np_amt"]
    fc, fa    = dual["fac_cnt"],   dual["fac_amt"]
    pct_ci    = dual["pct"]

    result: dict[str, list] = {}
    section      = None
    wi_pos       = 0
    wi_assigned  = set()
    in_other_grp = False

    def _rv(row, ci):
        """Safe column read."""
        return row[ci] if ci < len(row) else None

    for ri, row in enumerate(raw_table):
        if not any(not _blank(c) for c in row):
            continue

        # Label
        label_cell = _rv(row, lc)
        if _blank(label_cell):
            label_cell = _rv(row, 0) if not _blank(_rv(row, 0)) and not str(_rv(row, 0) or "").strip().isdigit() else None
        if not label_cell:
            continue

        label_norm = _norm(str(label_cell))
        if not label_norm:
            continue

        if _is_notes_row(row):
            continue

        # Section detection
        if "outside india" in label_norm:
            section = "outside"; in_other_grp = False; continue
        if "within india" in label_norm or "with in india" in label_norm:
            section = "within"; wi_pos = 0; wi_assigned = set(); in_other_grp = False; continue
        if _is_section_header(label_norm):
            continue

        # Total rows
        if _is_total_row(label_norm):
            if   "total a" in label_norm or "total (a)" in label_norm or ("total" in label_norm and "outside" in label_norm):
                dc_key = "Total_Outside_A"
            elif "total b" in label_norm or "total (b)" in label_norm or ("total" in label_norm and "within" in label_norm):
                dc_key = "Total_Within_B"
            elif "grand total" in label_norm or "total c" in label_norm:
                dc_key = "Grand_Total_C"
            else:
                continue
            if dc_key not in result:
                result[dc_key] = [None] * NUM_ROW_TYPES
            for ci, rt in [(pa, 1), (na, 2), (fa, 3), (pct_ci, 4)]:
                v = _clean_num(_rv(row, ci))
                if v is not None and result[dc_key][rt] is None:
                    result[dc_key][rt] = v
            continue

        # Parent "Other" group
        is_parent_other = (label_norm.strip() in ("other", "others") and
                           not any(_clean_num(_rv(row, ci)) is not None
                                   for ci in [pa, na, fa]))
        if is_parent_other:
            in_other_grp = True; continue

        # Has any numeric data?
        has_values = any(_clean_num(_rv(row, ci)) is not None for ci in [pa, na, fa, pct_ci])
        if not has_values:
            continue

        # Classify
        dc_key = None
        if section == "outside":
            dc_key = _classify_outside_india(label_norm)
        elif section == "within":
            dc_key = _classify_within_india(label_norm, wi_pos, in_other_grp, wi_assigned)
            if dc_key is not None:
                wi_assigned.add(dc_key)
                wi_pos += 1
                if str(_rv(row, 0) or "").strip().isdigit():
                    in_other_grp = False

        if dc_key is None:
            continue

        # Sum individual counts → single count cell  (user instruction)
        v_pc  = _clean_num(_rv(row, pc))
        v_nc2 = _clean_num(_rv(row, nc2))
        v_fc  = _clean_num(_rv(row, fc))
        count_vals = [x for x in [v_pc, v_nc2, v_fc] if x is not None]
        total_count = sum(count_vals) if count_vals else None

        if dc_key not in result:
            result[dc_key] = [None] * NUM_ROW_TYPES
        vals = {
            0: total_count,
            1: _clean_num(_rv(row, pa)),
            2: _clean_num(_rv(row, na)),
            3: _clean_num(_rv(row, fa)),
            4: _clean_num(_rv(row, pct_ci)),
        }
        for rt, v in vals.items():
            if v is not None and result[dc_key][rt] is None:
                result[dc_key][rt] = v

    return result


#
#  PDF structure:
#    Header rows      → identify column types
#    Section headers  → "Outside India" / "Within India"
#    Data rows        → label + 5 values (count/prop/nonprop/fac/pct)
#    Sub-item rows    → indented rows under "Other" parent (GODIGIT style)
#    Total rows       → Total(A), Total(B), Grand Total(C) — always recalculated
# ══════════════════════════════════════════════════════════════════

def _parse_nl33_table(raw_table: list) -> dict[str, list]:
    """
    Parse one NL-33 raw table into:
        { DATA_COL_key: [val_rt0, val_rt1, val_rt2, val_rt3, val_rt4] }

    Fully dynamic — works for any company without per-company overrides.
    Automatically detects dual-column (Oriental) format and routes to
    _parse_dual_col_table when appropriate.
    """
    if not raw_table:
        return {}

    # ── Dual-column (Oriental) format detection ───────────────────────────────
    # These tables have: Label | Prop_Count | Prop_Amt | NP_Count | NP_Amt |
    #                           Fac_Count  | Fac_Amt  | %
    # rather than the standard:  Label | Count | Prop | NonProp | Fac | %
    dual = _detect_dual_col(raw_table)
    if dual:
        return _parse_dual_col_table(raw_table, dual)

    label_col, col_type_map = _detect_columns(raw_table)

    # ── Locate first data row (after "Outside India" header) ──────
    data_start = 0
    for ri, row in enumerate(raw_table):
        if label_col < len(row) and not _blank(row[label_col]):
            n = _norm(str(row[label_col]))
            if "outside india" in n or "within india" in n or "with in india" in n:
                data_start = ri
                break
    else:
        # No section header found; skip header rows using last header row heuristic
        for ri in range(min(8, len(raw_table))):
            row = raw_table[ri]
            has_text_col1 = label_col < len(row) and not _blank(row[label_col])
            if has_text_col1:
                n = _norm(str(row[label_col]))
                if any(kw in n for kw in ["proportional", "facultative", "reinsurer",
                                           "no of", "no. of", "number of"]):
                    data_start = ri + 1
        data_start = max(data_start, 2)

    # ── Parse data rows ───────────────────────────────────────────
    result: dict[str, list] = {}
    section      = None    # "outside" | "within"
    wi_pos       = 0       # position counter inside Within India
    wi_assigned  = set()   # DATA_COL keys already mapped in Within India
    in_other_grp = False   # True while inside a GODIGIT-style "Other" sub-group

    for ri in range(data_start, len(raw_table)):
        row = raw_table[ri]
        if not any(not _blank(c) for c in row):
            continue

        # ── Get label from expected column, fall back to col 0 ───
        label_cell = None
        if label_col < len(row) and not _blank(row[label_col]):
            label_cell = row[label_col]
        elif not _blank(row[0]) and (not str(row[0]).strip().isdigit()):
            label_cell = row[0]

        if not label_cell:
            continue

        # Combine all lines of the cell for matching
        label_full = str(label_cell).strip()
        label_norm = _norm(label_full)

        if not label_norm:
            continue

        # ── Skip note/footnote rows ───────────────────────────────
        if _is_notes_row(row):
            continue

        # ── Section header detection ──────────────────────────────
        if "outside india" in label_norm:
            section      = "outside"
            in_other_grp = False
            continue

        if "within india" in label_norm or "with in india" in label_norm:
            section      = "within"
            wi_pos       = 0
            wi_assigned  = set()
            in_other_grp = False
            continue

        # ── Skip other section headers / meta rows ────────────────
        if _is_section_header(label_norm):
            continue

        # ── Total rows: capture into dedicated DATA_COL keys ──────
        if _is_total_row(label_norm):
            if "total a" in label_norm or "total (a)" in label_norm or (
                    "total" in label_norm and "outside" in label_norm):
                dc_key = "Total_Outside_A"
            elif ("total b" in label_norm or "total (b)" in label_norm or (
                    "total" in label_norm and "within" in label_norm)):
                dc_key = "Total_Within_B"
            elif "grand total" in label_norm or "total c" in label_norm:
                dc_key = "Grand_Total_C"
            else:
                continue

            if dc_key not in result:
                result[dc_key] = [None] * NUM_ROW_TYPES
            for ci, rt in col_type_map.items():
                if ci < len(row) and ci != label_col:
                    v = _clean_num(row[ci])
                    if v is not None and result[dc_key][rt] is None:
                        result[dc_key][rt] = v
            continue

        # ── Detect "Other" parent row (no numeric values, short label) ──
        # e.g. GODIGIT row: ['4', 'Other', '', '', '', '', '']
        is_parent_other = (
            label_norm.strip() in ("other", "others") and
            not any(_clean_num(row[ci]) is not None
                    for ci in col_type_map if ci < len(row) and ci != label_col)
        )
        if is_parent_other:
            in_other_grp = True
            continue

        # ── Check if row has any numeric values at all ────────────
        has_values = any(
            _clean_num(row[ci]) is not None
            for ci in col_type_map
            if ci < len(row) and ci != label_col
        )
        # Rows with no values AND not matching a known pattern → skip
        if not has_values:
            # If it's a recognisable section header / category → skip
            # Otherwise might be sparse data row; still try to classify
            if any(kw in label_norm for kw in [
                "outside india", "within india", "with in india",
                "proportional", "facultative", "no of reinsurers",
            ]):
                continue

        # ── Determine DATA_COL key ─────────────────────────────────
        dc_key = None
        if section == "outside":
            dc_key = _classify_outside_india(label_norm)
        elif section == "within":
            dc_key = _classify_within_india(
                label_norm, wi_pos, in_other_grp, wi_assigned)
            if dc_key is not None:
                wi_assigned.add(dc_key)
                wi_pos += 1
                # Once we get a non-sub-item row with an explicit S.No,
                # we exit the "Other" sub-group
                sno = str(row[0]).strip() if row[0] else ""
                if sno.isdigit():
                    in_other_grp = False

        if dc_key is None:
            continue

        # ── Store values ──────────────────────────────────────────
        if dc_key not in result:
            result[dc_key] = [None] * NUM_ROW_TYPES

        for ci, rt in col_type_map.items():
            if ci < len(row) and ci != label_col:
                v = _clean_num(row[ci])
                if v is not None and result[dc_key][rt] is None:
                    result[dc_key][rt] = v

    return result


# ══════════════════════════════════════════════════════════════════
#  TEXT-LINE FALLBACK EXTRACTION
#
#  Used when table extraction yields no / sparse results.
# ══════════════════════════════════════════════════════════════════

def _is_scanned_pdf(pdf_bytes: bytes) -> bool:
    """
    Return True if every page of the PDF yields no extractable text but
    does contain embedded images — indicating a scanned / image-only PDF
    (e.g. United India) that requires OCR.
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                text = (page.extract_text() or "").strip()
                if text:
                    return False          # has text → not purely scanned
            # No page had extractable text
            return True
    except Exception:
        return False


def _extract_from_ocr(pdf_bytes: bytes) -> dict[str, list]:
    """
    OCR-based extraction for image-only (scanned) PDFs.

    Uses pdf2image + pytesseract to convert the PDF to images, runs OCR
    at 300 dpi, then feeds the resulting text through the same line-by-line
    parser used by _extract_from_text().

    United India's scanned NL-33 has a non-standard table layout:
      • No separate Outside/Within India sections — rows flow top-to-bottom
      • "Ceded to Indian Companies" row represents the Within India total
      • Individual Outside India rating-band rows appear first
      • One column for "Premium Ceded Within India" (rightmost)

    The United India-specific columns we need to extract:
      Outside India: AAA, AA, A, BBB, <BBB (count + prop + nonprop + fac + %)
      Within India:  "Ceded to Indian Companies" total row
    """
    try:
        from pdf2image import convert_from_bytes
        import pytesseract
    except ImportError:
        return {}

    try:
        images = convert_from_bytes(pdf_bytes, dpi=300)
    except Exception:
        return {}

    all_lines: list[str] = []
    for img in images:
        try:
            text = pytesseract.image_to_string(img, config="--psm 6")
            all_lines.extend(text.splitlines())
        except Exception:
            pass

    if not all_lines:
        return {}

    # ── Parse OCR lines using the same state-machine as _extract_from_text ──
    # United India uses a compact layout — we detect section changes from
    # keyword lines and handle the "Ceded to Indian Companies" row specially.
    result: dict[str, list] = {}
    _NUM_RE = re.compile(r"^-?[\d,]+(?:\.\d+)?$")

    section      = None
    wi_pos       = 0
    wi_assigned  = set()
    in_other_grp = False

    # United India-specific: after seeing the last Outside India row and the
    # "Ceded to Indian Companies" row we can infer section boundaries even
    # without explicit "Outside India" / "Within India" headers.
    saw_outside_rows = 0

    for raw_line in all_lines:
        stripped = raw_line.strip()
        if not stripped or len(stripped) < 3:
            continue

        # Skip footers / metadata
        lower_s = stripped.lower()
        if any(x in lower_s for x in [
            "http://", "https://", "www.", "version 1", "periodic disclosures",
            "cin no", "cin:", "head office", "reinsurance department",
            "dated ", "date of upload",
        ]):
            continue
        if re.match(r"^version\s", lower_s):
            continue

        label_norm = _norm(stripped)

        # Section markers (may or may not be present in scanned PDF)
        if "outside india" in label_norm:
            section = "outside"; wi_pos = 0; wi_assigned = set()
            in_other_grp = False; continue
        if "within india" in label_norm or "with in india" in label_norm:
            section = "within"; wi_pos = 0; wi_assigned = set()
            in_other_grp = False; continue

        if _is_section_header(label_norm) or _is_notes_row([stripped]):
            continue

        # Detect "Other" parent group
        if section == "within":
            if (label_norm.strip() in ("other", "others") or
                    re.match(r"^\d+\s+others?\s*$", stripped.strip(), re.IGNORECASE)):
                in_other_grp = True
                continue

        # Find numeric tokens
        tokens = stripped.split()
        num_start = -1
        for i, t in enumerate(tokens):
            if _NUM_RE.match(t.replace(",", "")):
                num_start = i
                break

        if num_start <= 0 or num_start > 10:
            continue

        label_text  = " ".join(tokens[:num_start])
        label_norm2 = _norm(label_text)
        value_tokens = [t for t in tokens[num_start:]
                        if _NUM_RE.match(t.replace(",", ""))]

        if not value_tokens:
            continue

        # Infer section from label content when explicit headers are absent
        # (common in United India scanned format)
        if section is None:
            if any(x in label_norm2 for x in ["aaa", "aa", "bbb", "rating"]):
                section = "outside"
            elif any(x in label_norm2 for x in [
                "ceded to indian", "indian insurance", "frb", "gic re"
            ]):
                section = "within"

        # Total rows
        dc_key = None
        if _is_total_row(label_norm2):
            if   "total a" in label_norm2 or ("total" in label_norm2 and "outside" in label_norm2):
                dc_key = "Total_Outside_A"
            elif "total b" in label_norm2 or ("total" in label_norm2 and "within" in label_norm2):
                dc_key = "Total_Within_B"
            elif "grand total" in label_norm2 or "total" in label_norm2:
                dc_key = "Grand_Total_C"
        elif section == "outside":
            dc_key = _classify_outside_india(label_norm2)
            if dc_key:
                saw_outside_rows += 1
        elif section == "within":
            if label_norm2.strip() in ("other", "others"):
                in_other_grp = True; continue
            dc_key = _classify_within_india(label_norm2, wi_pos, in_other_grp, wi_assigned)
            if dc_key is not None:
                wi_assigned.add(dc_key); wi_pos += 1; in_other_grp = False

        # United India "Ceded to Indian Companies" appears without an
        # explicit "Within India" section header in the scanned format.
        # Treat it as a Within India total summary row.
        if dc_key is None and ("ceded to indian" in label_norm2 or
                               ("ceded" in label_norm2 and "indian" in label_norm2)):
            dc_key = "Ceded_to_Indian_Cos"
            # After seeing this row, subsequent rows are Within India
            section = "within"

        if dc_key is None:
            continue

        if dc_key not in result:
            result[dc_key] = [None] * NUM_ROW_TYPES

        # Map value tokens positionally to row-type slots.
        # United India column order (from OCR): Count | Prop | NonProp | Fac | Total | %
        # We want slots 0-4 = count, prop, nonprop, fac, pct
        for i, tok in enumerate(value_tokens[:NUM_ROW_TYPES]):
            v = _clean_num(tok)
            if v is not None and result[dc_key][i] is None:
                result[dc_key][i] = v

    return result
#  TEXT-LINE FALLBACK EXTRACTION
#
#  Used when table extraction yields no / sparse results.
# ══════════════════════════════════════════════════════════════════

def _extract_from_text(pdf_bytes: bytes) -> dict[str, list]:
    """
    Text-line fallback for NL-33 extraction.
    Parses raw PDF text to find reinsurer category rows.
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            all_lines = []
            for page in pdf.pages:
                txt = page.extract_text() or ""
                all_lines.extend(txt.splitlines())
    except Exception:
        return {}

    result: dict[str, list] = {}
    _NUM_RE = re.compile(r"^-?[\d,]+(?:\.\d+)?$")

    section      = None
    wi_pos       = 0
    wi_assigned  = set()
    in_other_grp = False

    for line in all_lines:
        stripped = line.strip()
        if not stripped or len(stripped) < 3:
            continue

        label_norm = _norm(stripped)

        # ── Skip URL / footer / metadata lines ───────────────────────
        # Catches common footer patterns in IRDAI PDFs that contain
        # numbers (dates, version numbers) that would be mistaken for data.
        lower_stripped = stripped.lower()
        if any(x in lower_stripped for x in [
            "http://", "https://", "date of upload", "version 1",
            "www.", "cin no", "cin:", "periodic disclosures",
            "dated january", "dated february", "dated march", "dated april",
            "dated may", "dated june", "dated july", "dated august",
            "dated september", "dated october", "dated november", "dated december",
        ]):
            continue
        if re.match(r'^version\s', lower_stripped):
            continue
        if re.search(r'\b(january|february|march|april|may|june|july|august|'
                     r'september|october|november|december)\s+\d{1,2},?\s+20\d\d\b',
                     lower_stripped):
            continue

        # Section detection
        if "outside india" in label_norm:
            section = "outside"; wi_pos = 0; wi_assigned = set()
            in_other_grp = False; continue
        if "within india" in label_norm or "with in india" in label_norm:
            section = "within"; wi_pos = 0; wi_assigned = set()
            in_other_grp = False; continue

        if _is_section_header(label_norm) or _is_notes_row([stripped]):
            continue

        # ── Detect "Other" parent group BEFORE numeric check ─────────
        if section == "within":
            if (label_norm.strip() in ("other", "others") or
                    re.match(r"^\d+\s+others?\s*$", stripped.strip(), re.IGNORECASE)):
                in_other_grp = True
                continue

        # Find numeric tokens
        tokens = stripped.split()
        num_start = -1
        for i, t in enumerate(tokens):
            cleaned = re.sub(r"[^\d\-\(\)]", "", t.replace(",", ""))
            if cleaned and _NUM_RE.match(t.replace(",", "")):
                num_start = i
                break

        if num_start <= 0 or num_start > 10:
            continue

        label_text = " ".join(tokens[:num_start])
        label_norm2 = _norm(label_text)
        value_tokens = [t for t in tokens[num_start:]
                        if _NUM_RE.match(t.replace(",", ""))]

        if not value_tokens:
            continue

        # Total rows
        dc_key = None
        if _is_total_row(label_norm2):
            if "total a" in label_norm2 or "total (a)" in label_norm2:
                dc_key = "Total_Outside_A"
            elif "total b" in label_norm2 or "total (b)" in label_norm2:
                dc_key = "Total_Within_B"
            elif "grand total" in label_norm2:
                dc_key = "Grand_Total_C"
        elif section == "outside":
            dc_key = _classify_outside_india(label_norm2)
        elif section == "within":
            if label_norm2.strip() in ("other", "others"):
                in_other_grp = True; continue
            dc_key = _classify_within_india(
                label_norm2, wi_pos, in_other_grp, wi_assigned)
            if dc_key is not None:
                wi_assigned.add(dc_key)
                wi_pos += 1
                in_other_grp = False

        if dc_key is None:
            continue

        if dc_key not in result:
            result[dc_key] = [None] * NUM_ROW_TYPES

        for i, tok in enumerate(value_tokens[:NUM_ROW_TYPES]):
            v = _clean_num(tok)
            if v is not None and result[dc_key][i] is None:
                result[dc_key][i] = v

    return result



_NL33_PAGE_RE = re.compile(
    r"(nl\s*[-\u2013]?\s*33"
    r"|statement\s+of\s+.*reinsurance"
    r"|reinsurance\s+ceded"
    r"|details\s+of\s+reinsurance"
    r")",
    re.IGNORECASE,
)
_NEW_FORM_RE = re.compile(
    r"(nl\s*[-\u2013]?\s*(?:34|35|36|37|38|39|40|41)"
    r"|statement\s+of\s+(?:claims|motor|fire|marine|health)"
    r")",
    re.IGNORECASE,
)
_NL33_KEYWORDS = frozenset({
    "proportional", "facultative", "reinsurer", "reinsurers",
    "outside india", "within india", "reinsurance",
    "gic re", "frb", "aaa", "iio",
})


def _find_nl33_pages(pdf_bytes: bytes) -> list[int]:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages_text = [(i, p.extract_text() or "") for i, p in enumerate(pdf.pages)]
    except Exception:
        return []

    anchor: int | None = None
    for i, txt in pages_text:
        if _NL33_PAGE_RE.search(txt):
            anchor = i; break

    if anchor is None:
        scores = sorted(
            [(sum(1 for kw in _NL33_KEYWORDS if kw in t.lower()), i)
             for i, t in pages_text],
            reverse=True,
        )
        if scores and scores[0][0] >= 2:
            anchor = scores[0][1]

    if anchor is None:
        return list(range(min(3, len(pages_text))))

    collected = [anchor]
    for i, txt in pages_text[anchor + 1: anchor + 5]:
        if _NEW_FORM_RE.search(txt) and not _NL33_PAGE_RE.search(txt):
            break
        if sum(1 for kw in _NL33_KEYWORDS if kw in txt.lower()) >= 1:
            collected.append(i)
        else:
            break

    return collected


# ══════════════════════════════════════════════════════════════════
#  TABLE COLLECTOR (3-strategy cascade)
# ══════════════════════════════════════════════════════════════════

def _collect_tables_from_page(page) -> list[list]:
    strategies = [
        {"vertical_strategy": "lines",  "horizontal_strategy": "lines",
         "snap_tolerance": 4, "join_tolerance": 4, "min_words_vertical": 1},
        {"vertical_strategy": "lines",  "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3,
         "min_words_vertical": 1, "min_words_horizontal": 1},
        {"vertical_strategy": "text",   "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3,
         "min_words_vertical": 1, "min_words_horizontal": 1},
    ]
    for s in strategies:
        tbls = page.extract_tables(table_settings=s) or []
        valid = [t for t in tbls if t and len(t) >= 2]
        if valid:
            return valid
    return []


def _is_nl33_table(raw_table: list) -> bool:
    text = " ".join(str(c).lower() for row in raw_table[:10] for c in row if c)
    return sum(1 for kw in _NL33_KEYWORDS if kw in text) >= 2


# ══════════════════════════════════════════════════════════════════
#  MERGE & COUNT HELPERS
# ══════════════════════════════════════════════════════════════════

def _count_vals(data: dict) -> int:
    return sum(1 for vals in data.values() for v in vals if v is not None)


def _merge(base: dict, extra: dict) -> dict:
    merged = {k: list(v) for k, v in base.items()}
    for dc_key, vals in extra.items():
        if dc_key not in merged:
            merged[dc_key] = [None] * NUM_ROW_TYPES
        for i, v in enumerate(vals):
            if v is not None and merged[dc_key][i] is None:
                merged[dc_key][i] = v
    return merged


# ══════════════════════════════════════════════════════════════════
#  MAIN EXTRACTION ENTRY POINT
# ══════════════════════════════════════════════════════════════════

def extract_from_pdf(pdf_bytes: bytes, company_key: str = "") -> dict[str, list] | None:
    """
    Main NL-33 extraction pipeline.

    1. Locate NL-33 page(s)
    2. Collect raw tables via 3-strategy cascade
    3. Filter to NL-33 candidate tables
    4. Parse each candidate; keep the richest result
    5. Supplement with text-line fallback
    """
    # Stage 1: locate pages
    page_indices = _find_nl33_pages(pdf_bytes)

    # Stage 2: collect raw tables
    raw_tables: list[list] = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi in page_indices:
                if pi < len(pdf.pages):
                    raw_tables.extend(_collect_tables_from_page(pdf.pages[pi]))
            if not raw_tables:
                for page in pdf.pages:
                    raw_tables.extend(_collect_tables_from_page(page))
    except Exception:
        pass

    # Stage 3: filter to NL-33 tables
    nl33_tables = [t for t in raw_tables if _is_nl33_table(t)]
    if not nl33_tables:
        nl33_tables = raw_tables

    # Stage 4: parse all candidates
    best_result: dict[str, list] = {}
    for tbl in nl33_tables:
        parsed = _parse_nl33_table(tbl)
        if _count_vals(parsed) > _count_vals(best_result):
            best_result = parsed
        elif _count_vals(parsed) > 0:
            best_result = _merge(best_result, parsed)

    # Stage 5: text-line fallback
    # Only used when table parsing failed or returned very sparse results
    # (< 10 non-None values).  Threshold of 10 is deliberately conservative:
    # — Any company with ≥ 10 values has sufficient table data (ACKO=19,
    #   STAR=16, etc.) — raising this threshold stops the text parser from
    #   corrupting correct None-count slots in total rows (ACKO bug) or from
    #   mistaking footer text like "Version 1 February 10, 2026" for data
    #   rows (STAR bug).
    # — Companies with truly empty PDFs (e.g. United India scanned image)
    #   produce 0 table values and still trigger the OCR / text fallback.
    if _count_vals(best_result) < 10:
        text_result = _extract_from_text(pdf_bytes)
        if _count_vals(text_result) > 0:
            best_result = _merge(best_result, text_result)

    # Stage 6: OCR fallback for image-only (scanned) PDFs.
    # Only triggered when all prior stages yielded nothing AND the PDF
    # has no extractable text at all (every page is a scanned image).
    # This specifically handles United India, whose NL-33 PDF is a
    # scanned image with no embedded text layer.
    if _count_vals(best_result) == 0 and _is_scanned_pdf(pdf_bytes):
        ocr_result = _extract_from_ocr(pdf_bytes)
        if _count_vals(ocr_result) > 0:
            best_result = ocr_result

    if _count_vals(best_result) > 0:
        best_result = _rebuild_nl33_totals(best_result)
        return best_result
    return None




# ══════════════════════════════════════════════════════════════════
#  DYNAMIC TOTAL RECONCILIATION
#
#  NL-33 total columns are formula-driven by definition:
#    A = sum(Outside India component columns)
#    B = sum(Within India component columns)
#    C = A + B
#
#  To keep the code dynamic and avoid company-specific hardcoding, we always
#  rebuild these totals from the extracted component columns after parsing.
# ══════════════════════════════════════════════════════════════════

_OUTSIDE_COMPONENT_KEYS = [
    "AAA_and_above", "AA_less_AAA", "A_less_AA", "BBB_less_A", "Less_than_BBB",
    "Ceded_to_Indian_Cos", "GIC_Re_Subsidiary", "Govt_Owned",
]
_WITHIN_COMPONENT_KEYS = [
    "Indian_Insurance_Cos", "FRBs", "GIC_Re", "Regional_Pool", "Other_Specified",
    "Indian_Market_Terror_Pool", "Indian_Reinsurer", "Valueattics", "IIO",
    "Indian_Reinsurance_Co",
]

def _rebuild_nl33_totals(data: dict[str, list] | None) -> dict[str, list]:
    if not data:
        return {}
    # Ensure total buckets exist
    for key in ("Total_Outside_A", "Total_Within_B", "Grand_Total_C"):
        if key not in data or not isinstance(data.get(key), list):
            data[key] = [None] * NUM_ROW_TYPES
        elif len(data[key]) < NUM_ROW_TYPES:
            data[key] = list(data[key]) + [None] * (NUM_ROW_TYPES - len(data[key]))

    for row_type_idx in range(NUM_ROW_TYPES):
        outside_total = _sum_present([data.get(k, [None] * NUM_ROW_TYPES)[row_type_idx]
                                      if len(data.get(k, [])) > row_type_idx else None
                                      for k in _OUTSIDE_COMPONENT_KEYS])
        within_total = _sum_present([data.get(k, [None] * NUM_ROW_TYPES)[row_type_idx]
                                     if len(data.get(k, [])) > row_type_idx else None
                                     for k in _WITHIN_COMPONENT_KEYS])
        grand_total = _sum_present([outside_total, within_total])

        data["Total_Outside_A"][row_type_idx] = outside_total
        data["Total_Within_B"][row_type_idx] = within_total
        data["Grand_Total_C"][row_type_idx] = grand_total
    return data

# ══════════════════════════════════════════════════════════════════
#  COMPANY DETECTION
# ══════════════════════════════════════════════════════════════════

def detect_company_from_filename(filename: str) -> str | None:
    # Boundary-aware matching to avoid false positives from partial substrings.
    clean = re.sub(r"[^a-z0-9]+", " ", filename.lower()).strip()
    if not clean:
        return None

    clean_words = clean.split()
    clean_tokens = set(clean_words)
    clean_phrase = f" {clean} "

    candidates: list[tuple[int, str]] = []

    # Highest confidence: explicit display labels / aliases / map keys.
    # Convert everything to canonical company keys first.
    raw_patterns: list[tuple[str, str]] = []

    for disp, key in DISPLAY_TO_KEY.items():
        raw_patterns.append((disp, key))

    for alias, key in _ALIASES.items():
        raw_patterns.append((alias, key))

    for map_key in COMPANY_MAP.keys():
        canonical = _ALIASES.get(map_key, map_key)
        raw_patterns.append((map_key, canonical))

    # Remove duplicates while preserving first-seen order.
    seen: set[tuple[str, str]] = set()
    patterns: list[tuple[str, str]] = []
    for patt, key in raw_patterns:
        np = re.sub(r"[^a-z0-9]+", " ", str(patt).lower()).strip()
        if not np:
            continue
        item = (np, key)
        if item in seen:
            continue
        seen.add(item)
        patterns.append(item)

    for patt, canonical_key in patterns:
        words = patt.split()
        if len(words) >= 2:
            # Phrase match with boundaries.
            if f" {patt} " in clean_phrase:
                candidates.append((300 + len(patt), canonical_key))
            continue

        token = words[0]
        if token in clean_tokens:
            # Exact token match only (no substring matching).
            candidates.append((100 + len(token), canonical_key))

    if not candidates:
        return None

    candidates.sort(key=lambda x: x[0], reverse=True)
    return _canonical_company_key(candidates[0][1])


def detect_company_from_pdf_text(pdf_bytes: bytes) -> str | None:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            blob = "".join((p.extract_text() or "") for p in pdf.pages[:3]).lower()
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS, key=len, reverse=True):
        if kw in blob:
            return _canonical_company_key(PDF_TEXT_KEYWORDS[kw])
    return None


def detect_company(filename: str, pdf_bytes: bytes) -> str | None:
    return detect_company_from_filename(filename) or detect_company_from_pdf_text(pdf_bytes)


def get_company_meta(key: str) -> tuple:
    return COMPANY_MAP.get(key, ("", "", "Private Sector Insurers", "Others", "GI Company"))


# ══════════════════════════════════════════════════════════════════
#  EXCEL OUTPUT — STYLES & COLUMN WIDTHS
# ══════════════════════════════════════════════════════════════════

_THIN     = Side(style="thin",  color="000000")
_BORDER   = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="BDD7EE")
_DAT_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL = PatternFill("solid", fgColor="EEF4FB")
_F_HDR    = Font(bold=True,  name="Aptos Narrow", size=11)
_F_SUB    = Font(bold=True,  name="Aptos Narrow", size=11)
_F_DATA   = Font(bold=False, name="Aptos Narrow", size=11)
_AL_C     = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L     = Alignment(horizontal="left",   vertical="center", wrap_text=False)
_AL_LW    = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_AL_R     = Alignment(horizontal="right",  vertical="center", wrap_text=False)

_COL_WIDTHS: dict[str, float] = {
    "A": 65.0,  "B": 62.09, "C": 18.0,  "D": 20.73,
    "E": 12.0,  "F": 12.0,  "G": 16.63, "H": 12.0,
    "I": 12.91, "J": 20.63, "K": 18.91, "L": 12.0,
    # ── OUTSIDE INDIA M-U (cols 13-21) ─────────────────────────────────
    "M": 40.0,  "N": 41.91, "O": 39.63, "P": 40.63,
    "Q": 36.0,  "R": 35.0,  "S": 38.0,  "T": 18.0,
    "U": 13.27,
    # ── WITHIN INDIA V-AF (cols 22-32) ─────────────────────────────────
    "V": 25.27, "W": 12.45, "X": 12.73, "Y": 20.0,
    "Z": 20.36, "AA": 21.73,"AB": 20.36,"AC": 24.09,
    "AD": 12.0, "AE": 26.18,"AF": 12.54,
    # ── GRAND TOTAL AG (col 33) ─────────────────────────────────────────
    "AG": 20.36,
}


def _wc(ws, row: int, col: int, value, font, align, fill, num_fmt: str | None = None):
    c = ws.cell(row=row, column=col)
    c.value     = value
    c.font      = font
    c.alignment = align
    c.fill      = fill
    c.border    = _BORDER
    if num_fmt:
        c.number_format = num_fmt


def _write_header_rows(ws):
    for col_letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width
    for r in [1, 2, 3]:
        ws.row_dimensions[r].height = 40

    for ci, hdr in enumerate(META_HEADERS, 1):
        _wc(ws, 1, ci, hdr, _F_HDR, _AL_C, _HDR_FILL)
    for dc_key, (excel_col, r1_hdr, _r2) in DATA_COL_DEFS.items():
        _wc(ws, 1, excel_col, r1_hdr, _F_HDR, _AL_C, _HDR_FILL)

    for ci in range(1, 13):
        _wc(ws, 2, ci, None, _F_SUB, _AL_C, _HDR_FILL)
    for dc_key, (excel_col, _r1, r2_hdr) in DATA_COL_DEFS.items():
        _wc(ws, 2, excel_col, r2_hdr, _F_SUB, _AL_LW, _HDR_FILL)

    for ci in range(1, 34):
        _wc(ws, 3, ci, None, _F_HDR, _AL_C, _HDR_FILL)
    for dc_key, sub_label in DATA_COL_ROW3.items():
        excel_col = DATA_COL_DEFS[dc_key][0]
        _wc(ws, 3, excel_col, sub_label, _F_HDR, _AL_C, _HDR_FILL)


def _num_fmt(row_type_idx: int, val) -> str | None:
    """
    Return an Excel number format string for the given row type.

    IRDAI convention: any value shown in parentheses in the PDF (e.g. (0.47),
    (1), (17)) must be placed in Excel using accounting bracket notation so the
    cell displays as (0.47), (1.00), (17.00) — never with a leading minus sign.

    Two-section format  "positive;negative"  is the most universally supported
    bracket format across all Excel / LibreOffice versions.  The '_)' alignment
    variant used previously caused some viewers to render negative values as
    plain negatives; this simpler form is more reliable.
    """
    if val is None:
        return None
    if row_type_idx == 0:
        # Count of reinsurers: integer format with bracket for negatives.
        # Negative counts are rare but can appear (e.g. credit/reversal rows).
        return '#,##0;(#,##0)'
    elif row_type_idx == 4:
        # Percentage ceded: two decimal places, plain (not brackets) for negatives.
        return '#,##0.00;-#,##0.00'
    else:
        # Premium amounts (Proportional / Non-Proportional / Facultative):
        # Two-section format: positive → normal, negative → (bracketed).
        # This ensures (0.47) from the PDF appears as (0.47) in Excel, not -0.47.
        return '#,##0.00;(#,##0.00)'


def _write_company_rows(ws, data: dict | None,
                        company_name, company_code,
                        quarter, quarter_info,
                        year, year_info,
                        sector, industry_competitors,
                        gi_type, start_row, row_fill) -> int:
    cur = start_row
    for row_type_idx, channels_val, channels_group in ROW_TYPE_DEFS:
        ws.row_dimensions[cur].height = 15
        meta_vals = [
            channels_val, channels_group,
            company_name, company_code,
            "NL33", quarter, quarter_info,
            int(year) if year else None, year_info,
            sector, industry_competitors, gi_type,
        ]
        for ci, v in enumerate(meta_vals, 1):
            _wc(ws, cur, ci, v, _F_DATA, _AL_L, row_fill)
        for dc_key, (excel_col, _r1, _r2) in DATA_COL_DEFS.items():
            val = None
            if data and dc_key in data and row_type_idx < len(data[dc_key]):
                raw = data[dc_key][row_type_idx]
                if raw is not None and not (isinstance(raw, float) and pd.isna(raw)):
                    val = raw
            _wc(ws, cur, excel_col, val, _F_DATA, _AL_R, row_fill,
                _num_fmt(row_type_idx, val))
        cur += 1
    return cur


# ══════════════════════════════════════════════════════════════════
#  EXCEL WORKBOOK BUILDERS
# ══════════════════════════════════════════════════════════════════

def build_consolidated_excel(results: list, stats=None) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL33_Consolidated"
    _write_header_rows(ws)
    next_row = 4
    for idx, r in enumerate(results):
        row_fill = _DAT_FILL if idx % 2 == 0 else _ALT_FILL
        next_row = _write_company_rows(
            ws, r["data"],
            r["company_name"],       r["company_code"],
            r["quarter"],            r["quarter_info"],
            r["year"],               r["year_info"],
            r["sector"],             r["industry_competitors"],
            r["gi_companies_type"],
            start_row=next_row, row_fill=row_fill,
        )
    ws.freeze_panes = "A4"

    for r in results:
        ws_company = wb.create_sheet(_nl33_company_sheet_name(r))
        _write_nl33_company_verification_sheet(ws_company, r)

    ws_meta = wb.create_sheet("_meta")
    _write_nl33_meta_sheet(ws_meta, results, stats)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def build_single_excel(data, company_name, company_code,
                       quarter, quarter_info, year, year_info,
                       sector, industry_competitors, gi_type) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (company_name or "NL33")[:31]
    _write_header_rows(ws)
    _write_company_rows(
        ws, data, company_name, company_code,
        quarter, quarter_info, year, year_info,
        sector, industry_competitors, gi_type,
        start_row=4, row_fill=_DAT_FILL,
    )
    ws.freeze_panes = "A4"
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out



# ══════════════════════════════════════════════════════════════════
#  CORRECTED WORKBOOK / VALIDATION PATCH FOR NL-33
# ══════════════════════════════════════════════════════════════════

_NL33_VALIDATION_FILL = {
    "FAIL": PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid"),
    "WARN": PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid"),
}

def _nl33_company_pascal(name: str) -> str:
    parts = re.split(r"[^A-Za-z0-9]+", str(name or ""))
    return "".join(p[:1].upper() + p[1:] for p in parts if p) or "NL33Company"

def _nl33_year_token(year_val):
    try:
        y = int(year_val)
        return int(f"{y}{str(y + 1)[-2:]}")
    except Exception:
        return year_val

def _nl33_company_sheet_name(result):
    company_name = result.get("company_name") or "NL33Company"
    quarter = result.get("quarter") or "Qx"
    year_token = _nl33_year_token(result.get("year"))
    return f"{_nl33_company_pascal(company_name)}_{quarter}_{year_token}"[:31]

def _style_validation_sheet(ws, header_rows=(1,)):
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL

def _nl33_data_value(data, dc_key, row_type_idx):
    try:
        vals = (data or {}).get(dc_key, [])
        return vals[row_type_idx] if row_type_idx < len(vals) else None
    except Exception:
        return None

def _to_num(v):
    if v is None:
        return None
    try:
        if isinstance(v, (int, float)):
            return float(v)
        return float(str(v).replace(',', '').strip())
    except Exception:
        return None

def _sum_present(values):
    nums = [_to_num(v) for v in values]
    nums = [n for n in nums if n is not None]
    return sum(nums) if nums else None

def _close_enough(a, b, tol=1e-6):
    if a is None or b is None:
        return False
    return abs(float(a) - float(b)) <= tol

def build_nl33_validation_rows(results):
    rows = []
    outside_keys = [
        "AAA_and_above", "AA_less_AAA", "A_less_AA", "BBB_less_A", "Less_than_BBB",
        "Ceded_to_Indian_Cos", "GIC_Re_Subsidiary", "Govt_Owned",
    ]
    within_keys = [
        "Indian_Insurance_Cos", "FRBs", "GIC_Re", "Regional_Pool", "Other_Specified",
        "Indian_Market_Terror_Pool", "Indian_Reinsurer", "Valueattics", "IIO", "Indian_Reinsurance_Co",
    ]
    for r in results:
        data = r.get("data") or {}
        for row_type_idx, channels_val, _channels_group in ROW_TYPE_DEFS:
            label = channels_val
            outside_total = _to_num(_nl33_data_value(data, "Total_Outside_A", row_type_idx))
            within_total = _to_num(_nl33_data_value(data, "Total_Within_B", row_type_idx))
            grand_total = _to_num(_nl33_data_value(data, "Grand_Total_C", row_type_idx))
            outside_sum = _sum_present([_nl33_data_value(data, k, row_type_idx) for k in outside_keys])
            within_sum = _sum_present([_nl33_data_value(data, k, row_type_idx) for k in within_keys])
            total_ab = _sum_present([outside_total, within_total])

            checks = [
                ("outside_total_identity", outside_total, outside_sum, "Total Outside (A) = sum of Outside India columns"),
                ("within_total_identity", within_total, within_sum, "Total Within (B) = sum of Within India columns"),
                ("grand_total_identity", grand_total, total_ab, "Grand Total (C) = Total(A) + Total(B)"),
            ]
            for check_name, actual, expected, note in checks:
                if expected is None and actual is None:
                    status = "SKIP"
                elif expected is None or actual is None:
                    status = "WARN"
                elif _close_enough(actual, expected):
                    status = "PASS"
                else:
                    status = "FAIL"
                rows.append({
                    "company": r.get("company_name"),
                    "quarter": r.get("quarter"),
                    "year": r.get("year"),
                    "lob": label,
                    "period": row_type_idx,
                    "check_name": check_name,
                    "status": status,
                    "expected": expected,
                    "actual": actual,
                    "delta": None if expected is None or actual is None else (actual - expected),
                    "note": note,
                    "source_file": Path(r.get("filename") or "").name,
                })
    return rows

def write_nl33_validation_report_csv(validation_rows, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(validation_rows)

def write_nl33_validation_report_sheet(report_csv_path: str, master_path: str):
    wb = openpyxl.load_workbook(master_path)
    if 'Validation_Report' in wb.sheetnames:
        del wb['Validation_Report']
    ws = wb.create_sheet('Validation_Report')
    with open(report_csv_path, 'r', encoding='utf-8', newline='') as f:
        reader = csv.DictReader(f)
        headers = reader.fieldnames or ["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"]
        ws.append(headers)
        wrote = False
        for row in reader:
            ws.append([row.get(h) for h in headers])
            wrote = True
        if not wrote:
            ws.append(["", "", "", "", "", "no_issues", "INFO", "", "", "", "No validation issues found", ""])
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl33_validation_summary_sheet(report_csv_path: str, master_path: str, stats=None):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    if df.empty:
        summary = pd.DataFrame(columns=["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"])
    else:
        summary = df.pivot_table(index=["company", "quarter", "year"], columns="status", aggfunc="size", fill_value=0).reset_index()
        for col in ["PASS", "SKIP", "WARN", "FAIL"]:
            if col not in summary.columns:
                summary[col] = 0
        summary["Files_Processed"] = 1
        summary["Total_Checks"] = summary[["PASS", "SKIP", "WARN", "FAIL"]].sum(axis=1)
        summary = summary.rename(columns={"company": "Company", "quarter": "Quarter", "year": "Year"})
        summary = summary[["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"]]
    with pd.ExcelWriter(master_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        summary.to_excel(writer, sheet_name="Validation_Summary", index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb["Validation_Summary"]
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl33_validation_detail_sheet(report_csv_path: str, master_path: str):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    cols_map = {
        "company": "Company", "quarter": "Quarter", "year": "Year",
        "lob": "LOB", "period": "Period", "check_name": "Check_Name",
        "status": "Status", "expected": "Expected", "actual": "Actual",
        "delta": "Delta", "note": "Note"
    }
    detail = df[df["status"].isin(["FAIL", "WARN"])].copy()
    if detail.empty:
        detail = pd.DataFrame(columns=list(cols_map.values()))
    else:
        detail = detail.rename(columns=cols_map)[list(cols_map.values())]
        detail = detail.sort_values(by=["Company", "Status", "Check_Name", "LOB", "Period"], ascending=[True, True, True, True, True]).reset_index(drop=True)
    with pd.ExcelWriter(master_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        detail.to_excel(writer, sheet_name="Validation_Detail", index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb["Validation_Detail"]
    _style_validation_sheet(ws)
    status_col = 7
    for row_idx in range(2, ws.max_row + 1):
        sev = str(ws.cell(row=row_idx, column=status_col).value or "").upper()
        fill = _NL33_VALIDATION_FILL.get(sev)
        if fill:
            for col_idx in range(1, ws.max_column + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill
    wb.save(master_path)

def append_nl33_validation_sheets_from_csv(workbook_path, report_csv_path, stats=None):
    write_nl33_validation_report_sheet(report_csv_path, workbook_path)
    write_nl33_validation_summary_sheet(report_csv_path, workbook_path, stats=stats)
    write_nl33_validation_detail_sheet(report_csv_path, workbook_path)

def _write_nl33_meta_sheet(ws, results, stats):
    ws.append(["Key", "Value"])
    items = [
        ("generated_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("sheet_name", "NL33_Consolidated"),
        ("companies", len(results or [])),
    ]
    if stats:
        for k, v in stats.items():
            items.append((k, v))
    for k, v in items:
        ws.append([k, v])
    _style_validation_sheet(ws)

def _nl33_company_pdf_rows():
    rows = []
    serial = 1
    for dc_key, (_excel_col, section_hdr, label_hdr) in DATA_COL_DEFS.items():
        if dc_key in {"Total_Outside_A", "Total_Within_B", "Grand_Total_C"}:
            continue
        if dc_key in DATA_COL_ROW3:
            display_label = DATA_COL_ROW3[dc_key]
        else:
            display_label = label_hdr if label_hdr else section_hdr
        rows.append({
            "serial": serial,
            "section": section_hdr,
            "dc_key": dc_key,
            "label": display_label,
            "is_total": False,
        })
        serial += 1

    rows.append({"serial": serial, "section": "OUTSIDE INDIA", "dc_key": "Total_Outside_A", "label": "TOTAL (A)", "is_total": True})
    serial += 1

    within_start = next((i for i, r in enumerate(rows) if r["section"] == "WITHIN INDIA"), len(rows))
    grand_row = {"serial": None, "section": "Grand Total (C)= (A)+(B)", "dc_key": "Grand_Total_C", "label": "Grand Total (C)= (A)+(B)", "is_total": True}
    rows.insert(within_start, grand_row)

    rows.append({"serial": serial, "section": "WITHIN INDIA", "dc_key": "Total_Within_B", "label": "Total (B)", "is_total": True})
    return rows


def _write_nl33_company_verification_sheet(ws, result):
    company_name = result.get("company_name") or ""
    company_code = result.get("company_code") or ""
    quarter = result.get("quarter") or ""
    year_token = _nl33_year_token(result.get("year"))
    source_file = Path(result.get("filename") or "").name
    data = result.get("data") or {}

    # Title / metadata band
    ws.merge_cells("A1:G1")
    _wc(ws, 1, 1, f"NL-33 Verification Sheet - {company_name}", _F_HDR, _AL_C, _HDR_FILL)
    ws.merge_cells("A2:B2")
    _wc(ws, 2, 1, "Company", _F_SUB, _AL_L, _ALT_FILL)
    ws.merge_cells("C2:D2")
    _wc(ws, 2, 3, f"{company_name} ({company_code})" if company_code else company_name, _F_DATA, _AL_L, _DAT_FILL)
    _wc(ws, 2, 5, "Quarter", _F_SUB, _AL_L, _ALT_FILL)
    _wc(ws, 2, 6, quarter, _F_DATA, _AL_C, _DAT_FILL)
    _wc(ws, 2, 7, year_token, _F_DATA, _AL_C, _DAT_FILL)
    ws.merge_cells("A3:B3")
    _wc(ws, 3, 1, "Source File", _F_SUB, _AL_L, _ALT_FILL)
    ws.merge_cells("C3:G3")
    _wc(ws, 3, 3, source_file, _F_DATA, _AL_L, _DAT_FILL)

    # PDF-style column headers
    pdf_headers = [
        "Sl. No.",
        "Particulars",
        "No. of Reinsurers",
        "Proportional",
        "Non-Proportional",
        "Facultative",
        "Premium Ceded / Total Reinsurance Premium Ceded (%)",
    ]
    header_row = 5
    for ci, hdr in enumerate(pdf_headers, 1):
        _wc(ws, header_row, ci, hdr, _F_HDR, _AL_C, _HDR_FILL)

    section_fill = PatternFill("solid", fgColor="D9E2F3")
    total_fill = PatternFill("solid", fgColor="E2F0D9")
    rows = _nl33_company_pdf_rows()
    out_row = header_row + 1
    current_section = None
    for item in rows:
        if item["section"] != current_section:
            current_section = item["section"]
            ws.merge_cells(start_row=out_row, start_column=1, end_row=out_row, end_column=7)
            _wc(ws, out_row, 1, current_section, _F_SUB, _AL_L, section_fill)
            out_row += 1

        fill = total_fill if item["is_total"] else _DAT_FILL
        label = item["label"]
        serial_val = item["serial"]
        _wc(ws, out_row, 1, serial_val, _F_DATA, _AL_C, fill, '#,##0' if serial_val is not None else None)
        _wc(ws, out_row, 2, label, _F_DATA, _AL_LW, fill)

        values = [
            _nl33_data_value(data, item["dc_key"], 0),
            _nl33_data_value(data, item["dc_key"], 1),
            _nl33_data_value(data, item["dc_key"], 2),
            _nl33_data_value(data, item["dc_key"], 3),
            _nl33_data_value(data, item["dc_key"], 4),
        ]
        for offset, val in enumerate(values, 3):
            row_type_idx = offset - 3
            _wc(ws, out_row, offset, val, _F_DATA, _AL_R, fill, _num_fmt(row_type_idx, val))

        out_row += 1

    ws.freeze_panes = 'A6'
    widths = {
        'A': 10, 'B': 52, 'C': 18, 'D': 16, 'E': 18, 'F': 16, 'G': 24,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for r in range(1, out_row + 1):
        if r >= 6:
            ws.row_dimensions[r].height = 20

# ══════════════════════════════════════════════════════════════════
#  FILE UTILITIES
# ══════════════════════════════════════════════════════════════════

def scan_pdf_folder(folder_path: str):
    folder = Path(folder_path)
    if not folder.exists():
        return [], f"❌ Folder not found: {folder_path}"
    paths = sorted(glob.glob(str(folder / "*.pdf")))
    if not paths:
        return [], f"⚠️ No PDFs found in: {folder_path}"
    files = []
    for p in paths:
        try:
            with open(p, "rb") as f:
                files.append((p, Path(p).name, f.read()))
        except Exception:
            pass
    return files, None


def auto_save_excel(buf: io.BytesIO, filename: str, folder_path: str) -> str:
    out_dir = Path(folder_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / filename
    try:
        buf.seek(0)
    except Exception:
        pass
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return str(out_path)


# ══════════════════════════════════════════════════════════════════
#  CONSOLIDATED PDF HANDLING  — NEW
#
#  _is_consolidated_pdf   → checks if a filename signals a binder
#  _is_toc_page           → skips Table of Contents pages during scan
#  _find_nl33_section_pages → keyword-anchored start + NL-boundary end
#  _slice_pdf_bytes       → physically extracts the page range via pypdf
# ══════════════════════════════════════════════════════════════════

def _is_consolidated_pdf(filename: str, patterns: list[str]) -> bool:
    """
    Return True if the filename contains any of the consolidated patterns
    (case-insensitive).  Used to distinguish individual PDFs from binders.
    """
    fname_lower = filename.lower()
    return any(p.lower() in fname_lower for p in patterns)


def _is_toc_page(text: str) -> bool:
    """
    Return True if the page looks like a Table of Contents.
    TOC pages must be skipped during keyword scoring to avoid false positives
    (a TOC lists every form title, so every keyword appears on it).
    """
    return bool(re.search(
        r"TABLE\s+OF\s+CONTENTS|FORM\s+INDEX|INDEX\s+OF\s+FORMS",
        text, re.IGNORECASE,
    ))


# Pattern that identifies the start of ANY NL form (for end-boundary detection)
_NL_FORM_HEADER_RE = re.compile(
    r"^\s*(?:FORM\s+)?NL[-\s]?(\d+)",
    re.IGNORECASE | re.MULTILINE,
)


def _find_nl33_section_pages(
    pdf_bytes: bytes,
    keywords: list[str],
    min_matches: int,
) -> tuple[int, int] | None:
    """
    Scan a consolidated PDF and return (start_page, end_page) for the NL-33
    section, both 0-indexed.  Returns None if the section cannot be located.

    Start detection (keyword anchoring):
      - Skips TOC pages entirely.
      - Counts occurrences of each keyword (case-insensitive) on each page.
      - First page that hits ≥ min_matches is the start page.

    End detection (form boundary):
      - Continues from start_page + 1.
      - If a page begins with a different NL form header (e.g. "FORM NL-34"),
        the section ends on the preceding page.
      - If no boundary is found, the section runs to the last page.
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages_text = [(i, pdf.pages[i].extract_text() or "")
                          for i in range(len(pdf.pages))]
    except Exception:
        return None

    if not pages_text:
        return None

    # ── Phase 1: find start page ──────────────────────────────────
    start_page: int | None = None
    kws_upper = [kw.upper() for kw in keywords]

    for i, text in pages_text:
        if _is_toc_page(text):
            continue
        text_upper = text.upper()
        matches = sum(1 for kw in kws_upper if kw in text_upper)
        if matches >= min_matches:
            start_page = i
            break

    if start_page is None:
        return None

    # ── Phase 2: find end page ────────────────────────────────────
    end_page = len(pages_text) - 1   # default: runs to last page

    for i, text in pages_text[start_page + 1:]:
        for m in _NL_FORM_HEADER_RE.finditer(text):
            form_num = m.group(1).strip()
            if form_num != "33":
                # Hit a different NL form → NL-33 ended on the previous page
                end_page = i - 1
                break
        else:
            continue
        break  # inner break propagates here

    return (start_page, end_page)


def _slice_pdf_bytes(pdf_bytes: bytes, start_page: int, end_page: int) -> bytes:
    """
    Extract pages [start_page, end_page] (0-indexed, inclusive) from a PDF
    and return the result as bytes.  Falls back to the original bytes if pypdf
    is unavailable or slicing fails for any reason.
    """
    if not _PYPDF_AVAILABLE:
        return pdf_bytes

    try:
        try:
            from pypdf import PdfReader, PdfWriter
        except ImportError:
            import pypdf as _pm
            PdfReader = _pm.PdfReader
            PdfWriter = _pm.PdfWriter

        reader = PdfReader(io.BytesIO(pdf_bytes))
        writer = PdfWriter()
        total_pages = len(reader.pages)
        s = max(0, start_page)
        e = min(end_page, total_pages - 1)
        for pi in range(s, e + 1):
            writer.add_page(reader.pages[pi])
        out = io.BytesIO()
        writer.write(out)
        out.seek(0)
        sliced = out.read()
        # Safety check — never return an empty buffer
        return sliced if sliced else pdf_bytes
    except Exception:
        return pdf_bytes

# ══════════════════════════════════════════════════════════════════
#  END CONSOLIDATED PDF HANDLING
# ══════════════════════════════════════════════════════════════════


# ══════════════════════════════════════════════════════════════════
#  STREAMLIT APP
# ══════════════════════════════════════════════════════════════════

def main():
    # ── NEW: load config once at the top ─────────────────────────
    pipeline_cfg = _load_config()
    # ── END NEW ──────────────────────────────────────────────────

    st.set_page_config(page_title="NL-33 Batch Processor", page_icon="📊", layout="wide")

    st.markdown("""
        <style>
        .main-header {
            background: linear-gradient(135deg,#0D3B66 0%,#1F4E79 100%);
            color: white; padding: 24px 32px; border-radius: 12px; margin-bottom: 24px;
        }
        .main-header h1 { margin: 0; font-size: 1.8rem; }
        .main-header p  { margin: 4px 0 0; opacity: .85; font-size: .95rem; }
        .feature-card {
            background: white; border: 1px solid #e0e7ef;
            border-left: 4px solid #1F4E79; border-radius: 8px;
            padding: 18px 20px; margin-bottom: 14px;
        }
        .step-badge {
            display: inline-block; background: #1F4E79; color: white;
            border-radius: 50%; width: 28px; height: 28px; line-height: 28px;
            text-align: center; font-weight: bold; margin-right: 10px;
        }
        .file-card {
            background: #f8fafc; border: 1px solid #dde3ea;
            border-radius: 8px; padding: 14px 16px; margin-bottom: 10px;
        }
        .save-box {
            background: #e3f2fd; border: 1px solid #42a5f5;
            border-radius: 8px; padding: 12px 16px; color: #0d47a1; margin-bottom: 8px;
        }
        </style>
    """, unsafe_allow_html=True)

    st.markdown("""
        <div class="main-header">
            <h1>📊 NL-33 Reinsurance Batch Processor</h1>
            <p>Extracts Statement of Details of Reinsurance Ceded (Outside India / Within India)
            from NL-33 PDFs — fully dynamic extraction, no company-specific hardcoding.</p>
        </div>
    """, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown("### 📋 About NL-33")
        st.markdown("""
        **NL-33: Reinsurance Ceded Details**

        **5 Output Rows per company:**
        - 01 · Number of Reinsurers
        - 02 · Proportional Premium Ceded
        - 03 · Non-Proportional Premium Ceded
        - 04 · Facultative Premium Ceded
        - 05 · Premium Ceded % of Total

        **17 Output Data Columns (M–AC):**

        *Outside India (M–R):*
        AAA+, AA, A, BBB, <BBB, Total(A)

        *Within India (S–AB):*
        Ind.Ins.Co, FRBs, GIC Re,
        Other-V, Terror Pool-W, Ind.Reinsurer-X,
        Valueattics-Y, IIO-Z, Ind.Re.Co-AA,
        Total(B)-AB

        *Grand Total C - AC*

        **Dynamic Extraction Rules:**
        - Column positions detected from headers
          with positional fallback
        - Within India rows classified by label
          semantics + position + context
        - "Indian Reinsurer" standalone → col V
        - "IIO" first occurrence → col V,
          subsequent → col Z
        - Sub-items inside "Other" group →
          specific cols by label
        - No hardcoded per-company overrides
        """)
        st.divider()
        _cfg_out = (os.path.dirname(pipeline_cfg.get("master_sheet_path", ""))
                    or AUTO_SAVE_OUTPUT_FOLDER)
        st.code(f"📂 Input:\n{pipeline_cfg.get('base_path', PDF_INPUT_FOLDER)}\n\n💾 Output:\n{_cfg_out}")

    st.markdown('<div class="feature-card"><span class="step-badge">1</span>'
                '<b>Folder &amp; Period Settings</b></div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        # ── NEW: default from config ──────────────────────────────
        input_folder  = st.text_input("📂 PDF Input Folder",   value=pipeline_cfg.get("base_path", PDF_INPUT_FOLDER))
    with c2:
        _master       = pipeline_cfg.get("master_sheet_path", "")
        _out_default  = os.path.dirname(_master) if _master else AUTO_SAVE_OUTPUT_FOLDER
        output_folder = st.text_input("💾 Output Save Folder", value=_out_default)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _q_opts   = ["Q1", "Q2", "Q3", "Q4"]
        _qs_cfg   = pipeline_cfg.get("quarters", [pipeline_cfg.get("quarter", "Q3")])
        _q_def    = _qs_cfg[-1] if _qs_cfg else "Q3"
        _q_idx    = _q_opts.index(_q_def) if _q_def in _q_opts else 2
        quarter   = st.selectbox("Quarter", _q_opts, index=_q_idx)
    with c2:
        _qi_opts      = ["Upto the Quarter", "For the Quarter"]
        _qi_def       = pipeline_cfg.get("quarter_info", "Upto the Quarter")
        _qi_idx       = _qi_opts.index(_qi_def) if _qi_def in _qi_opts else 0
        quarter_info  = st.selectbox("Quarter Info", _qi_opts, index=_qi_idx)
    with c3:
        _fy_cfg  = pipeline_cfg.get("fiscal_years", [])
        _yr_def  = int(str(_fy_cfg[-1])[2:]) if _fy_cfg else int(pipeline_cfg.get("year", 2025))
        year     = st.number_input("Year", 2000, 2100, _yr_def, step=1)
    with c4:
        _yi_opts   = ["Current Year", "Previous Year", "YTD"]
        _yi_def    = pipeline_cfg.get("year_info", "Current Year")
        _yi_idx    = _yi_opts.index(_yi_def) if _yi_def in _yi_opts else 0
        year_info  = st.selectbox("Year Info", _yi_opts, index=_yi_idx)

    st.divider()

    st.markdown('<div class="feature-card"><span class="step-badge">2</span>'
                '<b>Load PDF Files</b></div>', unsafe_allow_html=True)
    use_upload = st.checkbox("📤 Use manual file upload instead of folder scan", value=False)
    pdf_files: list = []

    if use_upload:
        ups = st.file_uploader("Drop NL-33 PDFs", type=["pdf"], accept_multiple_files=True)
        if ups:
            pdf_files = [(None, u.name, u.read()) for u in ups]
    else:
        if st.button("🔍 Scan Folder for PDFs", use_container_width=True):
            scanned, err = scan_pdf_folder(input_folder)
            if err:
                st.error(err)
            else:
                st.session_state["nl33_scanned"] = scanned
                st.success(f"✅ Found {len(scanned)} PDF(s) in `{input_folder}`")
        if "nl33_scanned" in st.session_state:
            pdf_files = st.session_state["nl33_scanned"]
            st.info(f"📁 {len(pdf_files)} file(s) ready")

    st.divider()
    if not pdf_files:
        st.info("👆 Scan a folder or upload PDFs to continue.")
        return

    st.markdown(f'<div class="feature-card"><span class="step-badge">3</span>'
                f'<b>Company Assignment — {len(pdf_files)} file(s)</b></div>',
                unsafe_allow_html=True)

    file_configs = []
    for i, (fpath, fname, fbytes) in enumerate(pdf_files):
        det_key  = detect_company(fname, fbytes)
        det_meta = get_company_meta(det_key) if det_key else None

        with st.container():
            st.markdown("<div class='file-card'>", unsafe_allow_html=True)
            ca, cb, cc = st.columns([3, 3, 2])
            with ca:
                st.markdown(f"**📄 {fname}**")
                if fpath:
                    st.caption(f"📂 `{fpath}`")
                if det_key:
                    via = "filename" if detect_company_from_filename(fname) else "PDF text"
                    st.caption(f"✅ Detected via **{via}**: **{det_meta[0]}**")
                else:
                    st.caption("⚠️ Could not auto-detect — select manually")
                # ── NEW: flag consolidated files visually ─────────
                _consol_pats = pipeline_cfg.get("consolidated_filename_patterns", ["Consolidated"])
                if _is_consolidated_pdf(fname, _consol_pats):
                    st.caption("📦 **Consolidated PDF** — NL-33 section will be auto-detected")
                # ── END NEW ───────────────────────────────────────
            with cb:
                det_disp = next((d for d, k in DISPLAY_TO_KEY.items() if k == det_key), None)
                def_idx  = (COMPANY_DISPLAY_NAMES.index(det_disp)
                             if det_disp and det_disp in COMPANY_DISPLAY_NAMES else 0)
                sel = st.selectbox(
                    "Company", COMPANY_DISPLAY_NAMES, index=def_idx,
                    key=f"nl33_co_{i}", label_visibility="collapsed",
                )
            with cc:
                sel_meta = get_company_meta(DISPLAY_TO_KEY[sel])
                st.caption(f"Code: `{sel_meta[1]}`")
                st.caption(f"Sector: `{sel_meta[2]}`")
            st.markdown("</div>", unsafe_allow_html=True)

        file_configs.append({
            "fname":              fname,
            "fbytes":             fbytes,
            "company_key":        DISPLAY_TO_KEY.get(sel, ""),
            "company_name":       sel_meta[0],
            "company_code":       sel_meta[1],
            "sector":             sel_meta[2],
            "industry_competitors": sel_meta[3],
            "gi_companies_type":  sel_meta[4],
        })

    st.divider()

    st.markdown('<div class="feature-card"><span class="step-badge">4</span>'
                '<b>Extract &amp; Save</b></div>', unsafe_allow_html=True)

    if st.button("🚀 Extract All Files & Auto-Save", type="primary", use_container_width=True):
        results, errors, warnings_list = [], [], []
        prog = st.progress(0, text="Starting extraction…")

        # ── NEW: pull consolidated settings from config ───────────
        _consol_mode     = pipeline_cfg.get("consolidated_mode", "dynamic")
        _consol_patterns = pipeline_cfg.get("consolidated_filename_patterns", ["Consolidated"])
        _nl33_kws        = pipeline_cfg.get("nl33_keywords", [
            "NL-33", "NL33", "REINSURANCE CEDED", "PROPORTIONAL",
            "FACULTATIVE", "OUTSIDE INDIA", "WITHIN INDIA",
        ])
        _nl33_min        = int(pipeline_cfg.get("nl33_keyword_min_matches", 3))
        _nl33_overrides  = pipeline_cfg.get("nl33_page_overrides") or {}

        # Redundancy filter: build the set of company keys that already
        # have an individual (non-consolidated) PDF in this batch.
        # If a consolidated binder covers the same company, it is skipped.
        _individual_keys: set[str] = {
            fc["company_key"]
            for fc in file_configs
            if fc["company_key"] and not _is_consolidated_pdf(fc["fname"], _consol_patterns)
        }
        # ── END NEW ───────────────────────────────────────────────

        for i, cfg in enumerate(file_configs):
            prog.progress(
                i / len(file_configs),
                text=f"Processing {i+1}/{len(file_configs)}: {cfg['fname']}",
            )
            try:
                # ── NEW: consolidated gating ──────────────────────
                _is_consol = _is_consolidated_pdf(cfg["fname"], _consol_patterns)

                # 1. Redundancy filter — individual PDF already present
                if _is_consol and cfg["company_key"] in _individual_keys:
                    warnings_list.append(
                        f"⏭️ **{cfg['fname']}** skipped — an individual PDF already "
                        f"exists for **{cfg['company_name']}**. "
                        "Individual files always take priority."
                    )
                    continue

                # 2. consolidated_mode: skip
                if _is_consol and _consol_mode == "skip":
                    warnings_list.append(
                        f"⏭️ **{cfg['fname']}** skipped "
                        "(consolidated_mode is set to **skip** in config)."
                    )
                    continue

                # 3. consolidated_mode: dynamic — slice out NL-33 section
                pdf_bytes_to_use = cfg["fbytes"]
                if _is_consol and _consol_mode == "dynamic":
                    override = _nl33_overrides.get(cfg["company_key"])
                    if override:
                        # Manual page override (1-indexed in config → 0-indexed here)
                        s = int(override.get("start", 1)) - 1
                        e = int(override.get("end", s + 1)) - 1
                        pdf_bytes_to_use = _slice_pdf_bytes(cfg["fbytes"], s, e)
                        warnings_list.append(
                            f"ℹ️ **{cfg['fname']}** — using manual page override "
                            f"(pages {s+1}–{e+1}) for **{cfg['company_name']}**."
                        )
                    else:
                        section_range = _find_nl33_section_pages(
                            cfg["fbytes"], _nl33_kws, _nl33_min
                        )
                        if section_range:
                            s, e = section_range
                            pdf_bytes_to_use = _slice_pdf_bytes(cfg["fbytes"], s, e)
                        else:
                            warnings_list.append(
                                f"⚠️ **{cfg['fname']}** — could not auto-detect NL-33 "
                                "section in consolidated PDF. "
                                "Attempting full-file extraction as fallback."
                            )
                # ── END NEW ───────────────────────────────────────

                data   = extract_from_pdf(pdf_bytes_to_use, cfg["company_key"])
                filled = _count_vals(data) if data else 0

                if filled == 0:
                    warnings_list.append(
                        f"⚠️ **{cfg['fname']}** — No data extracted. "
                        "PDF may use an unusual layout — manual review recommended."
                    )
                elif filled < 5:
                    warnings_list.append(
                        f"ℹ️ **{cfg['fname']}** — Only {filled} value(s) found. "
                        "Partial extraction — manual review recommended."
                    )

                results.append({
                    "filename":             cfg["fname"],
                    "data":                 data or {},
                    "company_name":         cfg["company_name"],
                    "company_code":         cfg["company_code"],
                    "quarter":              quarter,
                    "quarter_info":         quarter_info,
                    "year":                 int(year),
                    "year_info":            year_info,
                    "sector":               cfg["sector"],
                    "industry_competitors": cfg["industry_competitors"],
                    "gi_companies_type":    cfg["gi_companies_type"],
                })
            except Exception as e:
                errors.append(f"❌ **{cfg['fname']}** — Error: {e}")

        prog.progress(1.0, text="Extraction complete!")

        fn_con  = f"NL33_Master_{quarter}_{int(year)}.xlsx"
        con_buf = build_consolidated_excel(results, stats={"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)})
        validation_csv_path = str(Path(output_folder) / f"NL33_validation_report_{quarter}_{int(year)}.csv")
        validation_rows = build_nl33_validation_rows(results)
        write_nl33_validation_report_csv(validation_rows, validation_csv_path)
        try:
            sp = auto_save_excel(io.BytesIO(con_buf.getvalue()), fn_con, output_folder)
            append_nl33_validation_sheets_from_csv(sp, validation_csv_path, stats={"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)})
            st.markdown(f'<div class="save-box">💾 <b>Saved:</b> <code>{sp}</code></div>',
                        unsafe_allow_html=True)
            con_buf = io.BytesIO(Path(sp).read_bytes())
            con_buf.seek(0)
        except Exception as e:
            st.warning(f"⚠️ Auto-save failed: {e}")
            con_buf.seek(0)

        con_buf.seek(0)
        st.download_button(
            "📥 Download Master Excel", con_buf, fn_con,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        if results:
            st.markdown("#### 🔍 Extraction Preview")
            for r in results:
                if not r["data"]:
                    continue
                n_vals = _count_vals(r["data"])
                with st.expander(
                    f"📄 {r['company_name']} ({r['company_code']}) — {n_vals} values extracted"
                ):
                    row_labels = [d[1] for d in ROW_TYPE_DEFS]
                    preview_rows = []
                    for rt_idx, rl in enumerate(row_labels):
                        row_d = {"Row Type": rl}
                        for dc_key in DATA_COLUMNS:
                            lbl = dc_key.replace("_", " ")
                            if dc_key in r["data"] and rt_idx < len(r["data"][dc_key]):
                                row_d[lbl] = r["data"][dc_key][rt_idx]
                            else:
                                row_d[lbl] = None
                        preview_rows.append(row_d)
                    st.dataframe(pd.DataFrame(preview_rows), use_container_width=True)

        if warnings_list:
            st.markdown("#### ⚠️ Warnings")
            for w in warnings_list:
                st.warning(w)
        if errors:
            st.markdown("#### ❌ Errors")
            for e in errors:
                st.error(e)

    else:
        st.info(f"👆 {len(pdf_files)} file(s) ready. Click **Extract All Files & Auto-Save**.")


# ══════════════════════════════════════════════════════════════════
#  PROCESSED LOG  — tracks extraction state across runs
#
#  Structure (keyed by canonical company key):
#  {
#    "hdfc": {
#      "filename":             "HDFCERGO_NL33_Q3.pdf",
#      "status":               "success" | "partial" | "failed" | "error",
#      "extracted_at":         "2025-04-24 10:30:00",
#      "values_extracted":     25,
#      "source_type":          "individual" | "consolidated_slice",
#      "quarter":              "Q3",
#      "quarter_info":         "Upto the Quarter",
#      "year":                 2025,
#      "year_info":            "Current Year",
#      "company_name":         "HDFCERGO",
#      "company_code":         "03-HDFCERGO",
#      "sector":               "Private Sector Insurers",
#      "industry_competitors": "Top 5 Private Players",
#      "gi_companies_type":    "GI Company",
#      "data":                 { ... extracted dict ... }
#    }
#  }
# ══════════════════════════════════════════════════════════════════

def _load_processed_log(log_path: str) -> dict:
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _save_processed_log(log_path: str, log: dict) -> None:
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, indent=2, default=str)


def _results_from_log(log: dict, quarter: str, year: int,
                      quarter_info: str, year_info: str) -> list:
    """
    Reconstruct full result dicts from every successful/partial log entry
    that matches the current quarter+year.  Used to rebuild the Excel from
    the log without re-reading any PDFs.
    """
    results = []
    for _key, entry in log.items():
        if (entry.get("status") in ("success", "partial") and
                entry.get("quarter") == quarter and
                entry.get("year") == year and
                entry.get("data")):
            results.append({
                "filename":             entry.get("filename", ""),
                "data":                 entry["data"],
                "company_name":         entry.get("company_name", ""),
                "company_code":         entry.get("company_code", ""),
                "quarter":              quarter,
                "quarter_info":         quarter_info,
                "year":                 year,
                "year_info":            year_info,
                "sector":               entry.get("sector", ""),
                "industry_competitors": entry.get("industry_competitors", ""),
                "gi_companies_type":    entry.get("gi_companies_type", ""),
            })
    return results


def _write_master_excel(master_path: str, all_results: list,
                        quarter: str, year: int, stats: dict = None) -> None:
    """
    Build a fresh master Excel from all_results and save to master_path.
    Overwrites any existing file.
    """
    buf = build_consolidated_excel(all_results, stats=stats)
    buf.seek(0)
    with open(master_path, "wb") as f:
        f.write(buf.read())

    # Rebuild validation sheets
    tmp_csv = master_path.replace(".xlsx", "_validation_tmp.csv")
    v_rows  = build_nl33_validation_rows(all_results)
    write_nl33_validation_report_csv(v_rows, tmp_csv)
    append_nl33_validation_sheets_from_csv(master_path, tmp_csv, stats=stats)
    try:
        Path(tmp_csv).unlink()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════
#  CLI HELPERS
# ══════════════════════════════════════════════════════════════════

def _scan_pdfs_for_cli(folder_path: str, consol_patterns: list) -> list:
    """
    Scan folder for PDFs and return lightweight metadata dicts.
    Bytes are NOT read here — only on actual extraction.
    """
    folder = Path(folder_path)
    if not folder.exists():
        return []
    return [
        {
            "path":            str(p),
            "fname":           p.name,
            "is_consolidated": _is_consolidated_pdf(p.name, consol_patterns),
        }
        for p in sorted(folder.glob("*.pdf"))
    ]


def _apply_cli_redundancy_filter(file_metas: list) -> tuple:
    """
    Returns (to_process, redundant).
    If a company has an individual file, any consolidated file for the same
    company is moved to the redundant list.
    Filename-only detection used here (no bytes read).
    """
    individual_keys: set = set()
    for fm in file_metas:
        if not fm["is_consolidated"]:
            key = detect_company_from_filename(fm["fname"])
            if key:
                individual_keys.add(key)

    to_process, redundant = [], []
    for fm in file_metas:
        if fm["is_consolidated"]:
            key = detect_company_from_filename(fm["fname"])
            if key and key in individual_keys:
                redundant.append(fm)
                continue
        to_process.append(fm)
    return to_process, redundant


def _running_in_streamlit() -> bool:
    """Detect whether the script is being executed by the Streamlit runtime."""
    import importlib
    import logging as _lg
    _ctx_log = _lg.getLogger("streamlit.runtime.scriptrunner_utils.script_run_context")
    _saved = _ctx_log.level
    _ctx_log.setLevel(_lg.CRITICAL)
    try:
        # Try known Streamlit locations across versions without static imports
        # so linters do not flag deprecated/non-existent module paths.
        candidates = (
            ("streamlit.runtime.scriptrunner", "get_script_run_ctx"),
            ("streamlit.scriptrunner.script_run_context", "get_script_run_ctx"),
            ("streamlit.script_run_context", "get_script_run_ctx"),
        )
        for module_name, attr_name in candidates:
            try:
                mod = importlib.import_module(module_name)
                getter = getattr(mod, attr_name, None)
                if getter:
                    return getter() is not None
            except Exception:
                continue
        return False
    finally:
        _ctx_log.setLevel(_saved)


# ══════════════════════════════════════════════════════════════════
#  ENTRYPOINT  (CLI entry point is in pipeline.py)
# ══════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import logging as _log_guard
    _st_guard = _log_guard.getLogger("streamlit")
    _st_guard.setLevel(_log_guard.CRITICAL)
    _is_streamlit = _running_in_streamlit()
    _st_guard.setLevel(_log_guard.WARNING)
    if _is_streamlit:
        main()
    else:
        import pipeline as _pipeline
        _pipeline.main()



