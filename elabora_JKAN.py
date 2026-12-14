"""
elabora_JKAN.py — Estrae le card dalle Kanban in un export MIRO

Legge un export CSV di una board MIRO, individua tutte le sezioni Kanban
e produce un file Excel con una riga per card (espansa per tag temporali in Description).

Utilizzo:
    python elabora_JKAN.py [input.csv]
    python elabora_JKAN.py -h

Parametri:
    input.csv   (opzionale) Export CSV di una board MIRO da elaborare.
                Default: 2026-06-06-WIP.csv nella cartella dello script.
                Accetta percorso relativo o assoluto.

Output:
    File .xlsx con stesso nome e percorso del CSV di input.
    <input>.docx e <input>-Barison.docx — documento Word/Google per acronimo (dati exportData;
        la variante -Barison omesso il campo Inizio Attivita').
    Fogli: data-all, exportData (colonne ridotte; esclusi Status Abandoned / new - to be verified / POC 10 / delayed to 2027;
        col. A = solo nome acronimo;
        tag Inizio Attività, Production/Produzione, Done in TAG Temporali; svuota e rimuove
        righe tag Waiting/Assignee/Working/Fix/Timeout-done/prod/Rework/Nota/NotaB — totali Rework/Fix
        restano sulle colonne consolidate; in fondo Inizio Attivita', Done/Rilascio, Produzione,
        Rework e Fix), data-export,
        time-Waiting, stat, email-mittenti (grafici
        mail/mittente per acronimo), storico (dbJKAN.csv).
    dbJKAN.csv — storico snapshot colonne Kanban (cartella dello script).
    <input>.html — report Scrum/Kanban (stesso percorso del .xlsx prodotto);
        grafici email per acronimo/settimana e, prima dello storico, un grafico per
        acronimo con email per settimana ISO (2026-W12 … corrente; esclusi mittenti
        in ignora.addr / other.addr, senza indirizzi in grafico).
    <input>-baseline-JBoss.html — report sintetico innalzamento baseline JBoss
        (riepilogo acronimi per colonna, Done e Produzione, CFD, colonne Kanban,
        burnup, WIP).
    Le righe Description con prefisso "#" generano sotto-righe da colonna X (TAG Temporali);
    A–R (+ Description in AA) sono merge verticali per Title, con bordo rosso pastello per card.
    K (InizioLavorazione(gg)): giorni dal tag "# Inizio Attivita'" a oggi, se presente.
    K–R: coppie (gg)/(hh) per Waiting, Working, Rework e Fix — prima giorni, poi ore; valori calcolati (niente formule Excel).
    L (Totale Waiting (hh)): somma col. Delta ore (Y) per tag "# Waiting -".
    K (Totale Waiting (gg)): ore Waiting / 8.
    N (Totale Working (hh)): somma col. Y per tag "# Working -".
    M (Totale Working (gg)): ore Working / 8. P–Q Rework/Fix (gg da ore/8, hh da somma col. Y).
    S (% Stimato / Lavorato (gg)): (Totale Lavorate (hh) / Ore Stimate) × 100; fasce colore.
    T (Totale Lavorate (gg)): ore lavorate totali / 8 (merge per card).
    U (Totale Lavorate (hh)): somma Working + Rework + Fix (hh); acqua marina.
    V (Timeout Done (gg)): giorni solari dal tag "# Timeout-done …" a oggi; errori → 999999; colori soglia.
    W (Timeout Prod (gg)): come V ma dal tag "# Timeout-prod …".
    X (TAG Temporali): testo del tag per riga (# Timeout-done/prod, # Nota e # NotaB inclusi, senza ore in col. Z);
        giallo pastello per '# Nota - <data> -'; rosso pastello per '# NotaB - <data> -' o segnalato nel log.
    Y (Delta Giorni): Delta ore (Z) / 8 per riga tag (valore, non formula).
    Z (Delta ore): ore per riga tag (# Waiting/Working/Fix/Rework);
        sfondo rosso pastello se ultimo tag operativo è # Waiting e ore ≥ 56 (# Nota/# NotaB finali escluse).
    AA (Delta Giorni): Delta ore (card) / 8, solo se Status è Acronimi Done.
    AB (Delta ore): Ore Stimate (G) − Totale Lavorate (hh) (U), solo se Status è Acronimi Done.
    G (Giornate Stimate): valore numerico dal tag "# Estimate" in Description; sfondo grigio leggibile.
    H (Ore Stimate): Giornate Stimate (col. G) × 8; sfondo acqua marina pastello.
    Colonna W (Totale Lavorate (hh)): sfondo acqua marina pastello.
    Giornate lavorative (lun-ven); nei tag a due date inizio incluso, fine esclusa;
    se manca la 2ª data si usa oggi (incluso), eccetto tag Done.
"""

import argparse
import csv
import html
import json
import math
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from xml.sax.saxutils import escape as xml_escape
from datetime import date, datetime, timedelta

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
VENV_DIR = os.path.join(SCRIPT_DIR, "venv")
DATA_DIR = os.path.join(VENV_DIR, "Data")
EMAIL_EXPORT_SUBDIR = "Email"
EMAIL_LST_FILENAME = "email.lst"
EMAIL_ADDR_ESCLUSIONE_FILES = ("ignora.addr", "other.addr")
EMAIL_EXPORT_BLOCK_DELIM = "=================================================="
EMAIL_MITTENTE_IN_TESTO_RE = re.compile(r"[\w.+-]+@[\w.-]+\.\w+", re.IGNORECASE)
EMAIL_CHART_ACRONIMI_PER_GRAFICO = 10
EMAIL_CHART_NUM_GRAFICI = 3
EMAIL_EXCEL_WEEK_START_YEAR = 2026
EMAIL_EXCEL_WEEK_START_WEEK = 12
EMAIL_MITTENTI_SHEET = "email-mittenti"
STORICO_SHEET = "storico"
EMAIL_CHART_PALETTE = [
    "#1a56db",
    "#10b981",
    "#f59e0b",
    "#8b5cf6",
    "#ef4444",
    "#06b6d4",
    "#ec4899",
    "#84cc16",
    "#6366f1",
    "#14b8a6",
    "#f97316",
    "#64748b",
]
EMAIL_OGGETTO_ACRONIMO_PIPE_RE = re.compile(
    r"\|\s*([A-Z0-9][A-Z0-9\-]*)\s*\(",
    re.IGNORECASE,
)
EMAIL_DATA_HEAD_RE = re.compile(
    r"^([A-Za-z]{3}\s+[A-Za-z]{3}\s+\d{1,2}\s+\d{4})"
)
DB_JKAN_CSV = os.path.join(SCRIPT_DIR, "dbJKAN.csv")
DATA_IN_FILENAME_RE = re.compile(r"(\d{4})[-/](\d{2})[-/](\d{2})")
SCOPE_TOTALE_CARD = 30
KANBAN_SNAPSHOT_COLS = [
    "Under analysis",
    "backlog",
    "in progress",
    "waiting for fab.",
    "Fab test in progress",
    "Acronimi done",
]
KANBAN_DISPLAY_LABELS = {
    "Under analysis": "Under analysis",
    "backlog": "Backlog",
    "in progress": "In progress",
    "waiting for fab.": "Waiting for fabric",
    "Fab test in progress": "Fab. Test in progress",
    "Acronimi done": "Acronimi Done",
}
KANBAN_CHART_COLORS = {
    "Under analysis": "#6366f1",
    "backlog": "#94a3b8",
    "in progress": "#1a56db",
    "waiting for fab.": "#fb923c",
    "Fab test in progress": "#8b5cf6",
    "Acronimi done": "#10b981",
}
KANBAN_CHART_FILL = {
    col: f"rgba({int(KANBAN_CHART_COLORS[col][1:3], 16)},{int(KANBAN_CHART_COLORS[col][3:5], 16)},{int(KANBAN_CHART_COLORS[col][5:7], 16)},0.15)"
    for col in KANBAN_SNAPSHOT_COLS
}
PRODUZIONE_CHART_COLOR = "#047857"
PRODUZIONE_CHART_FILL = "rgba(4,120,87,0.15)"
PRODUZIONE_CHART_LABEL = "In Produzione"
DB_JKAN_HEADERS = ["data"] + KANBAN_SNAPSHOT_COLS
WIP_SNAPSHOT_COLS = [
    "in progress",
    "waiting for fab.",
    "Fab test in progress",
]
KANBAN_SNAPSHOT_COLS_LEGACY = {
    "Backlog": "backlog",
    "Waiting": "Under analysis",
    "In Progress": "in progress",
    "Waiting Test": "waiting for fab.",
    "Test in progress": "Fab test in progress",
    "Done": "Acronimi done",
}

KANBAN_COLUMNS = [
    "Title",
    "Description",
    "Status",
    "Assignee",
    "Start Date",
    "End Date",
    "Estimate",
    "Priority",
    "Tags",
]
FIX_TIME_COL = "Fix Time (hh)"
FIX_TIME_GG_COL = "Fix Time (gg)"
GIORNATE_STIMATE_COL = "Giornate Stimate"
ORE_STIMATE_COL = "Ore Stimate"
PERCENT_STIMATO_LAVORATO_COL = "% Stimato / Lavorato (gg)"
TIMEOUT_COL = "Timeout Done (gg)"
TIMEOUT_PROD_COL = "Timeout Prod (gg)"
LEGENDA_TIMEOUT_GIORNI = "Dal Timeout ad oggi"
TIMEOUT_VALORE_ERRATO = 999999
ORE_WAITING_EVIDENZIA_MIN = 56
TOTALE_LAVORATE_GG_COL = "Totale Lavorate (gg)"
TOTALE_LAVORATE_HH_COL = "Totale Lavorate (hh)"
ORE_COL = "Delta ore"
DELTA_GIORNI_RIGA_COL = "Delta Giorni__riga"
TAG_TEMPORALI_COL = "TAG Temporali"
DELTA_ORE_COL = "Delta ore__card"
DELTA_GIORNI_COL = "Delta Giorni__card"
DELTA_GIORNI_TAG_HEADER = "Delta Giorni"
DELTA_ORE_CARD_HEADER = "Ore Stimate − Lavorate"
DELTA_CARD_LEGEND_RIGA2 = "Solo Acronimi Done"
DELTA_GIORNI_CARD_HEADER = DELTA_ORE_CARD_HEADER.replace("Ore", "Giorni", 1)
INIZIO_LAVORAZIONE_COL = "InizioLavorazione(gg)"
TOTALE_WAITING_HH_COL = "Totale Waiting (hh)"
TOTALE_WAITING_COL = "Totale Waiting (gg)"
TOTALE_WORKING_HH_COL = "Totale Working (hh)"
TOTALE_WORKING_COL = "Totale Working (gg)"
REWORK_TIME_COL = "Rework Time (hh)"
REWORK_TIME_GG_COL = "Rework Time (gg)"
OUTPUT_SHEET = "data-all"
EXPORT_DATA_SHEET = "exportData"
EXPORT_DATA_STATUS_ESCLUSI = frozenset(
    {
        "Abandoned",
        "new - to be verified",
        "POC 10",
        "delayed to 2027",
    }
)
EXPORT_DATA_DOC_EXT = ".docx"
EXPORT_DATA_DOC_TITOLO_BASE = "Innalzamento baseline JBoss-JBoss - "
EXPORT_DATA_FIRST_ROW = 2
DOCX_TAB_INDENT_DXA = 567
DOCX_TAB_VALUE_DXA = 4800
DOCX_TAB_STEP_DXA = 720
DOCX_NOTE_RIGHE_TABS = 5
DATA_EXPORT_SHEET = "data-export"
TIME_WAITING_SHEET = "time-Waiting"
STATUS_ORDINE_DATA_ALL = [
    "Acronimi Done",
    "Fab. Test in progress",
    "in progress",
    "Waiting for fab.",
    "Backlog",
    "POC",
    "Abandoned",
]
COLONNE_EXPORT = ["Title", "Status", "Start Date", "End Date", "Tags"]
EXPORT_COL_LAST = 5  # E: Tags
STATUS_ESCLUSI_EXPORT = frozenset(
    {
        "Attività nuove",
        "Attività in Backlog",
        "Attività in Progress",
        "Attività Complete",
        "Attività Abbandonate",
    }
)
STAT_SHEET = "stat"
CENTER_COLS = {
    2,
    3,
    6,
    7,
    9,
    10,
    11,
    12,
    13,
    14,
    15,
    16,
    17,
    18,
    19,
    20,
    21,
    22,
    23,
    25,
    26,
    27,
    28,
}
COL_STATUS = 2  # B — Status MIRO
COL_GIORNATE_STIMATE = 6  # F — giorni da tag # Estimate
COL_ORE_STIMATE = 7  # G — Giornate Stimate × 8
COL_TAGS_ORIG = 9  # I
DATA_HEADER_ROW = 1
DATA_LEGEND_ROW = 2
DATA_FIRST_ROW = 3
COL_END_DATE = 5  # E — End Date (non usato in calcoli)
COL_PRIORITY = 8  # H — Priority (non usato in calcoli)
COL_INIZIO_LAVORAZIONE = 10  # J
COL_TOTALE_WAITING = 11  # K — gg
COL_TOTALE_WAITING_HH = 12  # L — hh
COL_TOTALE_WORKING = 13  # M — gg
COL_TOTALE_WORKING_HH = 14  # N — hh
COL_REWORK_TIME_GG = 15  # O — gg
COL_REWORK_TIME = 16  # P — hh
COL_FIX_TIME_GG = 17  # Q — gg
COL_FIX_TIME = 18  # R — hh
COL_PERCENT_STIMATO_LAVORATO = 19  # S
COL_CARD_END = 18  # A–R: dati card (merge verticali per Title; Description in fondo)
COL_GIORNI = 20  # T — Totale Lavorate (gg)
COL_TOTALE_ORE = 21  # U — Totale Lavorate (hh)
COL_TIMEOUT = 22  # V — Timeout Done (gg)
COL_TIMEOUT_PROD = 23  # W — Timeout Prod (gg)
COL_TAG = 24  # X — TAG Temporali
COL_DELTA_GIORNI_TAG = 25  # Y — Delta Giorni (Delta ore / 8) per riga tag
COL_ORE = 26  # Z — Delta ore (ore per riga tag)
COL_DELTA_GIORNI = 27  # AA — Delta Giorni (card, Acronimi Done)
COL_DELTA_ORE = 28  # AB — Delta ore (card, Acronimi Done)
COL_DESCRIPTION = 29  # AC — Description (ultima colonna)
COL_LAST = 29
# Colonne omesse in exportData (decrescente per delete_cols su copia data-all)
EXPORT_DATA_COL_ESCLUSE_SET = frozenset(
    {
        3,
        4,
        5,
        6,
        7,
        8,
        9,
        10,
        11,
        12,
        13,
        14,
        15,
        16,
        17,
        18,
        COL_PERCENT_STIMATO_LAVORATO,
        COL_GIORNI,
        COL_TOTALE_ORE,
        COL_TIMEOUT,
        COL_TIMEOUT_PROD,
        COL_DELTA_GIORNI_TAG,
        COL_ORE,
        COL_DELTA_GIORNI,
        COL_DELTA_ORE,
        COL_DESCRIPTION,
    }
)
EXPORT_DATA_COL_ESCLUSE = tuple(sorted(EXPORT_DATA_COL_ESCLUSE_SET, reverse=True))
EXPORT_DATA_COL_ANCHOR_FOGLIO = COL_TAG
# Colonne consolidate su # Inizio Attività (solo quelle ancora presenti nel foglio)
EXPORT_DATA_COLONNE_CONSOLIDA = tuple(
    col for col in range(1, COL_TAG + 1) if col not in EXPORT_DATA_COL_ESCLUSE_SET
)
PASTEL_RED_BORDER = Side(style="medium", color="E8A0A0")
PASTEL_GREEN_FILL = PatternFill(fill_type="solid", fgColor="D9EAD3")
PASTEL_RED_FILL = PatternFill(fill_type="solid", fgColor="FFEBEE")
PASTEL_YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFFDE7")
PASTEL_GRAY_FILL = PatternFill(fill_type="solid", fgColor="E8E8E8")
PASTEL_BLUE_FILL = PatternFill(fill_type="solid", fgColor="D6EAF8")
PASTEL_AQUA_MARINE_FILL = PatternFill(fill_type="solid", fgColor="B2DFDB")
EXPORT_BRIGHT_GREEN_FILL = PatternFill(fill_type="solid", fgColor="81C784")
BRIGHT_RED_FILL = PatternFill(fill_type="solid", fgColor="E53935")
EXPORT_BLUE_BORDER = Side(style="medium", color="2563EB")
EXPORT_COL_DIVIDER = Side(style="thin", color="93C5FD")
EXPORT_STATUS_FILLS = {
    "abandoned": PASTEL_GRAY_FILL,
    "fab. test in progress": PASTEL_YELLOW_FILL,
    "under analysis": PASTEL_RED_FILL,
    "in progress": PASTEL_GREEN_FILL,
    "backlog": PASTEL_BLUE_FILL,
    "acronimi done": EXPORT_BRIGHT_GREEN_FILL,
}
DATE_IN_TAG_RE = re.compile(
    r"(\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}-\d{1,2}-\d{2,4})"
)
ESTIMATE_TAG_RE = re.compile(
    r"^#\s*Estimate\s*[:-]?\s*([\d.,]+)",
    re.IGNORECASE,
)
INIZIO_ATTIVITA_TAG_RE = re.compile(
    r"^#\s*Inizio\s+Attivit[aà]'?\s*-\s*",
    re.IGNORECASE,
)
PRODUCTION_TAG_RE = re.compile(
    r"^#\s*(?:Production|Produzione)\s*-\s*",
    re.IGNORECASE,
)
RILASCIO_TAG_RE = re.compile(r"^#\s*Rilascio\s*-\s*", re.IGNORECASE)
EXPORT_DATA_COL_INIZIO_ATTIVITA = "Inizio Attivita'"
EXPORT_DATA_COL_RILASCIO = "Rilascio"
EXPORT_DATA_COL_DONE_RILASCIO = "Done/Rilascio"
EXPORT_DATA_COL_PRODUZIONE = "Produzione"
DOCX_CAMPI_SEMPRE_RIGA = frozenset(
    {EXPORT_DATA_COL_RILASCIO, EXPORT_DATA_COL_PRODUZIONE}
)
DOCX_CAMPI_VALORE_VUOTO_DOC = frozenset()
DOCX_CAMPI_ORDINE_DOC = (
    "Status",
    EXPORT_DATA_COL_INIZIO_ATTIVITA,
    EXPORT_DATA_COL_RILASCIO,
    EXPORT_DATA_COL_DONE_RILASCIO,
    EXPORT_DATA_COL_PRODUZIONE,
    "Note",
)
DOCX_CAMPI_ORDINE_DOC_BARISON = tuple(
    c for c in DOCX_CAMPI_ORDINE_DOC if c != EXPORT_DATA_COL_INIZIO_ATTIVITA
)
EXPORT_DATA_DOC_SUFFIX_BARISON = "-Barison"
EXPORT_DATA_COL_REWORK = "Rework"
EXPORT_DATA_COL_FIX = "Fix"
EXPORT_DATA_ASTERISCO_TIMEOUT = "*"
DONE_TAG_RE = re.compile(r"^#\s*Done\b", re.IGNORECASE)
WAITING_TAG_RE = re.compile(
    r"^#\s*Waiting\s*-\s*",
    re.IGNORECASE,
)
WORKING_TAG_RE = re.compile(
    r"^#\s*Working\s*-\s*",
    re.IGNORECASE,
)
FIX_TAG_RE = re.compile(
    r"^#\s*Fix\b",
    re.IGNORECASE,
)
REWORK_TAG_RE = re.compile(
    r"^#\s*Rework\b",
    re.IGNORECASE,
)
TIMEOUT_DONE_TAG_RE = re.compile(
    r"^#\s*Timeout-done\b",
    re.IGNORECASE,
)
TIMEOUT_PROD_TAG_RE = re.compile(
    r"^#\s*Timeout-prod\b",
    re.IGNORECASE,
)
TAG_DUE_DATE_PREFIXES = ("Working", "Waiting", "Assignee")
TAG_DUE_DATE_PREFIX_RE = re.compile(
    r"^#\s*(" + "|".join(TAG_DUE_DATE_PREFIXES) + r")\s*-\s*",
    re.IGNORECASE,
)
TAG_DUE_DATE_STRUCTURE_RE = re.compile(
    r"^#\s*(?P<tag>" + "|".join(TAG_DUE_DATE_PREFIXES) + r")\s*-\s*"
    r"(?P<data1>\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})\s*-\s*"
    r"(?:(?P<data2>\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})\s*-\s*"
    r"|-\s*)"
    r"(?P<commento>.*)$",
    re.IGNORECASE,
)
TAG_ORE_DATE = r"\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2}"
NOTA_TAG_RE = re.compile(
    r"^#\s*Nota\s*-\s*"
    rf"(?P<data1>{TAG_ORE_DATE})\s*-\s*",
    re.IGNORECASE,
)
NOTA_RIGA_RE = re.compile(r"^#\s*Nota\b", re.IGNORECASE)
NOTAB_TAG_RE = re.compile(
    r"^#\s*NotaB\s*-\s*"
    rf"(?P<data1>{TAG_ORE_DATE})\s*-\s*",
    re.IGNORECASE,
)
NOTAB_RIGA_RE = re.compile(r"^#\s*NotaB\b", re.IGNORECASE)
TAG_ORE_STRUCTURE_RE = re.compile(
    r"^#\s*(?P<tag>Waiting|Working|Fix|Rework)\s*-\s*"
    rf"(?P<data1>{TAG_ORE_DATE})\s*-\s*"
    rf"(?:(?P<data2>{TAG_ORE_DATE})\s*-\s*|-\s*)"
    r"(?:\+\s*(?P<ore_extra>\d+(?:[.,]\d+)?)\s*h?\s*-\s*)?"
    r"(?P<commento>.*)$",
    re.IGNORECASE,
)
TAG_ORE_COMMENTO_NUMERO_SENZA_PLUS_RE = re.compile(
    r"^\d+(?:[.,]\d+)?(?:\s*h\b)?(?:\s|$)",
    re.IGNORECASE,
)

_TAG_SINTASSI_ERRATA = set()


def reset_tag_sintassi_errata():
    """Azzera l'elenco tag segnalati come non conformi nel log della run corrente."""
    _TAG_SINTASSI_ERRATA.clear()


def registra_tag_sintassi_errata(tag):
    testo = str(tag).strip()
    if testo:
        _TAG_SINTASSI_ERRATA.add(testo)


def is_tag_sintassi_errata(tag):
    return str(tag).strip() in _TAG_SINTASSI_ERRATA


def risolvi_percorso(nome_o_path):
    if os.path.isabs(nome_o_path):
        return os.path.normpath(nome_o_path)
    return os.path.normpath(os.path.join(SCRIPT_DIR, nome_o_path))


def risolvi_percorso_input(nome_o_path):
    """Input CSV: assoluto, poi cwd (es. venv/Data), poi script/, poi venv/Data/."""
    if os.path.isabs(nome_o_path):
        return os.path.normpath(nome_o_path)
    for base in (os.getcwd(), SCRIPT_DIR, DATA_DIR):
        path = os.path.normpath(os.path.join(base, nome_o_path))
        if os.path.exists(path):
            return path
    return os.path.normpath(os.path.join(SCRIPT_DIR, nome_o_path))


def percorso_output_da_csv(input_path):
    base, _ = os.path.splitext(input_path)
    return base + ".xlsx"


def percorso_html_da_xlsx(xlsx_path):
    """Report HTML omonimo del file Excel prodotto (.xlsx → .html)."""
    base, _ = os.path.splitext(xlsx_path)
    return base + ".html"


def percorso_html_baseline_jboss_da_xlsx(xlsx_path):
    """Report HTML innalzamento baseline JBoss (.xlsx → -baseline-JBoss.html)."""
    base, _ = os.path.splitext(xlsx_path)
    return base + "-baseline-JBoss.html"


def percorso_export_data_doc_da_xlsx(xlsx_path):
    """Documento Word/Google (import) omonimo dell'Excel (.xlsx → .docx)."""
    base, _ = os.path.splitext(xlsx_path)
    return base + EXPORT_DATA_DOC_EXT


def percorso_export_data_doc_barison_da_xlsx(xlsx_path):
    """Variante -Barison del documento exportData (.xlsx → <base>-Barison.docx)."""
    base, _ = os.path.splitext(xlsx_path)
    return base + EXPORT_DATA_DOC_SUFFIX_BARISON + EXPORT_DATA_DOC_EXT


def normalizza_testo(valore, compatta_spazi=False):
    if valore is None:
        return ""
    testo = str(valore).replace("\xa0", " ").strip()
    if compatta_spazi:
        return re.sub(r"\s+", " ", testo)
    return testo


def is_kanban_header(row):
    if len(row) < len(KANBAN_COLUMNS):
        return False
    return [
        normalizza_testo(c, compatta_spazi=True)
        for c in row[: len(KANBAN_COLUMNS)]
    ] == KANBAN_COLUMNS


def is_card_row(row):
    return len(row) >= len(KANBAN_COLUMNS)


def leggi_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.reader(f))


def estrai_card_kanban(rows):
    """Estrae le card da tutte le sezioni Kanban riconosciute nel CSV."""
    card = []
    sezioni = 0

    for i, row in enumerate(rows):
        if not is_kanban_header(row):
            continue

        sezioni += 1
        for j in range(i + 1, len(rows)):
            data_row = rows[j]
            if is_kanban_header(data_row):
                break
            if not is_card_row(data_row):
                break
            record = {
                col: normalizza_testo(data_row[idx]) if idx < len(data_row) else ""
                for idx, col in enumerate(KANBAN_COLUMNS)
            }
            record["Start Date"] = formatta_data_corta(record.get("Start Date", ""))
            record["End Date"] = formatta_data_corta(record.get("End Date", ""))
            if any(record.values()):
                card.append(record)

    return sezioni, card


def estrai_tag_temporali(description):
    """Restituisce le righe di Description che iniziano con '#'."""
    if not description:
        return []
    tag = []
    for line in str(description).splitlines():
        if line.lstrip().startswith("#"):
            tag.append(line.strip())
    return tag


def is_tag_estimate(tag):
    if not tag:
        return False
    return bool(ESTIMATE_TAG_RE.match(str(tag).strip()))


def is_tag_inizio_attivita(tag):
    if not tag:
        return False
    return bool(INIZIO_ATTIVITA_TAG_RE.match(str(tag).strip()))


def is_tag_production(tag):
    if not tag:
        return False
    return bool(PRODUCTION_TAG_RE.match(str(tag).strip()))


def is_tag_rilascio(tag):
    if not tag:
        return False
    return bool(RILASCIO_TAG_RE.match(str(tag).strip()))


def is_tag_done_temporale(tag):
    """True per righe TAG Temporali '# Done …' (non lo Status MIRO)."""
    if not tag:
        return False
    return bool(DONE_TAG_RE.match(str(tag).strip()))


def _data_prima_in_tag_temporale(tag):
    date = estrai_date_da_tag(tag)
    return date[0] if date else None


def _finestra_attivita_da_tag_righe(tag_righe):
    """Date da '# Inizio Attività' e '# Done' tra i testi TAG Temporali."""
    inizio = None
    done = None
    for tag in tag_righe:
        if not tag:
            continue
        testo = str(tag).strip()
        if is_tag_inizio_attivita(testo):
            data = _data_prima_in_tag_temporale(testo)
            if data:
                inizio = data
        if is_tag_done_temporale(testo):
            data = _data_prima_in_tag_temporale(testo)
            if data:
                done = data
    return inizio, done


def finestre_attivita_da_foglio_data_all(ws, gruppi, riepilogo_acronimi):
    """
    Per acronimo: Status (col. B), titolo card (col. A), date Inizio/Done (col. W).
    """
    acronimi_noti = _acronimi_noti_da_riepilogo(riepilogo_acronimi)
    finestre = {}
    for start, end in gruppi:
        title = ws.cell(row=start, column=1).value
        codice = _acronimo_da_oggetto_email(normalizza_testo(title) or "", acronimi_noti)
        if not codice:
            continue
        tag_righe = [
            ws.cell(row=row, column=COL_TAG).value
            for row in range(start, end + 1)
        ]
        inizio, done = _finestra_attivita_da_tag_righe(tag_righe)
        precedente = finestre.get(codice, {})
        titolo_card = _nome_acronimo_da_title(normalizza_testo(title) or "")
        if titolo_card and not titolo_card.startswith("("):
            precedente["titolo"] = titolo_card
        status = normalizza_testo(ws.cell(row=start, column=COL_STATUS).value)
        if status:
            precedente["status"] = status
        if inizio is not None:
            precedente["inizio"] = inizio
        if done is not None:
            precedente["done"] = done
        finestre[codice] = precedente
    return finestre


def _etichetta_acronimo_grafico_email(acronimo, metadati):
    """Nome acronimo + [Status] da data-all (es. X1DD0-X1PR0 [Acronimi Done])."""
    info = (metadati or {}).get(acronimo, {})
    nome = info.get("titolo") or acronimo
    status = info.get("status")
    if status:
        return f"{nome} [{status}]"
    return nome


def _span_settimane_grafico_email(inizio, done, labels):
    """Indici settimana ISO (labels) per segmento Inizio attività → Done."""
    if not labels:
        return None

    def indice(data):
        if data is None:
            return None
        etichetta = _etichetta_settimana_iso(data)
        if etichetta in labels:
            return labels.index(etichetta)
        return None

    i0 = indice(inizio)
    i1 = indice(done)
    if i0 is None and i1 is None:
        return None
    if i0 is None:
        i0 = i1
    if i1 is None:
        i1 = i0
    if i0 > i1:
        i0, i1 = i1, i0
    return {
        "start_index": i0,
        "end_index": i1,
        "week_start": labels[i0],
        "week_end": labels[i1],
        "inizio": inizio.isoformat() if inizio else None,
        "done": done.isoformat() if done else None,
    }


def _colore_linea_fase_attivita_email(status):
    """
    Colore linea Inizio→Done (grafici email) in base allo Status MIRO (col. B).
    Verde: Acronimi Done; giallo: Fab./Test in progress; nero: in progress / backlog;
    rosso: waiting for fab.
    """
    testo = normalizza_testo(status, compatta_spazi=True).lower()
    if not testo:
        return "#64748b", "64748B"
    if re.search(r"\bacronimi\s*done\b", testo) or testo == "done":
        return "#16a34a", "16A34A"
    if re.search(r"fab\s*test\s*in\s*progress", testo) or re.search(
        r"test\s*in\s*progress", testo
    ):
        return "#eab308", "EAB308"
    if is_attesa_test_o_fab(status) or re.search(
        r"waiting\s*(for\s*)?fab", testo
    ):
        return "#dc2626", "DC2626"
    if re.search(r"\bin\s*progress\b", testo) or re.search(r"\bbacklog\b", testo):
        return "#000000", "000000"
    return "#64748b", "64748B"


def _activity_span_per_acronimo_grafico(acronimo, finestre, labels):
    finestra = finestre.get(acronimo) if finestre else None
    if not finestra:
        return None
    inizio = finestra.get("inizio")
    done = finestra.get("done")
    if done is None and inizio is not None:
        done = date.today()
    span = _span_settimane_grafico_email(inizio, done, labels)
    if span:
        html_col, excel_col = _colore_linea_fase_attivita_email(
            finestra.get("status")
        )
        span["line_color"] = html_col
        span["line_color_excel"] = excel_col
    return span


def giorni_da_inizio_attivita(description, data_oggi=None):
    """Giornate lavorative tra la data nel tag '# Inizio Attivita' - <data>' e oggi."""
    if data_oggi is None:
        data_oggi = datetime.now().date()
    for tag in estrai_tag_temporali(description):
        if not is_tag_inizio_attivita(tag):
            continue
        date = estrai_date_da_tag(tag)
        if date:
            return giorni_lavorativi_tra(date[0], data_oggi)
    return None


def is_tag_timeout_done(tag):
    if not tag:
        return False
    return bool(TIMEOUT_DONE_TAG_RE.match(str(tag).strip()))


def is_tag_timeout_prod(tag):
    if not tag:
        return False
    return bool(TIMEOUT_PROD_TAG_RE.match(str(tag).strip()))


def is_tag_timeout_operativo(tag):
    """Tag # Timeout-done / # Timeout-prod (esclusi da ore riga e da exportData TAG)."""
    return is_tag_timeout_done(tag) or is_tag_timeout_prod(tag)


def is_tag_nota(tag):
    if not tag:
        return False
    return bool(NOTA_TAG_RE.match(str(tag).strip()))


def is_tag_notab(tag):
    if not tag:
        return False
    return bool(NOTAB_TAG_RE.match(str(tag).strip()))


def is_riga_tag_nota(tag):
    """True per righe # Nota (anche se non rispettano il formato data completo)."""
    if not tag:
        return False
    return bool(NOTA_RIGA_RE.match(str(tag).strip()))


def is_riga_tag_notab(tag):
    """True per righe # NotaB (anche se non rispettano il formato data completo)."""
    if not tag:
        return False
    return bool(NOTAB_RIGA_RE.match(str(tag).strip()))


def is_riga_tag_annotazione(tag):
    """True per righe # Nota o # NotaB (anche formato data incompleto)."""
    return is_riga_tag_nota(tag) or is_riga_tag_notab(tag)


def valore_cella_tag_annotazione(tag, tag_re):
    """Testo TAG Temporali: parte dopo la data in grassetto."""
    testo = str(tag).strip()
    match = tag_re.match(testo)
    if not match:
        return testo
    prefisso = testo[: match.end()]
    suffisso = testo[match.end() :]
    if not suffisso:
        return testo
    return CellRichText(prefisso, TextBlock(InlineFont(b=True), suffisso))


def valore_cella_tag_nota(tag):
    return valore_cella_tag_annotazione(tag, NOTA_TAG_RE)


def valore_cella_tag_notab(tag):
    return valore_cella_tag_annotazione(tag, NOTAB_TAG_RE)


def _estrai_primo_tag_timeout(description, pred_tag):
    for tag in estrai_tag_temporali(description):
        if pred_tag(tag):
            return tag
    return None


def valore_giorni_da_tag_timeout(description, pred_tag, data_oggi=None):
    """
    Giorni solari tra la data nel primo tag che passa pred_tag e oggi.
    Nessun tag → None; tag presente ma data non valida → TIMEOUT_VALORE_ERRATO.
    """
    if data_oggi is None:
        data_oggi = datetime.now().date()
    tag = _estrai_primo_tag_timeout(description, pred_tag)
    if tag is None:
        return None
    date = estrai_date_da_tag(tag)
    if not date:
        return TIMEOUT_VALORE_ERRATO
    return (data_oggi - date[0]).days


def valore_timeout_done(description, data_oggi=None):
    return valore_giorni_da_tag_timeout(description, is_tag_timeout_done, data_oggi)


def valore_timeout_prod(description, data_oggi=None):
    return valore_giorni_da_tag_timeout(description, is_tag_timeout_prod, data_oggi)


def applica_colore_timeout(cella, giorni):
    """Sfondo col. T: errore rosso acceso; altrimenti fasce su giorni solari trascorsi."""
    if giorni is None:
        return
    if giorni == TIMEOUT_VALORE_ERRATO:
        cella.fill = BRIGHT_RED_FILL
        return
    if giorni <= 45:
        cella.fill = PASTEL_GREEN_FILL
    elif giorni <= 55:
        cella.fill = PASTEL_YELLOW_FILL
    elif giorni <= 60:
        cella.fill = PASTEL_RED_FILL
    else:
        cella.fill = BRIGHT_RED_FILL


def timeout_gg_richiede_asterisco_export(giorni):
    """True se Timeout Done (gg) su data-all avrebbe sfondo rosso (pastello o acceso)."""
    n = parse_numero(giorni)
    if n is None:
        return False
    if n == TIMEOUT_VALORE_ERRATO:
        return True
    return n > 55


def is_tag_assignee(tag):
    if not tag:
        return False
    return bool(re.match(r"^#\s*Assignee\b", str(tag).strip(), re.IGNORECASE))


def is_tag_waiting(tag):
    if not tag:
        return False
    return bool(WAITING_TAG_RE.match(str(tag).strip()))


def is_waiting_aperto(tag):
    """True se # Waiting - non ha data di fine (periodo ancora aperto)."""
    if not is_tag_waiting(tag):
        return False
    parsed_ore = parse_tag_ore(tag)
    if parsed_ore is not None:
        return parsed_ore["data2"] is None
    parsed_due = parse_tag_due_date(tag)
    if parsed_due is not None:
        return parsed_due["data2"] is None
    return len(estrai_date_da_tag(tag)) == 1


def is_ultimo_tag_temporale_ignorando_note(tag_list, index):
    """Ultimo tag operativo: i # Nota / # NotaB successivi (qualsiasi formato) non contano."""
    for j in range(index + 1, len(tag_list)):
        if not is_riga_tag_annotazione(tag_list[j]):
            return False
    return True


def ultima_riga_tag_operativo(ws, start, end):
    """Indice ultima riga tag del gruppo, escludendo # Nota / # NotaB finali."""
    for row in range(end, start - 1, -1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if is_riga_tag_annotazione(tag):
            continue
        return row
    return None


def valida_waiting_aperto_ultimo(tag, tag_list, index, title=None):
    """
    Un # Waiting aperto deve essere l'ultimo tag temporale della card (esclusi # Nota / # NotaB finali).
    In caso contrario: Warning su log e cella TAG Temporali in rosso pastello.
    """
    if not is_waiting_aperto(tag):
        return True
    if is_ultimo_tag_temporale_ignorando_note(tag_list, index):
        return True
    log_warning_tag_errato(
        "tag # Waiting aperto ammesso solo come ultimo tag temporale della card "
        "(eventuali # Nota / # NotaB finali non contano)",
        tag,
        title=title,
    )
    return False


def is_tag_working(tag):
    if not tag:
        return False
    return bool(WORKING_TAG_RE.match(str(tag).strip()))


def is_tag_fix(tag):
    if not tag:
        return False
    return bool(FIX_TAG_RE.match(str(tag).strip()))


def is_tag_rework(tag):
    if not tag:
        return False
    return bool(REWORK_TAG_RE.match(str(tag).strip()))


def is_tag_ore_contrib(tag):
    """True per tag che alimentano la colonna Ore (# Waiting/Working/Fix/Rework)."""
    return (
        is_tag_waiting(tag)
        or is_tag_working(tag)
        or is_tag_fix(tag)
        or is_tag_rework(tag)
    )


def is_tag_ore_lavorate(tag):
    """True per tag le cui ore contano in Totale Ore Lavorate (escluso # Waiting)."""
    return is_tag_working(tag) or is_tag_fix(tag) or is_tag_rework(tag)


def parse_tag_ore(tag):
    """
    Analizza '# <tag> - <data1> - <data2> - [+Nh -] <commento>'.
    data2 puo' mancare (attivita' in corso, indicata come '- -').
    Restituisce dict con data1, data2 (opzionale), ore_extra, commento, oppure None.
    """
    if not tag or not is_tag_ore_contrib(tag):
        return None
    match = TAG_ORE_STRUCTURE_RE.match(str(tag).strip())
    if not match:
        return None
    data1 = parse_data(match.group("data1"))
    if data1 is None:
        return None
    data2_raw = match.group("data2")
    data2 = parse_data(data2_raw) if data2_raw else None
    ore_extra_raw = match.group("ore_extra")
    ore_extra = parse_numero(ore_extra_raw) if ore_extra_raw else 0.0
    if ore_extra is None:
        ore_extra = 0.0
    return {
        "tag": match.group("tag").strip().lower(),
        "data1": data1,
        "data2": data2,
        "ore_extra": ore_extra,
        "commento": (match.group("commento") or "").strip(),
    }


def valida_tag_ore_conforme(tag, parsed, is_ultimo_tag=False):
    """Restituisce messaggio d'errore se il tag non rispetta lo standard ore, altrimenti None."""
    if parsed is None:
        return (
            "formato non riconosciuto (atteso: # {Waiting|Working|Fix|Rework} - "
            "<data1> - <data2> - [+Nh -] <commento>)"
        )

    if parsed["data2"] is None and not is_ultimo_tag:
        return (
            "data fine mancante (- -): ammessa solo sull'ultimo tag temporale "
            "della card"
        )

    commento = parsed["commento"]
    if commento and TAG_ORE_COMMENTO_NUMERO_SENZA_PLUS_RE.match(commento):
        return (
            "commento inizia con valore numerico senza prefisso '+' "
            f"(es. '+3h -'): {commento!r}"
        )

    return None


def parsed_tag_ore_validato(tag, title=None, log_error=True, is_ultimo_tag=False):
    """Analizza e valida un tag ore; opzionalmente scrive una riga di log."""
    if not is_tag_ore_contrib(tag):
        return None
    parsed = parse_tag_ore(tag)
    motivo = valida_tag_ore_conforme(tag, parsed, is_ultimo_tag=is_ultimo_tag)
    if motivo:
        if log_error:
            log_tag_ore_non_conforme(tag, title=title, motivo=motivo)
        return None
    return parsed


def prima_riga_colonna(valore):
    """Prima riga del valore colonna (es. Title), per identificare la card nel log."""
    if valore is None:
        return None
    prima = str(valore).splitlines()[0].strip()
    return prima or None


def _note_da_title_excel(valore):
    """Title senza acronimo, riga vuota iniziale; escluse righe che iniziano con «#» o «-»."""
    if valore is None:
        return ""
    linee = str(valore).splitlines()
    if len(linee) <= 1:
        return ""
    rest = linee[1:]
    if rest and not rest[0].strip():
        rest = rest[1:]
    rest = [
        r
        for r in rest
        if not r.lstrip().startswith("#") and not r.lstrip().startswith("-")
    ]
    return "\n".join(rest).strip()


def log_warning_tag_errato(messaggio, tag, title=None):
    """Stampa riga vuota, Warning e sotto la riga del tag errato."""
    registra_tag_sintassi_errata(tag)
    ident = prima_riga_colonna(title)
    suffisso = f" [{ident}]" if ident else ""
    print()
    print(f"Warning: {messaggio}{suffisso}")
    print(str(tag).strip())


def log_tag_ore_non_conforme(tag, title=None, motivo=""):
    """Segnala su log un tag Ore non conforme: riga Warning e sotto il tag."""
    dettaglio = f" — {motivo}" if motivo else ""
    log_warning_tag_errato(
        "tag Ore non conforme"
        f"{dettaglio} (atteso: # {{Waiting|Working|Fix|Rework}} - "
        "<data1> - <data2> - [+Nh -] <commento>)",
        tag,
        title=title,
    )


def ore_da_tag_temporale(
    tag, title=None, data_oggi=None, log_error=True, is_ultimo_tag=False
):
    """
    Ore da tag # Waiting / # Working / # Fix / # Rework:
    giornate lavorative (inizio incluso, fine esclusa) × 8 + ore extra (+Nh).
    """
    if not is_tag_ore_contrib(tag):
        return None
    if data_oggi is None:
        data_oggi = datetime.now().date()

    parsed = parsed_tag_ore_validato(
        tag, title=title, log_error=log_error, is_ultimo_tag=is_ultimo_tag
    )
    if parsed is None:
        return None

    data1 = parsed["data1"]
    data2 = parsed["data2"]
    if data2 is not None:
        giorni = giorni_lavorativi_tra(data1, data2, fine_inclusa=False)
    else:
        giorni = giorni_lavorativi_tra(data1, data_oggi)

    return giorni * 8 + parsed["ore_extra"]


def estrai_estimate_da_description(description):
    """Estrae il valore numerico dal tag '# Estimate' nella Description."""
    for tag in estrai_tag_temporali(description):
        match = ESTIMATE_TAG_RE.match(tag.strip())
        if match:
            return parse_numero(match.group(1))
    return None


def parse_data(valore):
    if valore is None:
        return None
    testo = normalizza_testo(valore)
    if not testo:
        return None

    if isinstance(valore, datetime):
        return valore.date()

    iso = re.match(
        r"^(\d{4})-(\d{2})-(\d{2})",
        testo,
    )
    if iso:
        return datetime(int(iso.group(1)), int(iso.group(2)), int(iso.group(3))).date()

    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d-%m-%y"):
        try:
            return datetime.strptime(testo, fmt).date()
        except ValueError:
            continue
    return None


def formatta_data_corta(valore):
    """Formatta una data come YYYY-MM-DD (es. 2026-06-21) per le colonne Excel."""
    if valore is None or valore == "":
        return ""
    parsed = parse_data(valore)
    if parsed is not None:
        return parsed.isoformat()
    return normalizza_testo(valore)


def formatta_data_gg_mm_aaaa(valore):
    """Formatta una data come gg-mm-aaaa (es. 21-06-2026) per exportData."""
    if valore is None or valore == "":
        return ""
    if isinstance(valore, date):
        return valore.strftime("%d-%m-%Y")
    parsed = parse_data(valore)
    if parsed is not None:
        return parsed.strftime("%d-%m-%Y")
    return normalizza_testo(valore)


def estrai_date_da_tag(tag):
    """Estrae le date presenti nel testo di un TAG Temporale, in ordine di apparizione."""
    if not tag:
        return []
    date = []
    for match in DATE_IN_TAG_RE.finditer(str(tag)):
        parsed = parse_data(match.group(1))
        if parsed is not None:
            date.append(parsed)
    return date


def richiede_struttura_due_date(tag):
    """True per tag con struttura '# <nome> - <data> - <data> -' (es. Working, Waiting)."""
    if not tag:
        return False
    return bool(TAG_DUE_DATE_PREFIX_RE.match(str(tag).strip()))


def parse_tag_due_date(tag):
    """
    Analizza '# <tag> - <data1> - <data2> - <commento>'.
    data2 puo' mancare (attivita' in corso, indicata come '- -').
    Restituisce dict con chiavi data1, data2 (opzionale), commento, oppure None.
    """
    if not tag:
        return None
    match = TAG_DUE_DATE_STRUCTURE_RE.match(str(tag).strip())
    if not match:
        return None
    data1 = parse_data(match.group("data1"))
    if data1 is None:
        return None
    data2_raw = match.group("data2")
    data2 = parse_data(data2_raw) if data2_raw else None
    return {
        "data1": data1,
        "data2": data2,
        "commento": (match.group("commento") or "").strip(),
    }


def estrai_date_campi_due_date(tag):
    """Estrae le date dai campi '# <tag> - <data1> - <data2> -' (data2 opzionale)."""
    parsed = parse_tag_due_date(tag)
    if not parsed:
        return []
    date = [parsed["data1"]]
    if parsed["data2"] is not None:
        date.append(parsed["data2"])
    return date


def valida_struttura_tag_due_date(tag, title=None):
    """
    Verifica la struttura '# <tag> - <data> - <data> -'.
    La seconda data puo' mancare (attivita' in corso). Stampa Warning se non conforme.
    """
    if not richiede_struttura_due_date(tag):
        return True

    parsed = parse_tag_due_date(tag)

    if parsed is None:
        log_warning_tag_errato(
            "struttura tag non conforme "
            "(atteso '# <tag> - <data> - <data> -')",
            tag,
            title=title,
        )
        return False

    return True


def is_tag_done(tag):
    if not tag:
        return False
    return bool(re.search(r"\bdone\b", str(tag), re.IGNORECASE))


def tag_contiene_in_progress(tag):
    if not tag:
        return False
    return bool(re.search(r"\bin progress\b", str(tag), re.IGNORECASE))


def giorni_lavorativi_tra(inizio, fine, fine_inclusa=True):
    """
    Giornate lavorative italiane (lun-ven).
    fine_inclusa=True: periodo [inizio, fine] inclusi (default).
    fine_inclusa=False: periodo [inizio, fine) con data finale esclusa.
    """
    if fine_inclusa:
        if inizio > fine:
            return 0
    elif inizio >= fine:
        return 0

    giorni = 0
    corrente = inizio
    while (corrente <= fine) if fine_inclusa else (corrente < fine):
        if corrente.weekday() < 5:
            giorni += 1
        corrente += timedelta(days=1)
    return giorni


def aggiungi_giorni_lavorativi(data, giorni):
    """Aggiunge N giornate lavorative (lun-ven) a una data."""
    if giorni <= 0:
        return data
    corrente = data
    aggiunti = 0
    while aggiunti < giorni:
        corrente += timedelta(days=1)
        if corrente.weekday() < 5:
            aggiunti += 1
    return corrente


def giorni_da_tag_working(tag, data_oggi=None):
    """
    Giornate lavorative nel tag '# Working - <start> - <end>' (solo lun-ven).
    Con due date: [start, end) — inizio incluso, fine esclusa.
    Con sola start date: giornate lavorative da start a oggi incluso (in corso).
    """
    if data_oggi is None:
        data_oggi = datetime.now().date()
    if not is_tag_working(tag):
        return None
    date = estrai_date_campi_due_date(tag)
    if len(date) >= 2:
        return giorni_lavorativi_tra(date[0], date[1], fine_inclusa=False)
    if date:
        return giorni_lavorativi_tra(date[0], data_oggi)
    return None


def giorni_da_tag_temporale(
    tag,
    tag_successivo=None,
    data_oggi=None,
    title=None,
    log_error=True,
    is_ultimo_tag=None,
):
    """
    Giornate lavorative (lun-ven) nel TAG Temporale.
    Tag # Waiting / # Working / # Fix / # Rework con formato standard: parse con TAG_ORE_STRUCTURE_RE.
    Senza data fine (- -) solo se is_ultimo_tag (ultimo tag temporale della card).
    """
    if data_oggi is None:
        data_oggi = datetime.now().date()
    if is_ultimo_tag is None:
        is_ultimo_tag = tag_successivo is None

    if is_tag_ore_contrib(tag):
        parsed = parsed_tag_ore_validato(
            tag,
            title=title,
            log_error=log_error,
            is_ultimo_tag=is_ultimo_tag,
        )
        if parsed is not None:
            if parsed["data2"] is not None:
                return giorni_lavorativi_tra(
                    parsed["data1"], parsed["data2"], fine_inclusa=False
                )
            return giorni_lavorativi_tra(parsed["data1"], data_oggi)
        return None

    if richiede_struttura_due_date(tag):
        date = estrai_date_campi_due_date(tag)
        if len(date) >= 2:
            return giorni_lavorativi_tra(date[0], date[1], fine_inclusa=False)
        if date:
            return giorni_lavorativi_tra(date[0], data_oggi)
        return None

    date = estrai_date_da_tag(tag)
    if len(date) >= 2:
        return giorni_lavorativi_tra(date[0], date[1], fine_inclusa=False)
    if tag_successivo:
        date_succ = estrai_date_da_tag(tag_successivo)
        if date and date_succ:
            return giorni_lavorativi_tra(
                date[0], date_succ[0], fine_inclusa=False
            )
    if date and not is_tag_done(tag):
        return giorni_lavorativi_tra(date[0], data_oggi)
    return None


def parse_numero(valore):
    if valore is None or valore == "":
        return None
    if isinstance(valore, (int, float)):
        return float(valore)
    testo = normalizza_testo(valore).replace(",", ".")
    try:
        return float(testo)
    except ValueError:
        return None


def ore_stimate_da_estimate(estimate_giorni):
    """Converte i giorni Estimate in ore (giorni lavorativi × 8)."""
    estimate = parse_numero(estimate_giorni)
    if estimate is None or estimate <= 0:
        return None
    return estimate * 8


def espandi_card_con_tag(card):
    """Replica ogni card per tag temporale; aggiunge colonne Giorni e TAG Temporali."""
    righe = []
    for record in card:
        nuova_base = dict(record)
        estimate_tag = estrai_estimate_da_description(record.get("Description", ""))
        estimate_csv = parse_numero(record.get("Estimate", ""))
        if estimate_tag is not None:
            giornate_stimate = estimate_tag
        elif estimate_csv is not None:
            giornate_stimate = estimate_csv
        else:
            giornate_stimate = ""
        nuova_base[GIORNATE_STIMATE_COL] = giornate_stimate
        nuova_base[ORE_STIMATE_COL] = ore_stimate_da_estimate(giornate_stimate)
        nuova_base[INIZIO_LAVORAZIONE_COL] = giorni_da_inizio_attivita(
            record.get("Description", "")
        )
        nuova_base[TIMEOUT_COL] = valore_timeout_done(record.get("Description", ""))
        nuova_base[TIMEOUT_PROD_COL] = valore_timeout_prod(record.get("Description", ""))

        tag_list = [
            tag
            for tag in estrai_tag_temporali(record.get("Description", ""))
            if not is_tag_estimate(tag)
        ]
        if not tag_list:
            nuova = dict(nuova_base)
            nuova[TOTALE_WAITING_HH_COL] = None
            nuova[TOTALE_WAITING_COL] = None
            nuova[TOTALE_WORKING_HH_COL] = None
            nuova[TOTALE_WORKING_COL] = None
            nuova[REWORK_TIME_COL] = None
            nuova[REWORK_TIME_GG_COL] = None
            nuova[FIX_TIME_COL] = None
            nuova[FIX_TIME_GG_COL] = None
            nuova[PERCENT_STIMATO_LAVORATO_COL] = None
            nuova[TOTALE_LAVORATE_GG_COL] = None
            nuova[TOTALE_LAVORATE_HH_COL] = None
            nuova[DELTA_GIORNI_RIGA_COL] = None
            nuova[ORE_COL] = None
            nuova[TAG_TEMPORALI_COL] = ""
            righe.append(nuova)
            continue
        for i, tag in enumerate(tag_list):
            valida_struttura_tag_due_date(tag, title=record.get("Title"))
            is_ultimo_tag_operativo = is_ultimo_tag_temporale_ignorando_note(
                tag_list, i
            )
            valida_waiting_aperto_ultimo(
                tag, tag_list, i, title=record.get("Title")
            )
            nuova = dict(nuova_base)
            nuova[TOTALE_WAITING_HH_COL] = None
            nuova[TOTALE_WAITING_COL] = None
            nuova[TOTALE_WORKING_HH_COL] = None
            nuova[TOTALE_WORKING_COL] = None
            nuova[REWORK_TIME_COL] = None
            nuova[REWORK_TIME_GG_COL] = None
            nuova[FIX_TIME_COL] = None
            nuova[FIX_TIME_GG_COL] = None
            nuova[PERCENT_STIMATO_LAVORATO_COL] = None
            nuova[TOTALE_LAVORATE_GG_COL] = None
            nuova[TOTALE_LAVORATE_HH_COL] = None
            nuova[DELTA_GIORNI_RIGA_COL] = None
            if (
                is_tag_timeout_operativo(tag)
                or is_tag_nota(tag)
                or is_tag_notab(tag)
                or is_tag_production(tag)
                or is_tag_rilascio(tag)
                or is_tag_inizio_attivita(tag)
                or is_tag_done_temporale(tag)
            ):
                nuova[ORE_COL] = None
            else:
                nuova[ORE_COL] = ore_da_tag_temporale(
                    tag,
                    title=record.get("Title"),
                    is_ultimo_tag=is_ultimo_tag_operativo,
                    log_error=False,
                )
            nuova[TAG_TEMPORALI_COL] = tag
            righe.append(nuova)
    return righe


def colonne_output():
    base = []
    for col in KANBAN_COLUMNS:
        if col == "Description":
            continue
        if col == "Estimate":
            base.append(GIORNATE_STIMATE_COL)
            base.append(ORE_STIMATE_COL)
            continue
        base.append(col)
    return base + [
        INIZIO_LAVORAZIONE_COL,
        TOTALE_WAITING_COL,
        TOTALE_WAITING_HH_COL,
        TOTALE_WORKING_COL,
        TOTALE_WORKING_HH_COL,
        REWORK_TIME_GG_COL,
        REWORK_TIME_COL,
        FIX_TIME_GG_COL,
        FIX_TIME_COL,
        PERCENT_STIMATO_LAVORATO_COL,
        TOTALE_LAVORATE_GG_COL,
        TOTALE_LAVORATE_HH_COL,
        TIMEOUT_COL,
        TIMEOUT_PROD_COL,
        TAG_TEMPORALI_COL,
        DELTA_GIORNI_RIGA_COL,
        ORE_COL,
        DELTA_GIORNI_COL,
        DELTA_ORE_COL,
        "Description",
    ]


def somma_giorni_tag_gruppo(ws, start, end, matcher, data_oggi=None):
    """Somma giornate lavorative per righe tag (col. TAG) che passano matcher."""
    if data_oggi is None:
        data_oggi = datetime.now().date()
    totale = 0.0
    ha_valori = False
    for row in range(start, end + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if not matcher(tag):
            continue
        tag_next = None
        if row + 1 <= end:
            tag_next = ws.cell(row=row + 1, column=COL_TAG).value
        is_ultimo_tag = row == end
        giorni = giorni_da_tag_temporale(
            tag,
            tag_next,
            data_oggi=data_oggi,
            log_error=False,
            is_ultimo_tag=is_ultimo_tag,
        )
        if giorni is not None:
            totale += giorni
            ha_valori = True
    return totale if ha_valori else None


def somma_colonna_giorni_filtrata(ws, start, end, matcher):
    """Somma colonna Giorni Lavorati per righe il cui tag (col. TAG) passa matcher."""
    totale = 0.0
    ha_valori = False
    for row in range(start, end + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if not matcher(tag):
            continue
        val = parse_numero(ws.cell(row=row, column=COL_GIORNI).value)
        if val is not None:
            totale += val
            ha_valori = True
    return totale if ha_valori else None


def somma_colonna_ore_filtrata(ws, start, end, matcher):
    """Somma colonna Ore per righe il cui tag (col. TAG) passa matcher."""
    totale = 0.0
    ha_valori = False
    for row in range(start, end + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if not matcher(tag):
            continue
        val = parse_numero(ws.cell(row=row, column=COL_ORE).value)
        if val is not None:
            totale += val
            ha_valori = True
    return totale if ha_valori else None


def somma_colonna_ore_gruppo(ws, start, end):
    """Somma colonna Ore sulle righe lavorate del gruppo card (no # Waiting)."""
    totale = 0.0
    ha_valori = False
    for row in range(start, end + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if not is_tag_ore_lavorate(tag):
            continue
        val = parse_numero(ws.cell(row=row, column=COL_ORE).value)
        if val is not None:
            totale += val
            ha_valori = True
    return totale if ha_valori else None


def percentuale_su_estimate(estimate, totale):
    """Percentuale (totale / base) × 100."""
    if estimate is None or totale is None or estimate <= 0:
        return None
    return (totale / estimate) * 100


def applica_colore_percentuale(cella, percentuale):
    """Fasce percentuale: ≤75% verde; 76–85% giallo; 86–100% rosso pastello; >100% rosso acceso."""
    if percentuale is None:
        return
    if percentuale <= 75:
        cella.fill = PASTEL_GREEN_FILL
    elif percentuale <= 85:
        cella.fill = PASTEL_YELLOW_FILL
    elif percentuale <= 100:
        cella.fill = PASTEL_RED_FILL
    else:
        cella.fill = BRIGHT_RED_FILL


def formatta_percentuale_stimato_lavorato(percentuale):
    """Valore colonna % Stimato/Lavorato: numero con suffisso ' %'."""
    if percentuale is None:
        return None
    return f"{round(percentuale, 1)} %"


def applica_sfondo_acqua_marina(cella):
    """Sfondo acqua marina pastello per colonne ore."""
    cella.fill = PASTEL_AQUA_MARINE_FILL


def gg_da_hh(valore_hh):
    if valore_hh is None:
        return None
    return valore_hh / 8


def totale_lavorate_hh_da_valori(working_hh, rework_hh, fix_hh):
    parti = [v for v in (working_hh, rework_hh, fix_hh) if v is not None]
    if not parti:
        return None
    return sum(parti)


def totale_lavorate_hh_da_riga(ws, row):
    working = parse_numero(ws.cell(row=row, column=COL_TOTALE_WORKING_HH).value)
    rework = parse_numero(ws.cell(row=row, column=COL_REWORK_TIME).value)
    fix = parse_numero(ws.cell(row=row, column=COL_FIX_TIME).value)
    return totale_lavorate_hh_da_valori(working, rework, fix)


def imposta_valore_centrato(cella, valore):
    cella.value = valore
    cella.alignment = Alignment(horizontal="center", vertical="center")
    return cella


def is_status_abandoned(status):
    return normalizza_testo(status, compatta_spazi=True).lower() == "abandoned"


RATIO_TUTTI_STATUS_ESCLUSI = frozenset({"poc", "poc 10", "abandoned"})


def escluso_da_grafico_ratio_tutti_acronimi(card):
    """Esclude POC/POC 10, Abandoned e LIBRERIE list dal grafico rapporto globale."""
    status = normalizza_testo(card.get("status", ""), compatta_spazi=True).lower()
    if status in RATIO_TUTTI_STATUS_ESCLUSI:
        return True
    label = normalizza_testo(card.get("label", ""), compatta_spazi=True).lower()
    return label == "librerie list"


def is_status_acronimi_done(status):
    """True se lo Status MIRO indica Acronimi Done."""
    return classifica_colonna_kanban(status) == "Acronimi done"


def applica_delta_gruppo(ws, start, end):
    """Valorizza Delta ore e Delta Giorni per card in stato Acronimi Done."""
    if not is_status_acronimi_done(ws.cell(row=start, column=COL_STATUS).value):
        return
    ore_stimate = parse_numero(ws.cell(row=start, column=COL_ORE_STIMATE).value)
    tot_ore = totale_lavorate_hh_da_riga(ws, start)
    if ore_stimate is None or tot_ore is None:
        return
    center = Alignment(horizontal="center", vertical="center")
    delta_ore = ore_stimate - tot_ore
    cella_delta_ore = ws.cell(row=start, column=COL_DELTA_ORE)
    cella_delta_ore.value = delta_ore
    cella_delta_ore.alignment = center
    cella_delta_giorni = ws.cell(row=start, column=COL_DELTA_GIORNI)
    cella_delta_giorni.value = delta_ore / 8
    cella_delta_giorni.alignment = center


def applica_valori_delta_giorni_tag_righe(ws, max_row):
    """Col. X: Delta Giorni per riga tag = Delta ore (col. Y) / 8 (valore, non formula)."""
    center = Alignment(horizontal="center", vertical="center")
    for row in range(DATA_FIRST_ROW, max_row + 1):
        ore = parse_numero(ws.cell(row=row, column=COL_ORE).value)
        cella = ws.cell(row=row, column=COL_DELTA_GIORNI_TAG)
        cella.value = gg_da_hh(ore) if ore is not None else None
        cella.alignment = center


def applica_sfondo_ore_waiting_lungo(ws, start, end):
    """Sfondo rosso pastello su col. Delta ore se ultimo tag operativo è # Waiting e ore ≥ soglia."""
    row = ultima_riga_tag_operativo(ws, start, end)
    if row is None:
        return
    tag = ws.cell(row=row, column=COL_TAG).value
    if not is_tag_waiting(tag):
        return
    ore = parse_numero(ws.cell(row=row, column=COL_ORE).value)
    if ore is not None and ore >= ORE_WAITING_EVIDENZIA_MIN:
        ws.cell(row=row, column=COL_ORE).fill = PASTEL_RED_FILL


def applica_totali_gruppo(ws, start, end):
    center = Alignment(horizontal="center", vertical="center")

    tot_waiting_hh = somma_colonna_ore_filtrata(ws, start, end, is_tag_waiting)
    cella_wait_hh = ws.cell(row=start, column=COL_TOTALE_WAITING_HH)
    cella_wait_hh.value = tot_waiting_hh
    cella_wait_hh.alignment = center

    imposta_valore_centrato(
        ws.cell(row=start, column=COL_TOTALE_WAITING),
        gg_da_hh(tot_waiting_hh) if tot_waiting_hh is not None else None,
    )

    tot_working_hh = somma_colonna_ore_filtrata(ws, start, end, is_tag_working)
    imposta_valore_centrato(
        ws.cell(row=start, column=COL_TOTALE_WORKING_HH),
        tot_working_hh,
    )
    imposta_valore_centrato(
        ws.cell(row=start, column=COL_TOTALE_WORKING),
        gg_da_hh(tot_working_hh) if tot_working_hh is not None else None,
    )

    tot_rework = somma_colonna_ore_filtrata(ws, start, end, is_tag_rework)
    imposta_valore_centrato(ws.cell(row=start, column=COL_REWORK_TIME), tot_rework)
    imposta_valore_centrato(
        ws.cell(row=start, column=COL_REWORK_TIME_GG),
        gg_da_hh(tot_rework) if tot_rework is not None else None,
    )

    tot_fix = somma_colonna_ore_filtrata(ws, start, end, is_tag_fix)
    imposta_valore_centrato(ws.cell(row=start, column=COL_FIX_TIME), tot_fix)
    imposta_valore_centrato(
        ws.cell(row=start, column=COL_FIX_TIME_GG),
        gg_da_hh(tot_fix) if tot_fix is not None else None,
    )

    tot_lavorate_hh = totale_lavorate_hh_da_valori(
        tot_working_hh, tot_rework, tot_fix
    )
    if tot_lavorate_hh is not None:
        cella_tot_ore = ws.cell(row=start, column=COL_TOTALE_ORE)
        imposta_valore_centrato(cella_tot_ore, tot_lavorate_hh)
        applica_sfondo_acqua_marina(cella_tot_ore)
        imposta_valore_centrato(
            ws.cell(row=start, column=COL_GIORNI),
            gg_da_hh(tot_lavorate_hh),
        )
    else:
        ws.cell(row=start, column=COL_TOTALE_ORE).value = None
        ws.cell(row=start, column=COL_GIORNI).value = None

    giornate_stimate = parse_numero(ws.cell(row=start, column=COL_GIORNATE_STIMATE).value)
    ore_stimate = ore_stimate_da_estimate(giornate_stimate)
    cella_ore_stimate = ws.cell(row=start, column=COL_ORE_STIMATE)
    cella_ore_stimate.value = ore_stimate
    cella_ore_stimate.alignment = center
    if ore_stimate is not None:
        applica_sfondo_acqua_marina(cella_ore_stimate)

    percentuale_ore = percentuale_su_estimate(ore_stimate, tot_lavorate_hh)
    cella_percent = ws.cell(row=start, column=COL_PERCENT_STIMATO_LAVORATO)
    applica_colore_percentuale(cella_percent, percentuale_ore)
    cella_percent.value = formatta_percentuale_stimato_lavorato(percentuale_ore)
    cella_percent.alignment = center

    cella_inizio = ws.cell(row=start, column=COL_INIZIO_LAVORAZIONE)
    cella_inizio.alignment = center

    cella_timeout = ws.cell(row=start, column=COL_TIMEOUT)
    cella_timeout.alignment = center
    applica_colore_timeout(cella_timeout, parse_numero(cella_timeout.value))
    cella_timeout_prod = ws.cell(row=start, column=COL_TIMEOUT_PROD)
    cella_timeout_prod.alignment = center
    applica_colore_timeout(
        cella_timeout_prod, parse_numero(cella_timeout_prod.value)
    )


def gruppi_righe_per_title(ws):
    """Raggruppa righe dati (da DATA_FIRST_ROW) consecutivi con stesso Title in colonna A."""
    gruppi = []
    max_row = ws.max_row
    if max_row < DATA_FIRST_ROW:
        return gruppi

    row = DATA_FIRST_ROW
    while row <= max_row:
        title = ws.cell(row=row, column=1).value
        start = row
        while row + 1 <= max_row and ws.cell(row=row + 1, column=1).value == title:
            row += 1
        gruppi.append((start, row))
        row += 1
    return gruppi


def applica_bordo_gruppo(ws, min_row, max_row, min_col, max_col, side):
    """Applica un bordo perimetrale al rettangolo di celle indicato."""
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row=row, column=col)
            border = Border(
                left=side if col == min_col else None,
                right=side if col == max_col else None,
                top=side if row == min_row else None,
                bottom=side if row == max_row else None,
            )
            cell.border = border


def applica_sfondo_colonna_grigio(ws, col, max_row):
    """Sfondo grigio pastello leggibile su tutte le celle di una colonna."""
    for row in range(1, max_row + 1):
        ws.cell(row=row, column=col).fill = PASTEL_GRAY_FILL


def applica_sfondo_tag_sintassi_errata(ws, max_row):
    """Sfondo rosso pastello sulle celle TAG Temporali segnalate nel log."""
    for row in range(DATA_FIRST_ROW, max_row + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if tag and is_tag_sintassi_errata(tag):
            ws.cell(row=row, column=COL_TAG).fill = PASTEL_RED_FILL


def applica_sfondo_tag_nota(ws, max_row):
    """Sfondo giallo pastello e commento in grassetto per tag '# Nota - <data> -'."""
    for row in range(DATA_FIRST_ROW, max_row + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if tag and is_tag_nota(tag) and not is_tag_sintassi_errata(tag):
            cella = ws.cell(row=row, column=COL_TAG)
            cella.fill = PASTEL_YELLOW_FILL
            cella.value = valore_cella_tag_nota(tag)


def applica_sfondo_tag_notab(ws, max_row):
    """Sfondo rosso pastello e commento in grassetto per tag '# NotaB - <data> -'."""
    for row in range(DATA_FIRST_ROW, max_row + 1):
        tag = ws.cell(row=row, column=COL_TAG).value
        if tag and is_tag_notab(tag) and not is_tag_sintassi_errata(tag):
            cella = ws.cell(row=row, column=COL_TAG)
            cella.fill = PASTEL_RED_FILL
            cella.value = valore_cella_tag_notab(tag)


def formatta_foglio_card(ws):
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    middle = Alignment(vertical="center", wrap_text=True)
    gruppi = gruppi_righe_per_title(ws)

    for row in ws.iter_rows(
        min_row=1,
        max_row=ws.max_row,
        min_col=1,
        max_col=COL_LAST,
    ):
        for cell in row:
            if (
                cell.row in (DATA_HEADER_ROW, DATA_LEGEND_ROW)
                or cell.column in CENTER_COLS
            ):
                cell.alignment = center
            else:
                cell.alignment = middle

    for start, end in gruppi:
        if end > start:
            for col in range(1, COL_CARD_END + 1):
                ws.merge_cells(
                    start_row=start,
                    start_column=col,
                    end_row=end,
                    end_column=col,
                )
                merged = ws.cell(row=start, column=col)
                if col in CENTER_COLS:
                    merged.alignment = center
                else:
                    merged.alignment = middle
            ws.merge_cells(
                start_row=start,
                start_column=COL_GIORNI,
                end_row=end,
                end_column=COL_GIORNI,
            )
            merged_tot_gg = ws.cell(row=start, column=COL_GIORNI)
            merged_tot_gg.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_TOTALE_ORE,
                end_row=end,
                end_column=COL_TOTALE_ORE,
            )
            merged_tot_ore = ws.cell(row=start, column=COL_TOTALE_ORE)
            merged_tot_ore.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_PERCENT_STIMATO_LAVORATO,
                end_row=end,
                end_column=COL_PERCENT_STIMATO_LAVORATO,
            )
            merged_percent = ws.cell(row=start, column=COL_PERCENT_STIMATO_LAVORATO)
            merged_percent.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_TIMEOUT,
                end_row=end,
                end_column=COL_TIMEOUT,
            )
            merged_timeout = ws.cell(row=start, column=COL_TIMEOUT)
            merged_timeout.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_TIMEOUT_PROD,
                end_row=end,
                end_column=COL_TIMEOUT_PROD,
            )
            merged_timeout_prod = ws.cell(row=start, column=COL_TIMEOUT_PROD)
            merged_timeout_prod.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_DELTA_ORE,
                end_row=end,
                end_column=COL_DELTA_ORE,
            )
            merged_delta_ore = ws.cell(row=start, column=COL_DELTA_ORE)
            merged_delta_ore.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_DELTA_GIORNI,
                end_row=end,
                end_column=COL_DELTA_GIORNI,
            )
            merged_delta_giorni = ws.cell(row=start, column=COL_DELTA_GIORNI)
            merged_delta_giorni.alignment = center
            ws.merge_cells(
                start_row=start,
                start_column=COL_DESCRIPTION,
                end_row=end,
                end_column=COL_DESCRIPTION,
            )
            merged_description = ws.cell(row=start, column=COL_DESCRIPTION)
            merged_description.alignment = middle
        applica_totali_gruppo(ws, start, end)
        applica_delta_gruppo(ws, start, end)
        applica_sfondo_ore_waiting_lungo(ws, start, end)
        applica_bordo_gruppo(ws, start, end, 1, COL_LAST, PASTEL_RED_BORDER)

    applica_sfondo_tag_sintassi_errata(ws, ws.max_row)
    applica_sfondo_tag_nota(ws, ws.max_row)
    applica_sfondo_tag_notab(ws, ws.max_row)

    return gruppi


def riepilogo_da_gruppi(ws, gruppi):
    riepilogo = []
    for start, _end in gruppi:
        riepilogo.append(
            {
                "title": normalizza_testo(ws.cell(row=start, column=1).value),
                "status": normalizza_testo(ws.cell(row=start, column=COL_STATUS).value),
                "estimate": parse_numero(
                    ws.cell(row=start, column=COL_GIORNATE_STIMATE).value
                ),
                "period_sum": gg_da_hh(
                    parse_numero(
                        ws.cell(row=start, column=COL_TOTALE_WORKING_HH).value
                    )
                ),
            }
        )
    return riepilogo


def riepilogo_stima_ore_da_gruppi(ws, gruppi):
    """Stima (F/G) e lavorato (T/U) per card — per report HTML."""
    cards = []
    for start, _end in gruppi:
        title = normalizza_testo(ws.cell(row=start, column=1).value)
        status = ws.cell(row=start, column=COL_STATUS).value
        giornate_stimate = parse_numero(
            ws.cell(row=start, column=COL_GIORNATE_STIMATE).value
        )
        ore_stimate = parse_numero(ws.cell(row=start, column=COL_ORE_STIMATE).value)
        tot_ore = parse_numero(ws.cell(row=start, column=COL_TOTALE_ORE).value)
        if tot_ore is None:
            tot_ore = totale_lavorate_hh_da_riga(ws, start)
        giorni_lavorati = parse_numero(ws.cell(row=start, column=COL_GIORNI).value)
        if giorni_lavorati is None and tot_ore is not None:
            giorni_lavorati = tot_ore / 8
        waiting_hh = parse_numero(
            ws.cell(row=start, column=COL_TOTALE_WAITING_HH).value
        )
        done = is_status_acronimi_done(status)
        delta = None
        ratio = None
        percent_lavorato_su_stima = percentuale_su_estimate(ore_stimate, tot_ore)
        if (
            ore_stimate is not None
            and tot_ore is not None
            and ore_stimate > 0
        ):
            delta = ore_stimate - tot_ore
            ratio = tot_ore / ore_stimate
        cards.append(
            {
                "label": _nome_acronimo_da_title(title),
                "status": normalizza_testo(status),
                "giornate_stimate": giornate_stimate,
                "ore_stimate": ore_stimate,
                "giorni_lavorati": giorni_lavorati,
                "tot_ore": tot_ore,
                "waiting_hh": waiting_hh,
                "done": done,
                "delta": delta,
                "ratio": ratio,
                "percent_lavorato_su_stima": percent_lavorato_su_stima,
            }
        )
    return cards


def _aggrega_metriche_stima_done(cards):
    """Statistiche riassuntive sul confronto stima/lavorato per card Acronimi Done."""
    done_cards = [c for c in cards if c.get("done")]
    confronto = [
        c
        for c in done_cards
        if c.get("delta") is not None and c.get("ore_stimate") is not None
    ]
    if not confronto:
        return {
            "n_done": len(done_cards),
            "n_confronto": 0,
            "media_delta": None,
            "media_abs_delta": None,
            "n_sotto_stima": 0,
            "n_sopra_stima": 0,
            "n_in_linea": 0,
        }
    deltas = [c["delta"] for c in confronto]
    soglia = 4.0  # ore: ± mezza giornata lavorativa
    n_sotto = sum(1 for d in deltas if d > soglia)
    n_sopra = sum(1 for d in deltas if d < -soglia)
    n_in_linea = len(deltas) - n_sotto - n_sopra
    return {
        "n_done": len(done_cards),
        "n_confronto": len(confronto),
        "media_delta": sum(deltas) / len(deltas),
        "media_abs_delta": sum(abs(d) for d in deltas) / len(deltas),
        "n_sotto_stima": n_sotto,
        "n_sopra_stima": n_sopra,
        "n_in_linea": n_in_linea,
        "soglia_ore": soglia,
    }


def _serie_lavorato_attesa_grafico(cards, done_only=False, filtro_tutti=False):
    """
    Quota V e K sul totale V+K per card (rapporto lavorato / attesa).
    done_only: solo Acronimi Done; filtro_tutti: esclusioni grafico tutti gli acronimi.
    """
    rows = []
    for c in cards:
        if done_only and not c.get("done"):
            continue
        if filtro_tutti and escluso_da_grafico_ratio_tutti_acronimi(c):
            continue
        v = c.get("tot_ore")
        k = c.get("waiting_hh")
        v_num = v if v is not None else 0.0
        k_num = k if k is not None else 0.0
        tot = v_num + k_num
        if tot > 0:
            pct_lav = round(v_num / tot, 4)
            pct_att = round(k_num / tot, 4)
        else:
            pct_lav = None
            pct_att = None
        rows.append(
            (
                c["label"],
                pct_lav,
                pct_att,
                round(v_num, 2),
                round(k_num, 2),
            )
        )
    rows.sort(key=lambda t: t[0].lower())
    return {
        "labels": [r[0] for r in rows],
        "lavorato": [r[1] for r in rows],
        "attesa": [r[2] for r in rows],
        "ore_lavorate": [r[3] for r in rows],
        "ore_attesa": [r[4] for r in rows],
    }


def _fascia_percentuale_stima(percentuale):
    """Fasce colonna S (allineate al foglio data-all)."""
    if percentuale is None:
        return None
    if percentuale <= 75:
        return "≤75%"
    if percentuale <= 85:
        return "76–85%"
    if percentuale <= 100:
        return "86–100%"
    return ">100%"


FASCE_PERCENTUALE_STIMA_ORDINE = ("≤75%", "76–85%", "86–100%", ">100%")


def _team_totals_stima_done(cards):
    """Somme F/T e G/U sulle card Done con stima confrontabile."""
    sum_f = sum_t = sum_g = sum_u = 0.0
    n = 0
    for c in cards:
        if not c.get("done"):
            continue
        if c.get("ore_stimate") is None or c.get("tot_ore") is None:
            continue
        if c.get("ore_stimate", 0) <= 0:
            continue
        n += 1
        if c.get("giornate_stimate") is not None:
            sum_f += c["giornate_stimate"]
        if c.get("giorni_lavorati") is not None:
            sum_t += c["giorni_lavorati"]
        sum_g += c["ore_stimate"]
        sum_u += c["tot_ore"]
    if n == 0:
        return None
    return {
        "n_card": n,
        "sum_giornate_stimate": round(sum_f, 2),
        "sum_giorni_lavorati": round(sum_t, 2),
        "sum_ore_stimate": round(sum_g, 2),
        "sum_ore_lavorate": round(sum_u, 2),
    }


def _dati_stima_ore_grafici(cards):
    """Serie Chart.js: rapporto stima/lavorato e delta per card Done."""
    summary = _aggrega_metriche_stima_done(cards)
    delta_pairs = []
    ratio_all_pairs = [
        (
            c["label"],
            round(c["ratio"], 3) if c.get("ratio") is not None else None,
            bool(c.get("done")),
        )
        for c in cards
        if not escluso_da_grafico_ratio_tutti_acronimi(c)
    ]

    for c in cards:
        if not c.get("done") or c.get("delta") is None:
            continue
        delta_pairs.append(
            (c["label"], round(c["delta"], 2), round(c["ratio"], 3))
        )

    delta_pairs.sort(key=lambda t: t[1], reverse=True)
    ratio_all_pairs.sort(key=lambda t: t[0].lower())

    scatter_gg = []
    percent_done_labels = []
    percent_done_values = []
    bucket_counts = {f: 0 for f in FASCE_PERCENTUALE_STIMA_ORDINE}
    for c in cards:
        if not c.get("done"):
            continue
        pct = c.get("percent_lavorato_su_stima")
        fascia = _fascia_percentuale_stima(pct)
        if fascia is not None:
            bucket_counts[fascia] += 1
        if c.get("delta") is None:
            continue
        f_val = c.get("giornate_stimate")
        t_val = c.get("giorni_lavorati")
        if f_val is not None and t_val is not None and f_val > 0:
            scatter_gg.append(
                {
                    "label": c["label"],
                    "x": round(f_val, 2),
                    "y": round(t_val, 2),
                }
            )
        if pct is not None:
            percent_done_labels.append(c["label"])
            percent_done_values.append(round(pct, 1))

    percent_done_order = sorted(
        zip(percent_done_labels, percent_done_values),
        key=lambda t: t[1],
        reverse=True,
    )

    return {
        "summary": summary,
        "team_totals_done": _team_totals_stima_done(cards),
        "delta_done": {
            "labels": [p[0] for p in delta_pairs],
            "values": [p[1] for p in delta_pairs],
        },
        "ratio_done": [p[2] for p in delta_pairs],
        "ratio_all": {
            "labels": [p[0] for p in ratio_all_pairs],
            "values": [p[1] for p in ratio_all_pairs],
            "done": [p[2] for p in ratio_all_pairs],
        },
        "scatter_gg_done": scatter_gg,
        "percent_done": {
            "labels": [p[0] for p in percent_done_order],
            "values": [p[1] for p in percent_done_order],
        },
        "buckets_done": {
            "labels": list(FASCE_PERCENTUALE_STIMA_ORDINE),
            "values": [bucket_counts[f] for f in FASCE_PERCENTUALE_STIMA_ORDINE],
        },
        "lavorato_attesa_done": _serie_lavorato_attesa_grafico(
            cards, done_only=True
        ),
        "lavorato_attesa_all": _serie_lavorato_attesa_grafico(
            cards, filtro_tutti=True
        ),
    }


def _html_kpi_stima_ore(summary):
    """KPI HTML per la sezione bontà stima."""
    if summary["n_confronto"] == 0:
        return (
            '<p class="sub"><em>Nessuna card in stato Acronimi Done con ore stimate '
            "e totale ore lavorate confrontabili.</em></p>"
        )
    media = summary["media_delta"]
    media_abs = summary["media_abs_delta"]
    media_txt = f"{media:+.1f}".replace(".", ",")
    media_abs_txt = f"{media_abs:.1f}".replace(".", ",")
    soglia = summary["soglia_ore"]
    return f"""<div class="kpis">
    <div class="kpi"><b>{summary["n_done"]}</b><span>Card Acronimi Done</span></div>
    <div class="kpi"><b>{summary["n_confronto"]}</b><span>Con stima e ore lavorate</span></div>
    <div class="kpi"><b>{media_txt}</b><span>Media delta ore (stimate − lavorate)</span></div>
    <div class="kpi"><b>{media_abs_txt}</b><span>Scostamento medio assoluto (ore)</span></div>
    <div class="kpi"><b>{summary["n_in_linea"]}</b><span>In linea (|delta| ≤ {soglia:g} h)</span></div>
    <div class="kpi"><b>{summary["n_sotto_stima"]}</b><span>Sotto stima (lavorate meno)</span></div>
    <div class="kpi"><b>{summary["n_sopra_stima"]}</b><span>Oltre stima (lavorate di più)</span></div>
  </div>"""


def status_escluso_da_export(status):
    return normalizza_testo(status, compatta_spazi=True) in STATUS_ESCLUSI_EXPORT


def filtra_card_per_export(card):
    return [
        record
        for record in card
        if not status_escluso_da_export(record.get("Status", ""))
    ]


def righe_export(card):
    """Una riga per card: Title, Status, Start Date, End Date, Tags (col. E)."""
    return [
        {col: record.get(col, "") for col in COLONNE_EXPORT}
        for record in filtra_card_per_export(card)
    ]


def fill_export_per_status(status):
    chiave = normalizza_testo(status, compatta_spazi=True).lower()
    return EXPORT_STATUS_FILLS.get(chiave)


def applica_bordo_riga_export(ws, row, min_col, max_col):
    """Bordo blu perimetrale alla riga e divisori blu chiaro tra le colonne."""
    for col in range(min_col, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.border = Border(
            left=EXPORT_BLUE_BORDER if col == min_col else None,
            right=EXPORT_COL_DIVIDER if col < max_col else EXPORT_BLUE_BORDER,
            top=EXPORT_BLUE_BORDER,
            bottom=EXPORT_BLUE_BORDER,
        )


def formatta_foglio_export(ws):
    """Colora A–E per Status (col. B), centra celle, bordi riga e colonne."""
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    max_col = min(ws.max_column, EXPORT_COL_LAST)
    for row in range(1, ws.max_row + 1):
        fill = None
        if row >= 2:
            fill = fill_export_per_status(ws.cell(row=row, column=2).value)
        applica_bordo_riga_export(ws, row, 1, max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = center
            if fill is not None:
                cell.fill = fill


def aggiungi_footer_data(ws, gruppi):
    center = Alignment(horizontal="center", vertical="center")
    data_last = ws.max_row
    totals_row = data_last + 2
    ts_row = totals_row + 1

    tot_estimate = 0.0
    tot_waiting = 0.0
    tot_lavorazione = 0.0
    ha_estimate = False
    ha_waiting = False
    ha_lavorazione = False
    for start, _end in gruppi:
        giornate_stimate = parse_numero(
            ws.cell(row=start, column=COL_GIORNATE_STIMATE).value
        )
        waiting = gg_da_hh(
            parse_numero(ws.cell(row=start, column=COL_TOTALE_WAITING_HH).value)
        )
        lavorazione = gg_da_hh(
            parse_numero(ws.cell(row=start, column=COL_TOTALE_WORKING_HH).value)
        )
        if giornate_stimate is not None:
            tot_estimate += giornate_stimate
            ha_estimate = True
        if waiting is not None:
            tot_waiting += waiting
            ha_waiting = True
        if lavorazione is not None:
            tot_lavorazione += lavorazione
            ha_lavorazione = True

    ws.cell(row=totals_row, column=1).value = len(gruppi)
    ws.cell(row=totals_row, column=1).alignment = center
    if ha_estimate:
        ws.cell(row=totals_row, column=COL_GIORNATE_STIMATE).value = tot_estimate
        ws.cell(row=totals_row, column=COL_GIORNATE_STIMATE).alignment = center
    if ha_waiting:
        ws.cell(row=totals_row, column=COL_TOTALE_WAITING).value = tot_waiting
        ws.cell(row=totals_row, column=COL_TOTALE_WAITING).alignment = center
    if ha_lavorazione:
        ws.cell(row=totals_row, column=COL_TOTALE_WORKING).value = tot_lavorazione
        ws.cell(row=totals_row, column=COL_TOTALE_WORKING).alignment = center

    ws.cell(row=ts_row, column=1).value = datetime.now().strftime(
        "%d/%m/%Y %H:%M:%S"
    )


def crea_foglio_stat(wb, riepilogo):
    ws = wb.create_sheet(STAT_SHEET)
    center = Alignment(horizontal="center", vertical="center")
    ws.cell(row=1, column=1).value = "Status"
    ws.cell(row=1, column=2).value = "Conteggio"
    ws.cell(row=1, column=1).alignment = center
    ws.cell(row=1, column=2).alignment = center

    conteggi = Counter(
        r["status"] if r["status"] else "(vuoto)" for r in riepilogo
    )
    for idx, (status, count) in enumerate(sorted(conteggi.items()), start=2):
        ws.cell(row=idx, column=1).value = status
        ws.cell(row=idx, column=2).value = count
        ws.cell(row=idx, column=1).alignment = center
        ws.cell(row=idx, column=2).alignment = center


def allinea_colonna_tag_temporali(ws, max_row):
    """Allinea a sinistra la colonna TAG Temporali (solo righe dati)."""
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for row in range(DATA_FIRST_ROW, max_row + 1):
        ws.cell(row=row, column=COL_TAG).alignment = left


def legenda_colonne_data_all():
    """Testi riga 2: significato di ogni colonna del foglio data-all."""
    non_usato = "Non Utilizzato"
    da_lyra_glenn = "Da Lyra Glenn"
    return {
        1: "Acronimo",
        2: "Stato Acronimo",
        3: "Assignee",
        4: non_usato,
        COL_END_DATE: non_usato,
        COL_GIORNATE_STIMATE: da_lyra_glenn,
        COL_ORE_STIMATE: da_lyra_glenn,
        COL_PRIORITY: non_usato,
        COL_TAGS_ORIG: "Campo Tags",
        COL_INIZIO_LAVORAZIONE: "Da inizio attivita' ad oggi",
        COL_TOTALE_WAITING: "Giorni di attesa",
        COL_TOTALE_WAITING_HH: "Ore di attesa",
        COL_TOTALE_WORKING: "Giorni Lavorati",
        COL_TOTALE_WORKING_HH: "Ore Lavorate",
        COL_REWORK_TIME_GG: "Giorni per rework",
        COL_REWORK_TIME: "Ore per Rework",
        COL_FIX_TIME_GG: "Giorni per Fix",
        COL_FIX_TIME: "Ore per Fix",
        COL_PERCENT_STIMATO_LAVORATO: "",
        COL_GIORNI: "Lavorati + Rework + Fix (gg)",
        COL_TOTALE_ORE: "Lavorati + Rework + Fix (hh)",
        COL_TIMEOUT: LEGENDA_TIMEOUT_GIORNI,
        COL_TIMEOUT_PROD: LEGENDA_TIMEOUT_GIORNI,
        COL_TAG: "Testo del tag # della riga",
        COL_DELTA_GIORNI_TAG: "Delta gg riga",
        COL_ORE: "Delta hh riga",
        COL_DELTA_GIORNI: DELTA_CARD_LEGEND_RIGA2,
        COL_DELTA_ORE: DELTA_CARD_LEGEND_RIGA2,
        COL_DESCRIPTION: "Description MIRO (merge per card)",
    }


def aggiungi_riga_legenda_colonne(ws):
    """Inserisce riga 2 con descrizione colonne sotto le intestazioni."""
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.insert_rows(DATA_LEGEND_ROW)
    for col, testo in legenda_colonne_data_all().items():
        cella = ws.cell(row=DATA_LEGEND_ROW, column=col)
        cella.value = testo
        if col in (COL_TAG, COL_DESCRIPTION):
            cella.alignment = left
        else:
            cella.alignment = center


def formatta_foglio_dati(ws):
    ws.cell(row=DATA_HEADER_ROW, column=COL_GIORNATE_STIMATE).value = GIORNATE_STIMATE_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_ORE_STIMATE).value = ORE_STIMATE_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_INIZIO_LAVORAZIONE).value = (
        INIZIO_LAVORAZIONE_COL
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_TOTALE_WAITING).value = TOTALE_WAITING_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TOTALE_WAITING_HH).value = (
        TOTALE_WAITING_HH_COL
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_TOTALE_WORKING).value = TOTALE_WORKING_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TOTALE_WORKING_HH).value = (
        TOTALE_WORKING_HH_COL
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_REWORK_TIME_GG).value = REWORK_TIME_GG_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_REWORK_TIME).value = REWORK_TIME_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_FIX_TIME_GG).value = FIX_TIME_GG_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_FIX_TIME).value = FIX_TIME_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_PERCENT_STIMATO_LAVORATO).value = (
        PERCENT_STIMATO_LAVORATO_COL
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_GIORNI).value = TOTALE_LAVORATE_GG_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TOTALE_ORE).value = TOTALE_LAVORATE_HH_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TIMEOUT).value = TIMEOUT_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TIMEOUT_PROD).value = TIMEOUT_PROD_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_TAG).value = TAG_TEMPORALI_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_DELTA_GIORNI_TAG).value = (
        DELTA_GIORNI_TAG_HEADER
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_ORE).value = ORE_COL
    ws.cell(row=DATA_HEADER_ROW, column=COL_DELTA_GIORNI).value = (
        DELTA_GIORNI_CARD_HEADER
    )
    ws.cell(row=DATA_HEADER_ROW, column=COL_DELTA_ORE).value = DELTA_ORE_CARD_HEADER
    aggiungi_riga_legenda_colonne(ws)
    gruppi = formatta_foglio_card(ws)
    applica_valori_delta_giorni_tag_righe(ws, ws.max_row)
    aggiungi_footer_data(ws, gruppi)
    applica_sfondo_colonna_grigio(ws, COL_GIORNATE_STIMATE, ws.max_row)
    applica_sfondo_colonna_grigio(ws, COL_GIORNI, ws.max_row)
    allinea_colonna_tag_temporali(ws, ws.max_row)
    return gruppi


def indice_ordinamento_status_data_all(status):
    """Indice per ordinamento foglio data-all (status sconosciuti in coda)."""
    testo = normalizza_testo(status, compatta_spazi=True).lower()
    for i, label in enumerate(STATUS_ORDINE_DATA_ALL):
        if testo == label.lower():
            return i
    return len(STATUS_ORDINE_DATA_ALL)


def ordina_righe_data_all(righe):
    """Ordina gruppi card per Status (ordine custom) e prima riga Title alfabetica."""
    if not righe:
        return righe

    gruppi = []
    gruppo = [righe[0]]
    for riga in righe[1:]:
        if normalizza_testo(riga.get("Title", "")) == normalizza_testo(
            gruppo[0].get("Title", "")
        ):
            gruppo.append(riga)
        else:
            gruppi.append(gruppo)
            gruppo = [riga]
    gruppi.append(gruppo)

    def chiave_gruppo(gruppo_card):
        prima = gruppo_card[0]
        titolo = (prima_riga_colonna(prima.get("Title")) or "").lower()
        return (
            indice_ordinamento_status_data_all(prima.get("Status", "")),
            titolo,
        )

    gruppi.sort(key=chiave_gruppo)
    ordinate = []
    for gruppo_card in gruppi:
        ordinate.extend(gruppo_card)
    return ordinate


def riga_waiting_riferimento(ws, start, end):
    """
    Riga del tag # Waiting di riferimento: ultimo tag operativo se è Waiting,
    altrimenti l'ultimo # Waiting del gruppo (stessa logica della colorazione Ore).
    """
    row_op = ultima_riga_tag_operativo(ws, start, end)
    if row_op is not None and is_tag_waiting(
        ws.cell(row=row_op, column=COL_TAG).value
    ):
        return row_op
    for row in range(end, start - 1, -1):
        if is_tag_waiting(ws.cell(row=row, column=COL_TAG).value):
            return row
    return None


def stato_waiting_riga_riferimento(ws, start, end):
    """Valore col. TAG Temporali (W in data-all) sulla riga # Waiting di riferimento."""
    row = riga_waiting_riferimento(ws, start, end)
    if row is None:
        return ""
    valore = ws.cell(row=row, column=COL_TAG).value
    if valore is None:
        return ""
    return valore


def righe_time_waiting(ws, gruppi):
    """Nome card, ore totali Waiting e TAG Temporali riga riferimento; esclude Abandoned."""
    righe = []
    for start, end in gruppi:
        if is_status_abandoned(ws.cell(row=start, column=COL_STATUS).value):
            continue
        ore = somma_colonna_ore_filtrata(ws, start, end, is_tag_waiting)
        if ore is None:
            continue
        nome = prima_riga_colonna(ws.cell(row=start, column=1).value) or ""
        stato = stato_waiting_riga_riferimento(ws, start, end)
        righe.append({"nome": nome, "ore": ore, "stato": stato})
    righe.sort(key=lambda r: (-r["ore"], r["nome"].lower()))
    return righe


def crea_foglio_time_waiting(wb, ws_data, gruppi):
    """Foglio time-Waiting: nome, ore totali Waiting e Stato (TAG Temporali col. W)."""
    ws = wb.create_sheet(TIME_WAITING_SHEET)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.cell(row=1, column=1).value = "Nome"
    ws.cell(row=1, column=2).value = ORE_COL
    ws.cell(row=1, column=3).value = "Stato"
    for col in (1, 2, 3):
        ws.cell(row=1, column=col).alignment = center

    for idx, riga in enumerate(righe_time_waiting(ws_data, gruppi), start=2):
        ws.cell(row=idx, column=1).value = riga["nome"]
        ws.cell(row=idx, column=2).value = riga["ore"]
        ws.cell(row=idx, column=3).value = riga["stato"]
        ws.cell(row=idx, column=1).alignment = center
        ws.cell(row=idx, column=2).alignment = center
        ws.cell(row=idx, column=3).alignment = left


def status_escluso_export_data(status):
    """True se lo Status MIRO non deve comparire nel foglio exportData."""
    testo = normalizza_testo(status, compatta_spazi=True)
    if not testo:
        return False
    if testo.lower() in {s.lower() for s in EXPORT_DATA_STATUS_ESCLUSI}:
        return True
    return is_status_new_to_be_verified(status)


def elimina_gruppi_status_esclusi_export_data(ws, gruppi):
    """Rimuove i gruppi card con Status in EXPORT_DATA_STATUS_ESCLUSI."""
    righe = []
    for start, end in gruppi:
        if status_escluso_export_data(ws.cell(row=start, column=COL_STATUS).value):
            righe.extend(range(start, end + 1))
    if not righe:
        return gruppi
    for row in sorted(set(righe), reverse=True):
        ws.delete_rows(row, 1)
    return gruppi_righe_per_title(ws)


def colonna_export_data(col_data_all):
    """Indice colonna su exportData dopo le colonne escluse (indici data-all)."""
    if col_data_all in EXPORT_DATA_COL_ESCLUSE_SET:
        return None
    return col_data_all - sum(
        1 for c in EXPORT_DATA_COL_ESCLUSE_SET if c < col_data_all
    )


def rimuovi_tutte_celle_unite(ws):
    """Elimina tutti i merge (necessario dopo delete_cols: openpyxl non riallinea i range)."""
    ws.merged_cells = MultiCellRange()


def is_tag_escluso_da_export_data(tag):
    """Tag da svuotare in exportData (col. W)."""
    if not tag:
        return False
    return (
        is_tag_waiting(tag)
        or is_tag_assignee(tag)
        or is_tag_working(tag)
        or is_tag_fix(tag)
        or is_tag_timeout_operativo(tag)
        or is_tag_rework(tag)
        or is_tag_nota(tag)
        or is_tag_notab(tag)
        or is_riga_tag_nota(tag)
        or is_riga_tag_notab(tag)
    )


def riga_tag_operativo_escluso_export(ws, row):
    """True se il TAG Temporali (col. W) è tra quelli esclusi da exportData."""
    if row < DATA_FIRST_ROW:
        return False
    col_tag = colonna_export_data(COL_TAG)
    if not col_tag:
        return False
    tag = ws.cell(row=row, column=col_tag).value
    return is_tag_escluso_da_export_data(tag)


def _riga_destinazione_card_export(row, start, end):
    """Riga dello stesso gruppo card (sopra, sotto o prima riga del gruppo)."""
    if row > start:
        return row - 1
    if row < end:
        return row + 1
    return start


def preserva_valori_av_export_per_riga(ws, row, start, end):
    """
    Copia valori colonne A–V dalla riga verso una riga dello stesso acronimo
    se la destinazione è vuota (evita perdita dati card quando si pulisce il TAG).
    """
    dest = _riga_destinazione_card_export(row, start, end)
    for col_orig in range(1, COL_TIMEOUT_PROD + 1):
        col = colonna_export_data(col_orig)
        if not col:
            continue
        val = ws.cell(row=row, column=col).value
        if val is None:
            continue
        dst = ws.cell(row=dest, column=col)
        if dst.value is None:
            dst.value = val


def pulisci_celle_tag_esclusi_export_data(ws, gruppi):
    """
    Svuota TAG Temporali (W) e delta di riga (X–Y) sui tag esclusi;
    sulle sotto-righe azzera B–R (non Title: serve al raggruppamento exportData).
    """
    col_clear = tuple(
        c
        for col in (COL_TAG, COL_DELTA_GIORNI_TAG, COL_ORE)
        if (c := colonna_export_data(col)) is not None
    )
    gruppo_per_riga = {}
    for start, end in gruppi:
        for r in range(start, end + 1):
            gruppo_per_riga[r] = (start, end)

    for row in range(DATA_FIRST_ROW, ws.max_row + 1):
        if row not in gruppo_per_riga:
            continue
        if not riga_tag_operativo_escluso_export(ws, row):
            continue
        start, end = gruppo_per_riga[row]
        preserva_valori_av_export_per_riga(ws, row, start, end)
        for col in col_clear:
            cell = ws.cell(row=row, column=col)
            cell.value = None
            cell.fill = PatternFill()
        if row != start:
            for col_orig in range(1, COL_CARD_END + 1):
                if col_orig == 1:
                    continue
                col = colonna_export_data(col_orig)
                if col:
                    ws.cell(row=row, column=col).value = None


def riga_export_senza_dati(ws, row):
    """True se la riga non ha valori in nessuna colonna del foglio exportData."""
    if row <= DATA_HEADER_ROW:
        return False
    last = ws.max_column
    for col in range(1, last + 1):
        val = ws.cell(row=row, column=col).value
        if val is not None and str(val).strip() != "":
            return False
    return True


def riga_export_solo_acronimo(ws, row):
    """True se in col. A c'è solo l'acronimo e nessun altro campo."""
    if row <= DATA_HEADER_ROW:
        return False
    if not normalizza_testo(ws.cell(row=row, column=1).value):
        return False
    for col in range(2, ws.max_column + 1):
        val = ws.cell(row=row, column=col).value
        if val is not None and str(val).strip() != "":
            return False
    return True


def unifica_export_data_una_riga_per_acronimo(ws, gruppi):
    """
    Porta tutti i valori del gruppo sulla prima riga e rimuove le sotto-righe
    (evita disallineamento dopo merge verticali).
    """
    for start, end in sorted(gruppi, key=lambda g: g[0], reverse=True):
        if end <= start:
            continue
        for col in range(1, ws.max_column + 1):
            valore = None
            ultimo_status = None
            for row in range(start, end + 1):
                v = ws.cell(row=row, column=col).value
                if v is None or str(v).strip() == "":
                    continue
                if col == 1:
                    if valore is None:
                        valore = v
                elif col == 2:
                    ultimo_status = v
                elif valore is None:
                    valore = v
            if col == 2 and ultimo_status is not None:
                valore = ultimo_status
            ws.cell(row=start, column=col).value = valore
        for row in range(end, start, -1):
            ws.delete_rows(row, 1)
    first_row = _first_row_dati_export(ws)
    da_cancellare = []
    for row in range(first_row, ws.max_row + 1):
        if riga_export_senza_dati(ws, row) or riga_export_solo_acronimo(ws, row):
            da_cancellare.append(row)
    for row in sorted(set(da_cancellare), reverse=True):
        ws.delete_rows(row, 1)
    return _gruppi_lettura_export_data(ws)


def elimina_righe_vuote_export_data(ws, gruppi):
    """Elimina righe dati rimaste vuote dopo la pulizia dei tag esclusi."""
    da_cancellare = []
    for start, end in gruppi:
        for row in range(start, end + 1):
            if riga_export_senza_dati(ws, row):
                da_cancellare.append(row)
    for row in sorted(set(da_cancellare), reverse=True):
        ws.delete_rows(row, 1)


def riga_inizio_attivita_gruppo_export(ws, start, end):
    """Riga del gruppo con tag '# Inizio Attivita'' in TAG Temporali (exportData)."""
    col_tag = colonna_export_data(COL_TAG)
    if col_tag:
        for row in range(start, end + 1):
            if is_tag_inizio_attivita(ws.cell(row=row, column=col_tag).value):
                return row
    return start


def riga_tag_done_export(ws, row):
    """True se la riga exportData ha '# Done' in TAG Temporali."""
    col_tag = colonna_export_data(COL_TAG)
    if not col_tag:
        return False
    return is_tag_done_temporale(ws.cell(row=row, column=col_tag).value)


def riga_tag_production_export(ws, row):
    """True se la riga exportData ha '# Production' in TAG Temporali."""
    col_tag = colonna_export_data(COL_TAG)
    if not col_tag:
        return False
    return is_tag_production(ws.cell(row=row, column=col_tag).value)


def riga_tag_rilascio_export(ws, row):
    """True se la riga exportData ha '# Rilascio' in TAG Temporali."""
    col_tag = colonna_export_data(COL_TAG)
    if not col_tag:
        return False
    return is_tag_rilascio(ws.cell(row=row, column=col_tag).value)


def ripristina_title_gruppi_export_data(ws, gruppi):
    """
    Reimposta Title (col. A) su tutte le righe di ogni gruppo data-all,
    così gruppi_righe_per_title resta continuo dopo la pulizia tag esclusi.
    """
    for start, end in gruppi:
        if start > ws.max_row:
            continue
        title = ws.cell(row=start, column=1).value
        if title is None or str(title).strip() == "":
            continue
        for row in range(start, min(end, ws.max_row) + 1):
            ws.cell(row=row, column=1).value = title


def gruppi_export_data_per_acronimo(ws):
    """Righe consecutive exportData con lo stesso acronimo in col. A."""
    gruppi = []
    first_row = _first_row_dati_export(ws)
    if ws.max_row < first_row:
        return gruppi
    row = first_row
    while row <= ws.max_row:
        title = ws.cell(row=row, column=1).value
        if title is None or str(title).strip() == "":
            row += 1
            continue
        start = row
        while row + 1 <= ws.max_row and ws.cell(row=row + 1, column=1).value == title:
            row += 1
        gruppi.append((start, row))
        row += 1
    return gruppi


def allinea_gruppi_acronimo_export_data(ws):
    """
    Col. A sulle righe # Production / # Done senza Title e restituisce i gruppi acronimo.
    """
    col_tag = colonna_export_data(COL_TAG)
    acronimo = None
    start = None
    for row in range(DATA_FIRST_ROW, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        titolo = normalizza_testo(val)
        tag_val = ws.cell(row=row, column=col_tag).value if col_tag else None
        has_tag = bool(normalizza_testo(tag_val))
        if titolo:
            nome = _nome_acronimo_da_title(titolo) or prima_riga_colonna(val) or titolo
            if nome == "(senza title)":
                nome = prima_riga_colonna(val) or nome
            ws.cell(row=row, column=1).value = nome
            if start is None or nome != acronimo:
                acronimo = nome
                start = row
        elif has_tag and acronimo and start is not None:
            ws.cell(row=row, column=1).value = acronimo
        elif start is not None and not titolo and not has_tag:
            start = None
            acronimo = None
    return gruppi_export_data_per_acronimo(ws)


def normalizza_title_colonna_a_export_data(ws, gruppi):
    """Colonna A exportData: solo prima riga del Title (nome acronimo, senza commenti sotto)."""
    for start, end in gruppi:
        if start > ws.max_row:
            continue
        raw = ws.cell(row=start, column=1).value
        if raw is None or str(raw).strip() == "":
            continue
        nome = _nome_acronimo_da_title(str(raw))
        if nome == "(senza title)":
            nome = prima_riga_colonna(raw) or nome
        for row in range(start, min(end, ws.max_row) + 1):
            ws.cell(row=row, column=1).value = nome


def consolida_gruppo_export_su_inizio_attivita(ws, gruppi):
    """
    exportData: per ogni acronimo, copia A–V e Z–AA dal gruppo sulla riga
    # Inizio Attività; rimuove le altre righe del gruppo (stesso Title),
    salvo '# Done', '# Production' e '# Rilascio' in TAG Temporali.
    """
    righe_da_cancellare = []
    for start, end in gruppi:
        dest = riga_inizio_attivita_gruppo_export(ws, start, end)
        for col_orig in EXPORT_DATA_COLONNE_CONSOLIDA:
            col = colonna_export_data(col_orig)
            if not col:
                continue
            valore = None
            for row in range(start, end + 1):
                v = ws.cell(row=row, column=col).value
                if v is not None and str(v).strip() != "":
                    valore = v
            if valore is not None:
                ws.cell(row=dest, column=col).value = valore
        for row in range(start, end + 1):
            if row == dest:
                continue
            if riga_tag_done_export(ws, row):
                continue
            if riga_tag_production_export(ws, row):
                continue
            if riga_tag_rilascio_export(ws, row):
                continue
            righe_da_cancellare.append(row)
    for row in sorted(set(righe_da_cancellare), reverse=True):
        ws.delete_rows(row, 1)


def applica_merge_gruppi_export_data(ws, gruppi):
    """
    Ricrea i merge verticali su exportData con indici colonna corretti.
    Senza questo passo, i merge di % Stimato ecc. restano sulle lettere vecchie
    e coprono TAG Temporali / Delta ore sulle righe tag.
    """
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    middle = Alignment(vertical="center", wrap_text=True)
    center_export = {colonna_export_data(c) for c in CENTER_COLS}
    center_export.discard(None)
    colonne_merge_card = tuple(
        c
        for col in range(1, COL_CARD_END + 1)
        if (c := colonna_export_data(col)) is not None
    )
    colonne_merge_vert = ()
    last_col = colonna_export_data(EXPORT_DATA_COL_ANCHOR_FOGLIO)

    for start, end in gruppi:
        if end > start:
            for col in colonne_merge_card:
                ws.merge_cells(
                    start_row=start,
                    start_column=col,
                    end_row=end,
                    end_column=col,
                )
                merged = ws.cell(row=start, column=col)
                if col in center_export:
                    merged.alignment = center
                else:
                    merged.alignment = middle
            for col in colonne_merge_vert:
                ws.merge_cells(
                    start_row=start,
                    start_column=col,
                    end_row=end,
                    end_column=col,
                )
                ws.cell(row=start, column=col).alignment = (
                    center if col in center_export else middle
                )
def _data_produzione_da_tag_righe(tag_righe):
    """Prima data da tag # Production / # Produzione tra i TAG Temporali."""
    for tag in tag_righe:
        if is_tag_production(tag):
            data = _data_prima_in_tag_temporale(tag)
            if data:
                return data
    return None


def _data_rilascio_da_tag_righe(tag_righe):
    """Prima data da tag '# Rilascio - <data>' tra i TAG Temporali."""
    for tag in tag_righe:
        if is_tag_rilascio(tag):
            data = _data_prima_in_tag_temporale(tag)
            if data:
                return data
    return None


def _conta_tag_gruppo_data_all(ws_src, start, end, pred):
    """Conteggio righe TAG Temporali nel gruppo su data-all."""
    n = 0
    for row in range(start, end + 1):
        tag = ws_src.cell(row=row, column=COL_TAG).value
        if tag and pred(tag):
            n += 1
    return n


def _elenco_gruppi_data_all_exportabile(ws_src, gruppi_src):
    """Gruppi data-all nell'ordine del foglio, esclusi gli Status non export."""
    elenco = []
    for start, end in gruppi_src:
        if status_escluso_export_data(
            ws_src.cell(row=start, column=COL_STATUS).value
        ):
            continue
        raw = ws_src.cell(row=start, column=1).value
        nome = _nome_acronimo_da_title(normalizza_testo(raw) or "")
        if nome == "(senza title)":
            nome = prima_riga_colonna(raw) or nome
        if nome == "(senza title)":
            continue
        elenco.append((nome, start, end))
    return elenco


def _abbina_gruppo_data_all_export(nome_export, elenco, gia_usati):
    """Abbina il gruppo export al successivo gruppo data-all con stesso acronimo."""
    chiave = normalizza_testo(nome_export).lower()
    if not chiave:
        return None
    for i, (nome, start, end) in enumerate(elenco):
        if i in gia_usati:
            continue
        if nome.lower() == chiave:
            gia_usati.add(i)
            return start, end
    return None


def _tag_righe_gruppo_data_all(ws_src, start, end):
    """TAG Temporali su data-all + righe #… nel Title multilinea."""
    tag_righe = []
    for row in range(start, end + 1):
        tag = ws_src.cell(row=row, column=COL_TAG).value
        if tag and str(tag).strip():
            tag_righe.append(tag)
    title = ws_src.cell(row=start, column=1).value
    if title:
        presenti = {str(t).strip() for t in tag_righe}
        for tag in estrai_tag_temporali(str(title)):
            t = tag.strip()
            if t and t not in presenti:
                tag_righe.append(tag)
    return tag_righe


def applica_colonne_inizio_done_export_data(ws, gruppi, ws_src=None, gruppi_src=None):
    """
    exportData: colonne finali (date e conteggi tag) per gruppo acronimo.
    I conteggi Rework/Fix si leggono da data-all prima della pulizia righe tag.
    """
    col_base = colonna_export_data(EXPORT_DATA_COL_ANCHOR_FOGLIO)
    if not col_base:
        return
    col_inizio = col_base + 1
    col_rilascio = col_base + 2
    col_done = col_base + 3
    col_prod = col_base + 4
    col_rework = col_base + 5
    col_fix = col_base + 6
    col_tag = colonna_export_data(COL_TAG)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    header_extra = (
        (col_inizio, EXPORT_DATA_COL_INIZIO_ATTIVITA),
        (col_rilascio, EXPORT_DATA_COL_RILASCIO),
        (col_done, EXPORT_DATA_COL_DONE_RILASCIO),
        (col_prod, EXPORT_DATA_COL_PRODUZIONE),
        (col_rework, EXPORT_DATA_COL_REWORK),
        (col_fix, EXPORT_DATA_COL_FIX),
    )
    for col, titolo in header_extra:
        ws.cell(row=DATA_HEADER_ROW, column=col).value = titolo
        ws.cell(row=DATA_HEADER_ROW, column=col).alignment = center

    elenco_src = None
    usati_src = set()
    if ws_src is not None and gruppi_src is not None:
        elenco_src = _elenco_gruppi_data_all_exportabile(ws_src, gruppi_src)

    for start, end in gruppi:
        if start > ws.max_row:
            continue
        tag_righe = []
        if col_tag:
            for row in range(start, min(end, ws.max_row) + 1):
                tag_righe.append(ws.cell(row=row, column=col_tag).value)
        span = None
        n_rework = 0
        n_fix = 0
        if elenco_src is not None:
            nome = ws.cell(row=start, column=1).value
            span = _abbina_gruppo_data_all_export(nome, elenco_src, usati_src)
            if span:
                s_src, e_src = span
                tag_righe = _tag_righe_gruppo_data_all(ws_src, s_src, e_src)
                n_rework = _conta_tag_gruppo_data_all(ws_src, s_src, e_src, is_tag_rework)
                n_fix = _conta_tag_gruppo_data_all(ws_src, s_src, e_src, is_tag_fix)
        inizio, done = _finestra_attivita_da_tag_righe(tag_righe)
        rilascio = _data_rilascio_da_tag_righe(tag_righe)
        produzione = _data_produzione_da_tag_righe(tag_righe)

        ws.cell(row=start, column=col_inizio).value = (
            formatta_data_gg_mm_aaaa(inizio) if inizio else None
        )
        ws.cell(row=start, column=col_rilascio).value = (
            formatta_data_gg_mm_aaaa(rilascio) if rilascio else None
        )
        ws.cell(row=start, column=col_done).value = (
            formatta_data_gg_mm_aaaa(done) if done else None
        )
        ws.cell(row=start, column=col_prod).value = (
            formatta_data_gg_mm_aaaa(produzione) if produzione else None
        )
        if ws_src is not None and gruppi_src is not None and span:
            ws.cell(row=start, column=col_rework).value = n_rework
            ws.cell(row=start, column=col_fix).value = n_fix
        else:
            ws.cell(row=start, column=col_rework).value = None
            ws.cell(row=start, column=col_fix).value = None


def applica_colonna_asterisco_timeout_export_data(ws, gruppi, ws_src, gruppi_src):
    """
    exportData: colonna senza intestazione; '*' centrato se Timeout Done (gg) su data-all è in fascia rossa.
    """
    col_base = colonna_export_data(EXPORT_DATA_COL_ANCHOR_FOGLIO)
    if not col_base:
        return
    col_asterisco = col_base + 7
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.cell(row=DATA_HEADER_ROW, column=col_asterisco).value = None

    elenco_src = None
    usati_src = set()
    if ws_src is not None and gruppi_src is not None:
        elenco_src = _elenco_gruppi_data_all_exportabile(ws_src, gruppi_src)

    for start, end in gruppi:
        if start > ws.max_row:
            continue
        cella = ws.cell(row=start, column=col_asterisco)
        cella.value = None
        cella.alignment = center
        if elenco_src is None:
            continue
        nome = ws.cell(row=start, column=1).value
        span = _abbina_gruppo_data_all_export(nome, elenco_src, usati_src)
        if not span:
            continue
        s_src, _e_src = span
        giorni = ws_src.cell(row=s_src, column=COL_TIMEOUT).value
        if timeout_gg_richiede_asterisco_export(giorni):
            cella.value = EXPORT_DATA_ASTERISCO_TIMEOUT


def rimuovi_colonna_tag_export_data(ws):
    """Elimina col. TAG Temporali dal foglio exportData."""
    col = colonna_export_data(COL_TAG)
    if col:
        ws.delete_cols(col, 1)


def ripulisci_bordi_export_data(ws):
    """Nessun bordo su exportData (niente riquadri rossi)."""
    vuoto = Border()
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).border = vuoto


def _first_row_dati_export(ws):
    """Prima riga dati su exportData (dopo legenda se ancora presente)."""
    if ws.max_row >= DATA_LEGEND_ROW and normalizza_testo(
        ws.cell(row=DATA_LEGEND_ROW, column=1).value
    ) == "Acronimo":
        return DATA_FIRST_ROW
    return EXPORT_DATA_FIRST_ROW


def _gruppi_lettura_export_data(ws):
    """Gruppi (start, end) sul foglio exportData senza modificare il worksheet."""
    return gruppi_export_data_per_acronimo(ws)


def _testo_cella_export_per_intestazione(ws, row, nome_intestazione):
    """Valore testuale su exportData (riga dati, intestazione riga 1)."""
    nome_cercato = normalizza_testo(nome_intestazione)
    if not nome_cercato:
        return None
    for col in range(1, ws.max_column + 1):
        nome = normalizza_testo(ws.cell(row=DATA_HEADER_ROW, column=col).value)
        if nome != nome_cercato:
            continue
        val = ws.cell(row=row, column=col).value
        if val is None or str(val).strip() == "":
            return None
        if isinstance(val, float) and val == int(val):
            val = int(val)
        return str(val).strip()
    return None


def _sezione_acronimo_documento_export(
    ws, start, end, note=None, campi_ordine=DOCX_CAMPI_ORDINE_DOC
):
    """Campi docx per acronimo (ordine campi_ordine, default DOCX_CAMPI_ORDINE_DOC)."""
    acronimo = normalizza_testo(ws.cell(row=start, column=1).value) or "(senza title)"
    campi = []
    for nome in campi_ordine:
        if nome == "Note":
            if note:
                campi.append(("Note", note))
            continue
        if nome in DOCX_CAMPI_SEMPRE_RIGA:
            if nome in DOCX_CAMPI_VALORE_VUOTO_DOC:
                val = ""
            else:
                val = _testo_cella_export_per_intestazione(ws, start, nome) or ""
            campi.append((nome, val))
            continue
        testo = _testo_cella_export_per_intestazione(ws, start, nome)
        if testo:
            campi.append((nome, testo))
    return acronimo, campi


def _docx_paragrafo(testo, style=None):
    testo = xml_escape(testo or "")
    ppr = f"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>" if style else ""
    return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{testo}</w:t></w:r></w:p>'


def _docx_bookmark_name_acronimo(acronimo, nomi_gia_usati):
    """Nome bookmark Word valido e univoco per link interni verso l'Heading1."""
    etichetta = normalizza_testo(acronimo) or "senza_title"
    slug = re.sub(r"[^\w]+", "_", etichetta, flags=re.UNICODE).strip("_")
    if not slug:
        slug = "senza_title"
    if slug[0].isdigit():
        slug = f"x_{slug}"
    base = f"acr_{slug}"[:35]
    nome = base
    n = 2
    while nome in nomi_gia_usati:
        suffisso = f"_{n}"
        nome = (base[: 40 - len(suffisso)] + suffisso) if len(base) + len(suffisso) > 40 else base + suffisso
        n += 1
    nomi_gia_usati.add(nome)
    return nome


def _docx_paragrafo_heading1_bookmark(acronimo, bookmark_id, bookmark_name):
    testo = xml_escape(acronimo or "")
    nome = xml_escape(bookmark_name)
    return (
        f'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
        f'<w:bookmarkStart w:id="{bookmark_id}" w:name="{nome}"/>'
        f'<w:r><w:t xml:space="preserve">{testo}</w:t></w:r>'
        f'<w:bookmarkEnd w:id="{bookmark_id}"/>'
        f"</w:p>"
    )


def _docx_indice_acronimi_collegamenti(voci):
    """Un paragrafo: acronimi separati da «, » con hyperlink al rispettivo Heading1."""
    if not voci:
        return _docx_paragrafo("")
    parti = ["<w:p>"]
    for i, (etichetta, anchor) in enumerate(voci):
        if i > 0:
            parti.append('<w:r><w:t xml:space="preserve">, </w:t></w:r>')
        lab = xml_escape(etichetta)
        anc = xml_escape(anchor)
        parti.append(
            f'<w:hyperlink w:anchor="{anc}" w:history="1">'
            f'<w:r><w:rPr><w:u w:val="single"/>'
            f'<w:color w:val="0563C1"/></w:rPr>'
            f'<w:t xml:space="preserve">{lab}</w:t></w:r></w:hyperlink>'
        )
    parti.append("</w:p>")
    return "".join(parti)


def _docx_tab_value_pos_da_etichette(sezioni):
    """Posizione tab per allineare i valori dopo «etichetta:»."""
    lunghezze = []
    for _acronimo, campi in sezioni:
        for etichetta, valore in campi:
            lunghezze.append(len(f"{etichetta}:"))
    if not lunghezze:
        return DOCX_TAB_VALUE_DXA
    max_chars = max(lunghezze)
    return DOCX_TAB_INDENT_DXA + max_chars * 180


def _docx_runs_valore_multilinea(valore):
    """Run Word per il valore di un campo, con a capo se il testo è multilinea."""
    linee = str(valore or "").splitlines() or [""]
    parts = []
    for i, linea in enumerate(linee):
        if i:
            parts.append("<w:r><w:br/></w:r>")
        parts.append(
            f'<w:r><w:t xml:space="preserve">{xml_escape(linea)}</w:t></w:r>'
        )
    return "".join(parts)


def _docx_tab_stops_xml(tab_value_pos, valore_extra_tabs=0):
    parti = [
        f'<w:tab w:val="left" w:pos="{DOCX_TAB_INDENT_DXA}"/>',
        f'<w:tab w:val="left" w:pos="{tab_value_pos}"/>',
    ]
    for i in range(1, valore_extra_tabs + 1):
        parti.append(
            f'<w:tab w:val="left" w:pos="{tab_value_pos + i * DOCX_TAB_STEP_DXA}"/>'
        )
    return "".join(parti)


def _docx_riga_campo(etichetta, valore, tab_value_pos, valore_extra_tabs=0):
    et = xml_escape(f"{etichetta}:")
    val_runs = _docx_runs_valore_multilinea(valore)
    tab_stops = _docx_tab_stops_xml(tab_value_pos, valore_extra_tabs)
    tabs_verso_valore = "".join("<w:r><w:tab/></w:r>" for _ in range(1 + valore_extra_tabs))
    return (
        f'<w:p><w:pPr><w:tabs>{tab_stops}</w:tabs></w:pPr>'
        f"<w:r><w:tab/></w:r>"
        f'<w:r><w:t xml:space="preserve">{et}</w:t></w:r>'
        f"{tabs_verso_valore}"
        f"{val_runs}</w:p>"
    )


def _docx_riga_note(note_text):
    """Riga Note: etichetta, a capo, ogni riga del testo con tab iniziali (DOCX_NOTE_RIGHE_TABS)."""
    tab_stops = "".join(
        f'<w:tab w:val="left" w:pos="{DOCX_TAB_INDENT_DXA + i * DOCX_TAB_STEP_DXA}"/>'
        for i in range(DOCX_NOTE_RIGHE_TABS)
    )
    tab_righe = "".join("<w:r><w:tab/></w:r>" for _ in range(DOCX_NOTE_RIGHE_TABS))
    parts = [
        f'<w:p><w:pPr><w:tabs>{tab_stops}</w:tabs></w:pPr>',
        '<w:r><w:tab/></w:r>',
        '<w:r><w:t xml:space="preserve">Note:</w:t></w:r>',
    ]
    for linea in str(note_text or "").splitlines():
        parts.append("<w:r><w:br/></w:r>")
        parts.append(tab_righe)
        parts.append(
            f'<w:r><w:t xml:space="preserve">{xml_escape(linea)}</w:t></w:r>'
        )
    parts.append("</w:p>")
    return "".join(parts)


def _docx_riga_elenco(etichetta, righe, tab_value_pos):
    parts = [
        _docx_riga_campo(etichetta, righe[0], tab_value_pos) if righe else _docx_riga_campo(etichetta, "", tab_value_pos)
    ]
    for riga in righe[1:]:
        testo = xml_escape(f"• {riga}")
        parts.append(
            f'<w:p><w:pPr><w:tabs>'
            f'<w:tab w:val="left" w:pos="{DOCX_TAB_INDENT_DXA}"/>'
            f'<w:tab w:val="left" w:pos="{tab_value_pos}"/>'
            f"</w:tabs></w:pPr>"
            f"<w:r><w:tab/></w:r>"
            f"<w:r><w:tab/></w:r>"
            f'<w:r><w:t xml:space="preserve">{testo}</w:t></w:r></w:p>'
        )
    return "".join(parts)


def _docx_styles_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:styleId="Title" w:default="0">'
        "<w:name w:val=\"Title\"/>"
        '<w:basedOn w:val="Normal"/>'
        "<w:qFormat/>"
        '<w:rPr><w:b/><w:sz w:val="56"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Heading1" w:default="0">'
        "<w:name w:val=\"heading 1\"/>"
        '<w:basedOn w:val="Normal"/>'
        "<w:next w:val=\"Normal\"/>"
        "<w:qFormat/>"
        '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr>'
        "</w:style>"
        "</w:styles>"
    )


def titolo_documento_export_data():
    data_prod = datetime.now().strftime("%d-%m-%Y %H:%M")
    return f"{EXPORT_DATA_DOC_TITOLO_BASE}{data_prod}"


def _mappa_note_title_data_all(ws_src, gruppi_src):
    """Note testuali dalla colonna Title di data-all, per acronimo esportato."""
    mappa = {}
    for nome, start, _end in _elenco_gruppi_data_all_exportabile(ws_src, gruppi_src):
        nota = _note_da_title_excel(ws_src.cell(row=start, column=1).value)
        if nota:
            mappa[normalizza_testo(nome).lower()] = nota
    return mappa


def genera_documento_export_data(
    doc_path,
    ws_export,
    titolo_report=None,
    ws_src=None,
    gruppi_src=None,
    campi_ordine=DOCX_CAMPI_ORDINE_DOC,
):
    """
    Scrive un .docx (importabile in Google Docs) con una sezione per acronimo
    e i dati del foglio exportData.
    """
    gruppi = _gruppi_lettura_export_data(ws_export)
    note_per_acronimo = (
        _mappa_note_title_data_all(ws_src, gruppi_src)
        if ws_src is not None and gruppi_src is not None
        else {}
    )
    sezioni = []
    for s, e in gruppi:
        acr = normalizza_testo(ws_export.cell(row=s, column=1).value) or ""
        note = note_per_acronimo.get(acr.lower())
        sezioni.append(
            _sezione_acronimo_documento_export(
                ws_export, s, e, note=note, campi_ordine=campi_ordine
            )
        )
    titolo_report = normalizza_testo(titolo_report) or titolo_documento_export_data()
    tab_value_pos = _docx_tab_value_pos_da_etichette(sezioni)

    bookmark_nomi = set()
    voci_indice = [
        (acronimo, _docx_bookmark_name_acronimo(acronimo, bookmark_nomi))
        for acronimo, _campi in sezioni
    ]
    body = [
        _docx_paragrafo(titolo_report, style="Title"),
        _docx_paragrafo(""),
        _docx_indice_acronimi_collegamenti(voci_indice),
        _docx_paragrafo(""),
    ]
    bookmark_id = 0
    for (acronimo, campi), (_testo, bookmark_name) in zip(sezioni, voci_indice):
        bookmark_id += 1
        body.append(_docx_paragrafo_heading1_bookmark(acronimo, bookmark_id, bookmark_name))
        for etichetta, valore in campi:
            if etichetta == "Note":
                body.append(_docx_riga_note(valore))
            elif isinstance(valore, list):
                body.append(_docx_riga_elenco(etichetta, valore, tab_value_pos))
            else:
                body.append(_docx_riga_campo(etichetta, valore, tab_value_pos))
        body.append(_docx_paragrafo(""))

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{''.join(body)}<w:sectPr/></w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )
    rels_root = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    rels_word = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(doc_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_root)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/_rels/document.xml.rels", rels_word)
        zf.writestr("word/styles.xml", _docx_styles_xml())


def crea_foglio_export_data(wb, ws_src, gruppi):
    """Copia data-all in exportData rimuovendo Assignee, Start/End Date e Priority."""
    if EXPORT_DATA_SHEET in wb.sheetnames:
        wb.remove(wb[EXPORT_DATA_SHEET])
    gruppi_src_data_all = gruppi
    ws = wb.copy_worksheet(ws_src)
    ws.title = EXPORT_DATA_SHEET
    if gruppi:
        ultima_riga_dati = max(end for _start, end in gruppi)
        if ws.max_row > ultima_riga_dati:
            ws.delete_rows(ultima_riga_dati + 1, ws.max_row - ultima_riga_dati)
    for col in EXPORT_DATA_COL_ESCLUSE:
        ws.delete_cols(col, 1)
    gruppi = elimina_gruppi_status_esclusi_export_data(ws, gruppi)
    pulisci_celle_tag_esclusi_export_data(ws, gruppi)
    ripristina_title_gruppi_export_data(ws, gruppi)
    elimina_righe_vuote_export_data(ws, gruppi)
    gruppi_export = gruppi_righe_per_title(ws)
    consolida_gruppo_export_su_inizio_attivita(ws, gruppi_export)
    gruppi_export = gruppi_righe_per_title(ws)
    normalizza_title_colonna_a_export_data(ws, gruppi_export)
    rimuovi_tutte_celle_unite(ws)
    gruppi_export = allinea_gruppi_acronimo_export_data(ws)
    applica_colonne_inizio_done_export_data(
        ws, gruppi_export, ws_src, gruppi_src_data_all
    )
    applica_colonna_asterisco_timeout_export_data(
        ws, gruppi_export, ws_src, gruppi_src_data_all
    )
    rimuovi_tutte_celle_unite(ws)
    gruppi_export = unifica_export_data_una_riga_per_acronimo(
        ws, _gruppi_lettura_export_data(ws)
    )
    ws.delete_rows(DATA_LEGEND_ROW, 1)
    rimuovi_colonna_tag_export_data(ws)
    ripulisci_bordi_export_data(ws)
    gruppi_finale = unifica_export_data_una_riga_per_acronimo(
        ws, _gruppi_lettura_export_data(ws)
    )
    elimina_righe_vuote_export_data(ws, gruppi_finale)
    idx_data = wb.sheetnames.index(OUTPUT_SHEET)
    wb.move_sheet(ws, offset=idx_data + 1 - wb.index(ws))
    return ws


def scrivi_excel(card, output_path, df_storico=None, riepilogo_acronimi=None):
    reset_tag_sintassi_errata()
    righe_all = ordina_righe_data_all(espandi_card_con_tag(card))
    df_all = pd.DataFrame(righe_all, columns=colonne_output())
    df_export = pd.DataFrame(righe_export(card), columns=COLONNE_EXPORT)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_all.to_excel(writer, sheet_name=OUTPUT_SHEET, index=False)
        df_export.to_excel(writer, sheet_name=DATA_EXPORT_SHEET, index=False)

    wb = load_workbook(output_path)
    ws_data = wb[OUTPUT_SHEET]
    gruppi = formatta_foglio_dati(ws_data)
    crea_foglio_export_data(wb, ws_data, gruppi)
    titolo_doc = titolo_documento_export_data()
    doc_export_path = percorso_export_data_doc_da_xlsx(output_path)
    genera_documento_export_data(
        doc_export_path,
        wb[EXPORT_DATA_SHEET],
        titolo_report=titolo_doc,
        ws_src=ws_data,
        gruppi_src=gruppi,
    )
    doc_barison_path = percorso_export_data_doc_barison_da_xlsx(output_path)
    genera_documento_export_data(
        doc_barison_path,
        wb[EXPORT_DATA_SHEET],
        titolo_report=titolo_doc,
        ws_src=ws_data,
        gruppi_src=gruppi,
        campi_ordine=DOCX_CAMPI_ORDINE_DOC_BARISON,
    )
    formatta_foglio_export(wb[DATA_EXPORT_SHEET])
    crea_foglio_time_waiting(wb, ws_data, gruppi)
    riepilogo = riepilogo_da_gruppi(ws_data, gruppi)
    crea_foglio_stat(wb, riepilogo)
    riepilogo_stima = riepilogo_stima_ore_da_gruppi(ws_data, gruppi)
    finestre_attivita = {}
    n_grafici_email = 0
    if riepilogo_acronimi is not None:
        finestre_attivita = finestre_attivita_da_foglio_data_all(
            ws_data, gruppi, riepilogo_acronimi
        )
        n_grafici_email = crea_foglio_email_mittenti_excel(
            wb,
            riepilogo_acronimi,
            finestre_attivita=finestre_attivita,
        )
    if df_storico is not None:
        crea_foglio_storico_excel(wb, df_storico)
    wb.save(output_path)
    if riepilogo_acronimi is None:
        n_grafici_email = 0
        finestre_attivita = {}
    return riepilogo_stima, n_grafici_email, finestre_attivita, doc_export_path


def estrai_data_da_nome_file(path):
    """Estrae una data ISO (yyyy-mm-dd) dal nome del file di input."""
    nome = os.path.basename(path)
    match = DATA_IN_FILENAME_RE.search(nome)
    if not match:
        raise ValueError(
            f"Impossibile estrarre la data dal nome file: {nome!r}. "
            "Atteso un pattern yyyy-mm-dd o yyyy/mm/dd nel nome."
        )
    anno, mese, giorno = (int(match.group(i)) for i in range(1, 4))
    return datetime(anno, mese, giorno).date()


def is_attesa_test_o_fab(status):
    """True se lo Status MIRO indica attesa test/fabbrica (colonna waiting for fab.)."""
    testo = normalizza_testo(status, compatta_spazi=True).lower()
    return bool(
        re.search(r"waiting\s*(for\s*fab\.?|test)|attesa\s*(fab\.?|test)", testo)
    )


def classifica_colonna_kanban(status):
    """Mappa il campo Status MIRO a una colonna Kanban dello snapshot."""
    testo = normalizza_testo(status, compatta_spazi=True).lower()
    if not testo:
        return None
    if re.search(r"\bcomplete\b", testo):
        return None
    if re.search(r"\bacronimi\s*done\b", testo) or testo == "done":
        return "Acronimi done"
    if re.search(r"fab\s*test\s*in\s*progress", testo) or re.search(
        r"test\s*in\s*progress", testo
    ) or testo == "test":
        return "Fab test in progress"
    if re.search(r"in\s*progress", testo) or re.search(r"lavorazione", testo):
        return "in progress"
    if is_attesa_test_o_fab(status):
        return "waiting for fab."
    if re.search(r"\bbacklog\b", testo):
        return "backlog"
    if re.search(r"under\s*analysis", testo):
        return "Under analysis"
    if re.search(r"\bwaiting\b", testo) or re.search(
        r"attesa\s*(lavorazione|intesa)?", testo
    ):
        return "Under analysis"
    return None


def conteggio_per_colonna_kanban(card):
    """Conta le card per colonna Kanban (Under analysis, backlog, …)."""
    conteggi = Counter({col: 0 for col in KANBAN_SNAPSHOT_COLS})
    non_mappate = 0
    for record in card:
        colonna = classifica_colonna_kanban(record.get("Status", ""))
        if colonna is None:
            non_mappate += 1
            continue
        conteggi[colonna] += 1
    return conteggi, non_mappate


def is_status_new_to_be_verified(status):
    return (
        normalizza_testo(status, compatta_spazi=True).lower()
        == "new - to be verified"
    )


def conteggio_card_new_to_be_verified(card):
    return sum(
        1 for record in card
        if is_status_new_to_be_verified(record.get("Status", ""))
    )


def acronimi_done_con_tag_produzione(card):
    """Card in colonna Acronimi done con tag # Production / # Produzione in Description."""
    risultato = []
    for record in card:
        if classifica_colonna_kanban(record.get("Status", "")) != "Acronimi done":
            continue
        tag_descr = estrai_tag_temporali(record.get("Description", ""))
        if not any(is_tag_production(t) for t in tag_descr):
            continue
        title = normalizza_testo(record.get("Title", "")) or "(senza title)"
        risultato.append(title)
    return sorted(set(risultato))


def _snapshot_db_as_date(ts):
    if hasattr(ts, "date"):
        return ts.date()
    return ts


def _iso_week_key(d):
    y, w, _ = d.isocalendar()
    return (y, w)


def date_messa_in_produzione_da_card(card):
    """Date calendario da tag # Production / # Produzione (card Acronimi done)."""
    date_eventi = []
    for record in card:
        if classifica_colonna_kanban(record.get("Status", "")) != "Acronimi done":
            continue
        tag_descr = estrai_tag_temporali(record.get("Description", ""))
        if not any(is_tag_production(t) for t in tag_descr):
            continue
        data_prod = _data_produzione_da_tag_righe(tag_descr)
        if data_prod:
            date_eventi.append(data_prod)
    return sorted(date_eventi)


def serie_cumulativa_in_produzione_per_snapshot(df, card):
    """
    Conteggio cumulativo di acronimi in Produzione per ogni snapshot storico.
    Ogni card conta dalla settimana ISO della data nel tag # Produzione - <data>.
    """
    date_eventi = date_messa_in_produzione_da_card(card)
    serie = []
    for ts in df["data"]:
        sk = _iso_week_key(_snapshot_db_as_date(ts))
        serie.append(sum(1 for d in date_eventi if _iso_week_key(d) <= sk))
    return serie


def serie_cfd_done_senza_produzione_e_produzione(df, produzione_serie):
    """
    Per il CFD impilato: divide Acronimi done tra quota non ancora in produzione
    e In Produzione (senza alterare il totale scope per snapshot).
    """
    done_senza = []
    in_prod = []
    for i, done in enumerate(df["Acronimi done"].astype(int).tolist()):
        prod = int(produzione_serie[i]) if i < len(produzione_serie) else 0
        p = min(prod, done)
        in_prod.append(p)
        done_senza.append(done - p)
    return done_senza, in_prod


def riepilogo_acronimi_scope(card):
    """Target, concordati (scope Kanban), in verifica, gap e liste acronimi per verifica."""
    conteggi, _ = conteggio_per_colonna_kanban(card)
    concordati_list = []
    in_verifica_list = []
    non_mappati_list = []
    tutti_board = []
    per_colonna = {col: [] for col in KANBAN_SNAPSHOT_COLS}
    status_per_colonna = {col: Counter() for col in KANBAN_SNAPSHOT_COLS}

    for record in card:
        title = normalizza_testo(record.get("Title", "")) or "(senza title)"
        tutti_board.append(title)
        status = record.get("Status", "")
        status_label = normalizza_testo(status) or "(vuoto)"
        if is_status_new_to_be_verified(status):
            in_verifica_list.append(title)
        colonna = classifica_colonna_kanban(status)
        if colonna in KANBAN_SNAPSHOT_COLS:
            concordati_list.append(title)
            per_colonna[colonna].append(title)
            status_per_colonna[colonna][status_label] += 1
        elif colonna is None:
            non_mappati_list.append(title)

    concordati = int(sum(conteggi[col] for col in KANBAN_SNAPSHOT_COLS))
    in_verifica = len(set(in_verifica_list))
    target = SCOPE_TOTALE_CARD
    return {
        "target": target,
        "concordati": concordati,
        "in_verifica": in_verifica,
        "da_aggiungere": target - concordati,
        "acronimi_tutti_board": sorted(set(tutti_board)),
        "acronimi_concordati": sorted(set(concordati_list)),
        "acronimi_in_verifica": sorted(set(in_verifica_list)),
        "acronimi_non_mappati": sorted(set(non_mappati_list)),
        "acronimi_per_colonna": {
            col: sorted(set(per_colonna[col])) for col in KANBAN_SNAPSHOT_COLS
        },
        "status_per_colonna": {
            col: dict(status_per_colonna[col]) for col in KANBAN_SNAPSHOT_COLS
        },
        "acronimi_in_produzione": acronimi_done_con_tag_produzione(card),
    }


def _migra_colonne_db_jkan(df):
    """Converte colonne legacy (Backlog, Waiting, …) al nuovo schema Kanban."""
    for old, new in KANBAN_SNAPSHOT_COLS_LEGACY.items():
        if old not in df.columns:
            continue
        if new in df.columns:
            df[new] = pd.to_numeric(df[new], errors="coerce").fillna(0).astype(int)
            df[new] += pd.to_numeric(df[old], errors="coerce").fillna(0).astype(int)
        else:
            df[new] = pd.to_numeric(df[old], errors="coerce").fillna(0).astype(int)
        df = df.drop(columns=[old])
    return df


def carica_db_jkan(csv_path=DB_JKAN_CSV):
    """Carica lo storico snapshot; restituisce DataFrame ordinato per data."""
    if not os.path.exists(csv_path):
        return pd.DataFrame(columns=DB_JKAN_HEADERS)
    df = pd.read_csv(csv_path, dtype={"data": str})
    df = _migra_colonne_db_jkan(df)
    for col in DB_JKAN_HEADERS:
        if col not in df.columns:
            df[col] = 0 if col != "data" else ""
    df = df[DB_JKAN_HEADERS].copy()
    df["data"] = pd.to_datetime(df["data"], errors="coerce")
    df = df.dropna(subset=["data"]).sort_values("data").reset_index(drop=True)
    for col in KANBAN_SNAPSHOT_COLS:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    return df


def somma_colonne_scope(df):
    """Somma Under analysis … Acronimi done (scope tracciato per snapshot)."""
    return df[KANBAN_SNAPSHOT_COLS].sum(axis=1)


def _etichette_asse_tempo(df):
    """Restituisce date (dd/mm/yyyy) e numeri settimana ISO (Wnn) per l'asse X."""
    dates = []
    weeks = []
    for ts in df["data"]:
        giorno = ts.date() if hasattr(ts, "date") else ts
        dates.append(giorno.strftime("%d/%m/%Y"))
        weeks.append(f"W{giorno.isocalendar()[1]:02d}")
    return dates, weeks


def _serie_totali(df):
    return somma_colonne_scope(df).tolist()


def _serie_wip(df):
    return df[WIP_SNAPSHOT_COLS].sum(axis=1).tolist()


def aggiorna_db_jkan(data_snapshot, conteggi, csv_path=DB_JKAN_CSV):
    """Inserisce o sovrascrive la riga per la data indicata."""
    df = carica_db_jkan(csv_path)
    riga = {"data": pd.Timestamp(data_snapshot)}
    for col in KANBAN_SNAPSHOT_COLS:
        riga[col] = int(conteggi.get(col, 0))

    data_key = pd.Timestamp(data_snapshot).normalize()
    if df.empty:
        df = pd.DataFrame([riga])
    else:
        mask = df["data"].dt.normalize() == data_key
        if mask.any():
            for col in DB_JKAN_HEADERS:
                df.loc[mask, col] = riga[col]
        else:
            df = pd.concat([df, pd.DataFrame([riga])], ignore_index=True)

    df = df.sort_values("data").reset_index(drop=True)
    export = df.copy()
    export["data"] = export["data"].dt.strftime("%Y-%m-%d")
    export.to_csv(csv_path, index=False)
    return df


def _serie_velocita(df):
    done = df["Acronimi done"].astype(int).tolist()
    if len(done) <= 1:
        return [0] * len(done)
    return [0] + [done[i] - done[i - 1] for i in range(1, len(done))]


def _serie_burndown_ideal(n, target=SCOPE_TOTALE_CARD):
    """Linea ideale: da target al primo snapshot a 0 all'ultimo."""
    if n <= 0:
        return []
    if n == 1:
        return [target]
    return [round(target * (n - 1 - i) / (n - 1)) for i in range(n)]


def _regressione_lineare(xs, ys):
    """Regressione y = intercept + slope * x; restituisce (slope, intercept) o (None, None)."""
    n = len(xs)
    if n < 2 or len(ys) != n:
        return None, None
    x_mean = sum(xs) / n
    y_mean = sum(ys) / n
    num = sum((xs[i] - x_mean) * (ys[i] - y_mean) for i in range(n))
    den = sum((xs[i] - x_mean) ** 2 for i in range(n))
    if den == 0:
        return None, None
    slope = num / den
    intercept = y_mean - slope * x_mean
    return slope, intercept


def _formatta_velocita_card(velocity):
    """Formatta card/giorno lavorativo per messaggi in italiano."""
    if velocity >= 1:
        return f"{velocity:.1f}".replace(".", ",")
    if velocity >= 0.1:
        return f"{velocity:.2f}".replace(".", ",")
    return f"{velocity:.3f}".replace(".", ",")


def _stima_fine_lavori_burndown(df, target=SCOPE_TOTALE_CARD):
    """
    Stima la data di completamento estraendo la velocità (card/giorno lavorativo)
    dal trend storico di Acronimi Done sugli snapshot.
    """
    if df.empty or len(df) < 2:
        return {"available": False}

    done = df["Acronimi done"].astype(int).tolist()
    date_snapshot = [
        ts.date() if hasattr(ts, "date") else ts for ts in df["data"]
    ]
    first = date_snapshot[0]
    xs = [giorni_lavorativi_tra(first, d) for d in date_snapshot]
    slope, _intercept = _regressione_lineare(xs, done)
    if slope is None or slope <= 0:
        return {"available": False}

    done_last = done[-1]
    remaining = target - done_last
    last_date = date_snapshot[-1]
    if remaining <= 0:
        date_label = last_date.strftime("%d/%m/%Y")
        return {
            "available": True,
            "completed": True,
            "date": last_date.strftime("%Y-%m-%d"),
            "date_label": date_label,
            "message": f"Target già raggiunto (Done = {done_last}, {date_label}).",
        }

    workdays_needed = math.ceil(remaining / slope)
    forecast_date = aggiungi_giorni_lavorativi(last_date, workdays_needed)
    date_label = forecast_date.strftime("%d/%m/%Y")
    velocity_label = _formatta_velocita_card(slope)
    return {
        "available": True,
        "completed": False,
        "date": forecast_date.strftime("%Y-%m-%d"),
        "date_label": date_label,
        "week_label": f"W{forecast_date.isocalendar()[1]:02d}",
        "velocity_per_workday": round(slope, 4),
        "workdays_needed": workdays_needed,
        "message": (
            f"A questa velocità ({velocity_label} card/giorno lavorativo), "
            f"fine stimata: {date_label}"
        ),
    }


def _dati_burndown_jkan(df, dates, weeks, done):
    """Serie burndown, linea ideale e proiezione verso la stima di completamento."""
    n = len(done)
    remaining = [SCOPE_TOTALE_CARD - d for d in done]
    ideal = _serie_burndown_ideal(n)
    forecast = _stima_fine_lavori_burndown(df)
    burndown = {
        "remaining": remaining,
        "ideal": ideal,
        "forecast": forecast,
        "dates": dates,
        "weeks": weeks,
        "remaining_extended": remaining,
        "ideal_extended": ideal,
        "forecast_projection": [None] * n,
    }
    if forecast.get("available") and not forecast.get("completed") and n >= 1:
        burndown["dates"] = dates + [forecast["date_label"]]
        burndown["weeks"] = weeks + [forecast["week_label"]]
        burndown["remaining_extended"] = remaining + [None]
        burndown["ideal_extended"] = ideal + [None]
        burndown["forecast_projection"] = [None] * (n - 1) + [remaining[-1], 0]
    return burndown


def _html_burndown_forecast(forecast):
    if forecast.get("available"):
        return f'<p class="sub forecast"><b>{html.escape(forecast["message"])}</b></p>'
    return (
        '<p class="sub forecast"><em>Stima non disponibile: servono almeno 2 snapshot '
        "e velocità positiva sulle card completate.</em></p>"
    )


def percorso_cartella_email_export():
    """Cartella export Apps Script (.txt); EMAIL_DIR se impostata."""
    env_dir = os.environ.get("EMAIL_DIR")
    if env_dir and os.path.isdir(env_dir):
        return os.path.normpath(env_dir)
    for base in (os.getcwd(), DATA_DIR, SCRIPT_DIR):
        path = os.path.join(base, EMAIL_EXPORT_SUBDIR)
        if os.path.isdir(path):
            return path
    return None


def percorso_file_email_lst():
    """Lista compatta prodotta da estrai-mail.py; EMAIL_LST se impostata."""
    env_lst = os.environ.get("EMAIL_LST")
    if env_lst and os.path.isfile(env_lst):
        return os.path.normpath(env_lst)
    for base in (os.getcwd(), DATA_DIR, SCRIPT_DIR):
        path = os.path.join(base, EMAIL_LST_FILENAME)
        if os.path.isfile(path):
            return path
    return os.path.join(SCRIPT_DIR, EMAIL_LST_FILENAME)


def percorso_file_lista_addr(nome_file):
    """ignora.addr / other.addr: EMAIL_DIR, cartella export, script/, Data/, cwd."""
    if os.path.isabs(nome_file):
        return os.path.normpath(nome_file)
    bases = []
    env_dir = os.environ.get("EMAIL_DIR")
    if env_dir:
        bases.append(env_dir)
    cartella_export = percorso_cartella_email_export()
    if cartella_export:
        bases.append(cartella_export)
    bases.extend((SCRIPT_DIR, DATA_DIR, os.getcwd()))
    visti = set()
    for base in bases:
        if base in visti:
            continue
        visti.add(base)
        path = os.path.join(base, nome_file)
        if os.path.isfile(path):
            return path
    return os.path.join(SCRIPT_DIR, nome_file)


def _carica_indirizzi_esclusione_mittente():
    """Indirizzi (o frammenti) da ignora.addr e other.addr — lowercase."""
    esclusi = set()
    percorsi = []
    for nome in EMAIL_ADDR_ESCLUSIONE_FILES:
        path = percorso_file_lista_addr(nome)
        percorsi.append(path)
        if not os.path.isfile(path):
            continue
        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                for riga in f:
                    riga = riga.split("#", 1)[0].strip()
                    if riga:
                        esclusi.add(riga.lower())
        except OSError as err:
            print(f"Avviso: impossibile leggere {path}: {err}")
    return esclusi, percorsi


def _mittente_escluso_da_liste(mittente, esclusi):
    """True se il mittente compare in ignora.addr / other.addr."""
    if not esclusi or not mittente:
        return False
    testo = mittente.lower()
    email_trovate = [
        e.lower() for e in EMAIL_MITTENTE_IN_TESTO_RE.findall(mittente)
    ]
    for regola in esclusi:
        if regola in testo:
            return True
        for email in email_trovate:
            if email == regola or email.endswith(regola):
                return True
    return False


def _parse_data_email_export(testo_data):
    """Data da riga DATA: export Apps Script (es. Thu Aug 06 2026 …)."""
    if not testo_data or testo_data.strip() in ("", "N/D"):
        return None
    testo = testo_data.strip()
    match = EMAIL_DATA_HEAD_RE.match(testo)
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%a %b %d %Y").date()
    except ValueError:
        return None


def _acronimi_noti_da_riepilogo(riepilogo_acronimi):
    """Codici acronimo (prima riga Title) per match nel soggetto mail."""
    if not riepilogo_acronimi:
        return []
    titoli = riepilogo_acronimi.get("acronimi_tutti_board") or []
    codici = []
    for title in titoli:
        nome = _nome_acronimo_da_title(title)
        if nome and not nome.startswith("("):
            codici.append(nome.upper())
    return sorted(set(codici))


def _acronimo_da_oggetto_email(oggetto, acronimi_noti):
    """Estrae l'acronimo dal soggetto (pattern baseline | CODE ( …) o match board)."""
    if not oggetto:
        return None
    match = EMAIL_OGGETTO_ACRONIMO_PIPE_RE.search(oggetto)
    if match:
        return match.group(1).upper()
    upper = oggetto.upper()
    for codice in sorted(acronimi_noti, key=len, reverse=True):
        if codice in upper:
            return codice
    return None


def _record_email_da_blocco_export(blocco):
    """DA/DATA/OGGETTO da un blocco singolo dell'export Apps Script."""
    data_match = re.search(r"^DATA:\s*(.*)$", blocco, re.MULTILINE)
    oggetto_match = re.search(r"^OGGETTO:\s*(.*)$", blocco, re.MULTILINE)
    da_match = re.search(r"^DA:\s*(.*)$", blocco, re.MULTILINE)
    if not data_match or not oggetto_match:
        return None
    data_raw = data_match.group(1).strip()
    oggetto = oggetto_match.group(1).strip()
    mittente = da_match.group(1).strip() if da_match else ""
    giorno = _parse_data_email_export(data_raw)
    if not giorno:
        return None
    return giorno, data_raw, oggetto, mittente


def _iter_record_email_export_file(filepath):
    try:
        with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
            contenuto = f.read()
    except OSError as err:
        print(f"Avviso: impossibile leggere email da {filepath}: {err}")
        return
    for blocco in contenuto.split(EMAIL_EXPORT_BLOCK_DELIM):
        record = _record_email_da_blocco_export(blocco)
        if record:
            yield record


def _record_email_da_riga_lst(riga):
    """DATA, OGGETTO e DA da una riga di email.lst."""
    riga = riga.strip()
    if not riga:
        return None
    data_match = re.search(r"DATA:\s*([^|]+)", riga)
    da_match = re.search(r"DA:\s*([^|]+)", riga)
    oggetto_match = re.search(r"OGGETTO:\s*(.+)$", riga)
    if not data_match or not oggetto_match:
        return None
    data_raw = data_match.group(1).strip()
    oggetto = oggetto_match.group(1).strip()
    mittente = da_match.group(1).strip() if da_match else ""
    giorno = _parse_data_email_export(data_raw)
    if not giorno:
        return None
    return giorno, data_raw, oggetto, mittente


def _carica_record_email_deduplicati():
    """Record (giorno, oggetto, mittente) da venv/Data/Email o email.lst."""
    visti = set()
    record = []
    fonte = None

    cartella = percorso_cartella_email_export()
    if cartella:
        fonte = cartella
        for nome in sorted(os.listdir(cartella)):
            if nome.startswith(".") or nome.startswith("._"):
                continue
            full = os.path.join(cartella, nome)
            if not os.path.isfile(full):
                continue
            for giorno, data_raw, oggetto, mittente in _iter_record_email_export_file(
                full
            ):
                chiave = (data_raw, oggetto)
                if chiave in visti:
                    continue
                visti.add(chiave)
                record.append((giorno, oggetto, mittente))
    else:
        lst_path = percorso_file_email_lst()
        if os.path.isfile(lst_path):
            fonte = lst_path
            with open(lst_path, "r", encoding="utf-8", errors="ignore") as f:
                for riga in f:
                    parsed = _record_email_da_riga_lst(riga)
                    if not parsed:
                        continue
                    giorno, data_raw, oggetto, mittente = parsed
                    chiave = (data_raw, oggetto)
                    if chiave in visti:
                        continue
                    visti.add(chiave)
                    record.append((giorno, oggetto, mittente))

    return record, fonte


def _etichetta_settimana_iso(giorno):
    anno, settimana, _ = giorno.isocalendar()
    return f"{anno}-W{settimana:02d}"


def _etichetta_settimana_corrente():
    return _etichetta_settimana_iso(date.today())


def _giorno_in_finestra_email_grafici_excel(giorno):
    """True se il giorno cade tra 2026-W12 e la settimana ISO corrente."""
    if giorno is None:
        return False
    y, w, _ = giorno.isocalendar()
    chiave = (y, w)
    if chiave < (EMAIL_EXCEL_WEEK_START_YEAR, EMAIL_EXCEL_WEEK_START_WEEK):
        return False
    ty, tw, _ = date.today().isocalendar()
    return chiave <= (ty, tw)


def _etichette_settimane_finestra_email():
    """Settimane ISO ordinate da 2026-W12 alla settimana corrente (inclusa)."""
    labels = []
    y, w = EMAIL_EXCEL_WEEK_START_YEAR, EMAIL_EXCEL_WEEK_START_WEEK
    ty, tw, _ = date.today().isocalendar()
    while (y, w) <= (ty, tw):
        labels.append(f"{y}-W{w:02d}")
        successivo = date.fromisocalendar(y, w, 1) + timedelta(days=7)
        y, w, _ = successivo.isocalendar()
    return labels


def _aggrega_email_settimane_per_acronimo_finestra(riepilogo_acronimi):
    """
    Conteggi email per settimana ISO e acronimo (2026-W12 … corrente),
    esclusi mittenti in ignora.addr / other.addr.
    """
    record, fonte = _carica_record_email_deduplicati()
    acronimi_noti = _acronimi_noti_da_riepilogo(riepilogo_acronimi)
    esclusi, _ = _carica_indirizzi_esclusione_mittente()
    settimane = _etichette_settimane_finestra_email()
    settimane_ok = set(settimane)
    per_acronimo = defaultdict(Counter)
    for giorno, oggetto, mittente in record:
        if not _giorno_in_finestra_email_grafici_excel(giorno):
            continue
        if _mittente_escluso_da_liste(mittente, esclusi):
            continue
        acronimo = _acronimo_da_oggetto_email(oggetto, acronimi_noti)
        if not acronimo:
            continue
        sett = _etichetta_settimana_iso(giorno)
        if sett in settimane_ok:
            per_acronimo[acronimo][sett] += 1

    serie = []
    for acronimo in sorted(per_acronimo.keys()):
        righe = [(sett, per_acronimo[acronimo].get(sett, 0)) for sett in settimane]
        if sum(conteggio for _, conteggio in righe) <= 0:
            continue
        serie.append((acronimo, righe))
    return serie, fonte, settimane


def crea_foglio_email_mittenti_excel(
    wb, riepilogo_acronimi, finestre_attivita=None, settimane_labels=None
):
    """Un grafico a colonne per acronimo: email totali per settimana ISO."""
    if EMAIL_MITTENTI_SHEET in wb.sheetnames:
        del wb[EMAIL_MITTENTI_SHEET]
    ws = wb.create_sheet(EMAIL_MITTENTI_SHEET)
    finestra = (
        f"{EMAIL_EXCEL_WEEK_START_YEAR}-W{EMAIL_EXCEL_WEEK_START_WEEK:02d}"
        f" … {_etichetta_settimana_corrente()}"
    )
    ws.cell(row=1, column=1).value = (
        f"Email per settimana e acronimo (esclusi ignora.addr / other.addr) — "
        f"{finestra}"
    )
    ws.cell(row=1, column=1).font = Font(bold=True)

    serie, fonte, settimane_agg = _aggrega_email_settimane_per_acronimo_finestra(
        riepilogo_acronimi
    )
    settimane = settimane_labels or settimane_agg
    if not serie:
        msg = "Nessun dato email nel periodo indicato."
        if fonte:
            msg += f" Fonte letta: {fonte}."
        else:
            msg += (
                f" Copiare export in {EMAIL_EXPORT_SUBDIR}/ sotto Data/ "
                "o generare email.lst."
            )
        ws.cell(row=3, column=1).value = msg
        return 0

    if fonte:
        ws.cell(row=2, column=1).value = f"Fonte: {fonte}"
    cursor = 4
    periodo_titolo = finestra.replace(" … ", " — ")
    n_grafici = 0

    for acronimo, righe in serie:
        header_row = cursor
        ws.cell(row=header_row, column=1).value = "Settimana"
        ws.cell(row=header_row, column=2).value = "N. email"
        ws.cell(row=header_row, column=3).value = "Fase Inizio→Done"
        ymax = max((conteggio for _, conteggio in righe), default=0)
        span = _activity_span_per_acronimo_grafico(
            acronimo, finestre_attivita, settimane
        )
        line_y = max(ymax, 1) * 1.08
        for offset, (settimana, conteggio) in enumerate(righe, start=1):
            r = header_row + offset
            ws.cell(row=r, column=1).value = settimana
            ws.cell(row=r, column=2).value = conteggio
            if span and span["start_index"] <= (offset - 1) <= span["end_index"]:
                ws.cell(row=r, column=3).value = line_y
        last_row = header_row + len(righe)

        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        etichetta = _etichetta_acronimo_grafico_email(
            acronimo, finestre_attivita
        )
        chart.title = f"{etichetta} — email per settimana ({periodo_titolo})"
        chart.y_axis.title = "N. email"
        chart.x_axis.title = "Settimana ISO"
        chart.legend = None
        data_ref = Reference(
            ws,
            min_col=2,
            min_row=header_row,
            max_row=last_row,
        )
        cats_ref = Reference(
            ws,
            min_col=1,
            min_row=header_row + 1,
            max_row=last_row,
        )
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        if span:
            line_chart = LineChart()
            line_chart.legend = None
            line_ref = Reference(
                ws,
                min_col=3,
                min_row=header_row,
                max_row=last_row,
            )
            line_chart.add_data(line_ref, titles_from_data=True)
            line_chart.set_categories(cats_ref)
            if line_chart.series:
                serie_linea = line_chart.series[0]
                colore_linea = (span or {}).get("line_color_excel", "64748B")
                serie_linea.graphicalProperties.line.solidFill = colore_linea
                serie_linea.graphicalProperties.line.width = 28575
                serie_linea.marker.symbol = "none"
            chart += line_chart
        chart.width = 22
        chart.height = max(8, min(16, 4 + len(righe) * 0.35))
        ws.add_chart(chart, f"D{header_row}")
        n_grafici += 1
        cursor = last_row + 22
    return n_grafici


def crea_foglio_storico_excel(wb, df_storico):
    """Tabella dbJKAN.csv nel workbook (ultimo foglio)."""
    if STORICO_SHEET in wb.sheetnames:
        del wb[STORICO_SHEET]
    ws = wb.create_sheet(STORICO_SHEET)
    if df_storico is None or df_storico.empty:
        ws.cell(row=1, column=1).value = "Nessuno storico in dbJKAN.csv"
        return

    export = df_storico.copy()
    if pd.api.types.is_datetime64_any_dtype(export["data"]):
        export["data"] = export["data"].dt.strftime("%Y-%m-%d")
    colonne = list(export.columns)
    for col_idx, nome in enumerate(colonne, start=1):
        ws.cell(row=1, column=col_idx).value = nome
    for row_idx, row in enumerate(export.itertuples(index=False), start=2):
        for col_idx, val in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx).value = val
    totale_col = len(colonne) + 1
    ws.cell(row=1, column=totale_col).value = "Totale"
    for row_idx in range(2, 2 + len(export)):
        lettere = [
            get_column_letter(i)
            for i in range(2, len(colonne) + 1)
        ]
        if lettere:
            ws.cell(row=row_idx, column=totale_col).value = (
                f"=SUM({lettere[0]}{row_idx}:{lettere[-1]}{row_idx})"
            )


def _datasets_email_settimana(per_settimana, labels, acronimi, color_offset=0):
    """Serie Chart.js impilate per un elenco di acronimi."""
    datasets = []
    for idx, nome in enumerate(acronimi):
        colore = EMAIL_CHART_PALETTE[
            (color_offset + idx) % len(EMAIL_CHART_PALETTE)
        ]
        valori = [
            per_settimana[settimana].get(nome, 0) for settimana in labels
        ]
        datasets.append(
            {
                "label": nome,
                "data": valori,
                "backgroundColor": colore,
            }
        )
    return datasets


def _aggrega_email_per_settimana(record, acronimi_noti, esclusi_mittente=None):
    """Conteggi per settimana/acronimo; opzionale filtro mittenti in .addr."""
    per_settimana = defaultdict(Counter)
    senza_acronimo = 0
    scartati_mittente = 0
    for giorno, oggetto, mittente in record:
        if esclusi_mittente is not None and _mittente_escluso_da_liste(
            mittente, esclusi_mittente
        ):
            scartati_mittente += 1
            continue
        acronimo = _acronimo_da_oggetto_email(oggetto, acronimi_noti)
        if not acronimo:
            senza_acronimo += 1
            continue
        per_settimana[_etichetta_settimana_iso(giorno)][acronimo] += 1
    return per_settimana, senza_acronimo, scartati_mittente


def _pannelli_email_da_aggregato(per_settimana, senza_acronimo):
    """Tre grafici Chart.js (10 acronimi) da conteggi settimana/acronimo."""
    if not per_settimana:
        return {
            "available": False,
            "message": (
                "Email lette ma nessun acronimo riconosciuto nel soggetto "
                f"({senza_acronimo} messaggi senza match)."
            ),
            "labels": [],
            "charts": [],
        }

    labels = sorted(per_settimana.keys())
    totali_acronimo = Counter()
    for settimana in labels:
        totali_acronimo.update(per_settimana[settimana])

    classificati = [nome for nome, _ in totali_acronimo.most_common()]
    max_visibili = EMAIL_CHART_ACRONIMI_PER_GRAFICO * EMAIL_CHART_NUM_GRAFICI
    oltre_limite = max(0, len(classificati) - max_visibili)

    charts = []
    for parte in range(EMAIL_CHART_NUM_GRAFICI):
        inizio = parte * EMAIL_CHART_ACRONIMI_PER_GRAFICO
        acronimi = classificati[
            inizio : inizio + EMAIL_CHART_ACRONIMI_PER_GRAFICO
        ]
        if not acronimi:
            continue
        charts.append(
            {
                "index": parte + 1,
                "title": (
                    f"Parte {parte + 1} — acronimi "
                    f"{inizio + 1}–{inizio + len(acronimi)} per volume"
                ),
                "acronimi": acronimi,
                "datasets": _datasets_email_settimana(
                    per_settimana,
                    labels,
                    acronimi,
                    color_offset=inizio,
                ),
            }
        )

    totale_mappate = sum(totali_acronimo.values())
    return {
        "available": True,
        "labels": labels,
        "charts": charts,
        "total": totale_mappate,
        "n_acronimi": len(totali_acronimo),
        "n_acronimi_grafico": sum(len(c["acronimi"]) for c in charts),
        "oltre_limite_grafici": oltre_limite,
        "skipped": senza_acronimo,
    }


def _dati_grafico_email_settimana(riepilogo_acronimi):
    """Conteggi email per settimana ISO: tutti i mittenti + filtro .addr."""
    record, fonte = _carica_record_email_deduplicati()
    vuoto_filtrato = {
        "available": False,
        "message": "",
        "labels": [],
        "charts": [],
    }
    if not record:
        msg = (
            "Nessun dato email: copiare gli export in "
            f"{EMAIL_EXPORT_SUBDIR}/ sotto Data/ o generare email.lst "
            "(variabili EMAIL_DIR / EMAIL_LST)."
        )
        return {
            "available": False,
            "message": msg,
            "labels": [],
            "charts": [],
            "filtered": {**vuoto_filtrato, "message": msg},
        }

    acronimi_noti = _acronimi_noti_da_riepilogo(riepilogo_acronimi)
    esclusi, addr_paths = _carica_indirizzi_esclusione_mittente()

    per_tutti, skip_tutti, _ = _aggrega_email_per_settimana(
        record, acronimi_noti, esclusi_mittente=None
    )
    principale = _pannelli_email_da_aggregato(per_tutti, skip_tutti)
    principale["source"] = fonte or ""

    per_filtrati, skip_filt, scartati_mittente = _aggrega_email_per_settimana(
        record, acronimi_noti, esclusi_mittente=esclusi
    )
    filtrato = _pannelli_email_da_aggregato(per_filtrati, skip_filt)
    filtrato["scartati_mittente"] = scartati_mittente
    filtrato["n_regole_esclusione"] = len(esclusi)
    filtrato["addr_files"] = addr_paths

    if not principale.get("available"):
        principale["filtered"] = filtrato
        return principale

    principale["filtered"] = filtrato
    return principale


def _html_nota_grafico_email(dati_email):
    if not dati_email.get("available"):
        return (
            f'<p class="sub"><em>{html.escape(dati_email.get("message", ""))}</em></p>'
        )
    skipped = int(dati_email.get("skipped") or 0)
    extra = (
        f" · {skipped} messaggi senza acronimo nel soggetto"
        if skipped
        else ""
    )
    oltre = int(dati_email.get("oltre_limite_grafici") or 0)
    limite_txt = (
        f" · <b>{oltre}</b> acronimi oltre i "
        f"{EMAIL_CHART_NUM_GRAFICI}×{EMAIL_CHART_ACRONIMI_PER_GRAFICO} mostrati"
        if oltre
        else ""
    )
    return (
        f'<p class="sub">Tre grafici con al massimo '
        f"<b>{EMAIL_CHART_ACRONIMI_PER_GRAFICO}</b> acronimi ciascuno (ordinati per "
        f"volume email). Una barra per settimana ISO; deduplica DATA+OGGETTO. Fonte: "
        f'<code>{html.escape(str(dati_email.get("source", "")))}</code>. '
        f'Totale mappate: <b>{dati_email["total"]}</b> su '
        f'<b>{dati_email["n_acronimi"]}</b> acronimi'
        f"{limite_txt}{extra}.</p>"
    )


def _html_nota_grafico_email_filtrato(dati_email):
    """Nota per i grafici senza mittenti in ignora.addr / other.addr."""
    filtrato = dati_email.get("filtered") or {}
    if not dati_email.get("available"):
        return ""
    if not filtrato.get("available"):
        return (
            f'<p class="sub"><em>{html.escape(filtrato.get("message", ""))}</em></p>'
        )
    skipped = int(filtrato.get("skipped") or 0)
    extra = (
        f" · {skipped} messaggi senza acronimo nel soggetto"
        if skipped
        else ""
    )
    oltre = int(filtrato.get("oltre_limite_grafici") or 0)
    limite_txt = (
        f" · <b>{oltre}</b> acronimi oltre i "
        f"{EMAIL_CHART_NUM_GRAFICI}×{EMAIL_CHART_ACRONIMI_PER_GRAFICO} mostrati"
        if oltre
        else ""
    )
    scartati = int(filtrato.get("scartati_mittente") or 0)
    regole = int(filtrato.get("n_regole_esclusione") or 0)
    files = ", ".join(
        html.escape(os.path.basename(p))
        for p in (filtrato.get("addr_files") or [])
    )
    return (
        f'<p class="sub">Stessa ripartizione (10 acronimi × 3 grafici), ma contano solo '
        f"le email il cui mittente <b>non</b> compare in "
        f"<code>ignora.addr</code> né in <code>other.addr</code> "
        f"({regole} regole caricate da {files}). "
        f"Messaggi esclusi per mittente: <b>{scartati}</b>. "
        f'Totale mappate: <b>{filtrato["total"]}</b> su '
        f'<b>{filtrato["n_acronimi"]}</b> acronimi'
        f"{limite_txt}{extra}.</p>"
    )


def _html_grafici_email_settimana(bundle, canvas_prefix):
    """Tre canvas Chart.js per un bundle email (tutti o filtrati)."""
    if not bundle or not bundle.get("available"):
        return ""
    blocks = []
    for chart in bundle.get("charts", []):
        idx = chart["index"]
        titolo = html.escape(chart.get("title", f"Parte {idx}"))
        canvas_id = f"{canvas_prefix}-{idx}"
        blocks.append(
            f'    <div class="chart-card chart-card-full">\n'
            f"      <h3>{titolo}</h3>\n"
            f'      <div class="chart-wrap-lg">'
            f'<canvas id="{canvas_id}"></canvas></div>\n'
            f"    </div>"
        )
    return "\n".join(blocks)


def _etichetta_finestra_email_mittente():
    return (
        f"{EMAIL_EXCEL_WEEK_START_YEAR}-W{EMAIL_EXCEL_WEEK_START_WEEK:02d}"
        f" … {_etichetta_settimana_corrente()}"
    )


def _dati_grafico_email_mittente_acronimo_html(
    riepilogo_acronimi, finestre_attivita=None
):
    """Chart.js: un grafico per acronimo, settimane in ascisse (W12, esclusi .addr)."""
    periodo = _etichetta_finestra_email_mittente()
    serie, fonte, settimane = _aggrega_email_settimane_per_acronimo_finestra(
        riepilogo_acronimi
    )
    if not serie:
        if fonte:
            msg = (
                f"Nessuna email mappata ad acronimo nel periodo {periodo}. "
                f"Fonte: {fonte}."
            )
        else:
            msg = (
                "Nessun dato email: copiare gli export in "
                f"{EMAIL_EXPORT_SUBDIR}/ sotto Data/ o generare email.lst "
                "(variabili EMAIL_DIR / EMAIL_LST)."
            )
        return {
            "available": False,
            "message": msg,
            "period": periodo,
            "labels": settimane,
            "charts": [],
        }

    charts = []
    totale = 0
    for acronimo, righe in serie:
        valori = [conteggio for _, conteggio in righe]
        totale += sum(valori)
        meta = (finestre_attivita or {}).get(acronimo, {})
        charts.append(
            {
                "acronimo": acronimo,
                "labels": settimane,
                "data": valori,
                "total": sum(valori),
                "status": meta.get("status") or "",
                "titolo": _etichetta_acronimo_grafico_email(
                    acronimo, finestre_attivita
                ),
                "activity_span": _activity_span_per_acronimo_grafico(
                    acronimo, finestre_attivita, settimane
                ),
            }
        )
    return {
        "available": True,
        "period": periodo,
        "source": fonte or "",
        "labels": settimane,
        "charts": charts,
        "n_acronimi": len(charts),
        "total": totale,
    }


def _html_nota_email_mittente_acronimo(dati):
    if not dati.get("available"):
        return (
            f'<p class="sub"><em>{html.escape(dati.get("message", ""))}</em></p>'
        )
    return (
        f'<p class="sub">Un grafico per acronimo: <b>settimane ISO</b> in ascisse '
        f"(da <b>{html.escape(dati.get('period', ''))}</b>), "
        f"numero totale di email in ordinata (tutti i mittenti ammessi, "
        f"senza mostrare indirizzi). Esclusi i mittenti in "
        f"<code>ignora.addr</code> e <code>other.addr</code>; deduplica "
        f"DATA+OGGETTO. Fonte: "
        f'<code>{html.escape(str(dati.get("source", "")))}</code>. '
        f"Linea orizzontale Inizio Attività→Done (col. TAG Temporali; senza "
        f"<b># Done</b>, fino alla settimana corrente), colore per Status (col. B): "
        f"<span style=\"color:#16a34a\">■</span> Acronimi Done, "
        f"<span style=\"color:#eab308\">■</span> Test in progress, "
        f"<span style=\"color:#000\">■</span> in progress / backlog, "
        f"<span style=\"color:#dc2626\">■</span> waiting for fab. "
        f"Totale nel periodo: <b>{dati.get('total', 0)}</b> email su "
        f"<b>{dati.get('n_acronimi', 0)}</b> acronimi.</p>"
    )


def _html_grafici_email_mittente_acronimo(dati):
    """Canvas Chart.js per ogni acronimo (barre per settimana ISO)."""
    if not dati.get("available"):
        return ""
    blocks = []
    for idx, chart in enumerate(dati.get("charts", [])):
        etichetta = html.escape(
            chart.get("titolo") or chart.get("acronimo", "")
        )
        tot = int(chart.get("total") or 0)
        canvas_id = f"chart-email-mittente-{idx}"
        blocks.append(
            f'    <div class="chart-card chart-card-full">\n'
            f"      <h3>{etichetta} — {tot} email nel periodo</h3>\n"
            f'      <div class="chart-wrap-lg">'
            f'<canvas id="{canvas_id}"></canvas></div>\n'
            f"    </div>"
        )
    return "\n".join(blocks)


def _dati_grafici_jkan(df):
    dates, weeks = _etichette_asse_tempo(df)
    n = len(df)
    not_started = (
        df["Under analysis"].astype(int) + df["backlog"].astype(int)
    ).tolist()
    in_delivery = _serie_wip(df)
    done = df["Acronimi done"].astype(int).tolist()
    return {
        "dates": dates,
        "weeks": weeks,
        "column_labels": KANBAN_DISPLAY_LABELS,
        "colors": KANBAN_CHART_COLORS,
        "burnup": {
            "done": done,
            "scope": _serie_totali(df),
            "target": [SCOPE_TOTALE_CARD] * n,
        },
        "burndown": _dati_burndown_jkan(df, dates, weeks, done),
        "wip": in_delivery,
        "velocity": _serie_velocita(df),
        "stacked": {
            col: df[col].astype(int).tolist() for col in KANBAN_SNAPSHOT_COLS
        },
        "columns": {
            col: df[col].astype(int).tolist() for col in KANBAN_SNAPSHOT_COLS
        },
        "scrum": {
            "not_started": not_started,
            "in_delivery": in_delivery,
            "done": done,
        },
    }


def _html_kpi_class_attr(label=None):
    """Classe CSS KPI; giallo pastello se il riquadro esiste nel report baseline."""
    if label is not None and label in BASELINE_JBOSS_RIQUADRO_TITOLI:
        highlight = True
    elif label == JKAN_KPI_LABEL_SCOPE_BASELINE:
        highlight = True
    else:
        highlight = False
    if highlight:
        return ' class="kpi kpi-stato-baseline"'
    return ' class="kpi"'


def _html_griglia_colonne_kanban():
    """Sezione HTML: un mini-grafico per ogni colonna Kanban."""
    cards = []
    for i, col in enumerate(KANBAN_SNAPSHOT_COLS):
        label = KANBAN_DISPLAY_LABELS[col]
        cards.append(
            f'    <div class="chart-card">\n'
            f'      <h3>{label}</h3>\n'
            f'      <div class="chart-wrap-sm"><canvas id="chart-col-{i}"></canvas></div>\n'
            f'    </div>'
        )
    cards.append(
        '    <div class="chart-card">\n'
        f'      <h3>{html.escape(PRODUZIONE_CHART_LABEL)}</h3>\n'
        '      <div class="chart-wrap-sm">'
        '<canvas id="chart-col-produzione"></canvas></div>\n'
        "    </div>"
    )
    return "\n".join(cards)


def _nome_acronimo_da_title(title):
    """Prima riga del Title MIRO (nome acronimo)."""
    if not title:
        return "(senza title)"
    prima = title.splitlines()[0].strip()
    return prima or "(senza title)"


def _html_acronimi_virgola(acronimi):
    """Nomi acronimo (prima riga Title) separati da virgola."""
    if not acronimi:
        return "<em>nessuno</em>"
    nomi = [_nome_acronimo_da_title(t) for t in acronimi]
    return html.escape(", ".join(nomi))


def _html_status_breakdown(status_counter):
    """Elenco Status con conteggio card, ordinato per numero decrescente."""
    if not status_counter:
        return "<em>nessuno</em>"
    items = sorted(status_counter.items(), key=lambda x: (-x[1], x[0]))
    parti = [f"{html.escape(st)} ({n})" for st, n in items]
    return ", ".join(parti)


def _merge_status_per_colonne(cols, status_per_colonna):
    merged = Counter()
    for col in cols:
        merged.update(status_per_colonna.get(col, {}))
    return dict(merged)


def _merge_acronimi_per_colonne(cols, acronimi_per_colonna):
    tutti = []
    for col in cols:
        tutti.extend(acronimi_per_colonna.get(col, []))
    return sorted(set(tutti))


def _html_kpi_box_dettaglio(status_counter, acronimi, extra_lines=None):
    """Dettaglio KPI: Status con conteggio e lista acronimi."""
    lines = []
    if status_counter:
        n_status = sum(status_counter.values())
        lines.append(
            f"Status ({n_status}): {_html_status_breakdown(status_counter)}"
        )
    if acronimi is not None:
        lines.append(
            f"Acronimi ({len(acronimi)}): {_html_acronimi_virgola(acronimi)}"
        )
    if extra_lines:
        lines.extend(extra_lines)
    return "<br>".join(lines) if lines else ""


def _html_kpi_top_row_dettaglio(
    riepilogo, df, tot_ultimo, done_ultimo, wip_ultimo, not_started_ultimo
):
    """Seconda riga di 6 KPI sotto il riassunto: Status + acronimi per ciascun riquadro."""
    if not riepilogo:
        return ""
    status_pc = riepilogo.get("status_per_colonna", {})
    acronimi_pc = riepilogo.get("acronimi_per_colonna", {})
    all_cols = KANBAN_SNAPSHOT_COLS
    not_started_cols = ["Under analysis", "backlog"]

    snapshot_dates = [
        row["data"].strftime("%d/%m/%Y") for _, row in df.iterrows()
    ]
    snapshot_extra = [
        f"Date ({len(snapshot_dates)}): "
        f"{html.escape(', '.join(snapshot_dates)) if snapshot_dates else 'nessuna'}"
    ]

    boxes = [
        (
            "Scope tracciato",
            tot_ultimo,
            _html_kpi_box_dettaglio(
                _merge_status_per_colonne(all_cols, status_pc),
                _merge_acronimi_per_colonne(all_cols, acronimi_pc),
            ),
        ),
        (
            "Target card",
            SCOPE_TOTALE_CARD,
            _html_kpi_box_dettaglio(
                None,
                None,
                extra_lines=["Target di progetto: 30 card"],
            ),
        ),
        (
            "Non avviato (Under analysis + Backlog)",
            not_started_ultimo,
            _html_kpi_box_dettaglio(
                _merge_status_per_colonne(not_started_cols, status_pc),
                _merge_acronimi_per_colonne(not_started_cols, acronimi_pc),
            ),
        ),
        (
            "In delivery (WIP)",
            wip_ultimo,
            _html_kpi_box_dettaglio(
                _merge_status_per_colonne(WIP_SNAPSHOT_COLS, status_pc),
                _merge_acronimi_per_colonne(WIP_SNAPSHOT_COLS, acronimi_pc),
            ),
        ),
        (
            "Acronimi Done",
            done_ultimo,
            _html_kpi_box_dettaglio(
                status_pc.get("Acronimi done", {}),
                acronimi_pc.get("Acronimi done", []),
            ),
        ),
        (
            PRODUZIONE_CHART_LABEL,
            len(riepilogo.get("acronimi_in_produzione", [])),
            _html_kpi_box_dettaglio(
                None,
                riepilogo.get("acronimi_in_produzione", []),
            ),
        ),
        (
            "Snapshot",
            len(df),
            _html_kpi_box_dettaglio(None, None, extra_lines=snapshot_extra),
        ),
    ]

    return "\n".join(
        f'    <div{_html_kpi_class_attr(label)}><b>{val}</b><span>'
        f'{html.escape(label)}'
        + (f"<br><small>{dettaglio}</small>" if dettaglio else "")
        + "</span></div>"
        for label, val, dettaglio in boxes
    )


def _html_dettaglio_per_colonna(per_colonna):
    """Breakdown acronimi concordati per colonna Kanban."""
    parti = []
    for col in KANBAN_SNAPSHOT_COLS:
        acronimi = per_colonna.get(col, [])
        label = html.escape(KANBAN_DISPLAY_LABELS[col])
        n = len(acronimi)
        lista = _html_acronimi_virgola(acronimi)
        parti.append(f"<strong>{label} ({n})</strong> {lista}")
    return "<br>".join(parti)


def _testo_colonne_kanban_concordati():
    """Etichette display delle colonne Kanban sommate in Acronimi concordati."""
    return ", ".join(KANBAN_DISPLAY_LABELS[col] for col in KANBAN_SNAPSHOT_COLS)


def _html_kpi_acronimi(riepilogo):
    """Scatole KPI HTML: target, concordati, in verifica."""
    if not riepilogo:
        return ""
    colonne = html.escape(_testo_colonne_kanban_concordati())
    concordati = riepilogo.get("acronimi_concordati", [])
    in_verifica = riepilogo.get("acronimi_in_verifica", [])
    per_colonna = riepilogo.get("acronimi_per_colonna", {})

    dettagli = [
        ("Acronimi target", riepilogo["target"], ""),
        (
            "Acronimi concordati",
            riepilogo["concordati"],
            (
                f"Somma colonne Kanban: {colonne}<br>"
                f"Acronimi ({len(concordati)}): "
                f"{_html_dettaglio_per_colonna(per_colonna)}"
            ),
        ),
        (
            "Acronimi in verifica",
            riepilogo["in_verifica"],
            (
                "Status: new - to be verified<br>"
                f"Acronimi ({len(in_verifica)}): "
                f"{_html_acronimi_virgola(in_verifica)}"
            ),
        ),
    ]
    return "\n".join(
        f'    <div{_html_kpi_class_attr(label)}><b>{val}</b><span>'
        f'{html.escape(label)}'
        + (f"<br><small>{dettaglio}</small>" if dettaglio else "")
        + "</span></div>"
        for label, val, dettaglio in dettagli
    )


JKAN_HTML_INDICE_SEZIONI = (
    ("acronimi-scope", "Riepilogo acronimi"),
    ("stima-ore", "Bontà stima (ore stimate vs lavorate)"),
    ("done-produzione", "Acronimi Done e in Produzione"),
    ("cfd", "Cumulative Flow Diagram (CFD)"),
    ("columns-all", "Evoluzione colonne Kanban — vista comparata"),
    ("columns-grid", "Evoluzione per colonna Kanban"),
    ("scrum-pipeline", "Pipeline Scrum"),
    ("burnup", "Burnup — Acronimi Done vs scope"),
    ("burndown", "Burndown — card rimanenti"),
    ("stacked", "Distribuzione card per colonna"),
    ("wip", "WIP — lavoro in corso"),
    ("velocity", "Velocità — throughput per snapshot"),
    ("email-settimana", "Email per acronimo e settimana"),
    ("email-mittente-acronimo", "Email per mittente e acronimo"),
    ("tabella", "Storico dbJKAN.csv"),
)


def _html_indice_sezioni_jkan():
    """Indice con link alle sezioni del report HTML."""
    righe = "\n".join(
        f'      <li><a href="#{html.escape(sezione_id)}">'
        f"{html.escape(etichetta)}</a></li>"
        for sezione_id, etichetta in JKAN_HTML_INDICE_SEZIONI
    )
    return f"""  <nav class="page-index" aria-label="Indice contenuti">
    <p class="page-index-heading">Indice</p>
    <ul>
{righe}
    </ul>
  </nav>"""


BASELINE_JBOSS_HTML_INDICE_SEZIONI = (
    ("acronimi-scope", "Riepilogo acronimi"),
    ("done-produzione", "Acronimi Done e in Produzione"),
    ("cfd", "Cumulative Flow Diagram (CFD)"),
    ("columns-all", "Evoluzione colonne Kanban"),
    ("columns-grid", "Evoluzione per colonna Kanban"),
    ("burnup", "Burnup — Acronimi Done vs scope"),
    ("wip", "WIP — lavoro in corso"),
)

BASELINE_JBOSS_ACRONIMI_RIQUADRI = (
    ("scope", "acronimi_concordati"),
    ("Backlog", "backlog"),
    ("In progress", "in progress"),
    ("Waiting for fabric", "waiting for fab."),
    ("Fab. Test in progress", "Fab test in progress"),
    ("Acronimi Done", "Acronimi done"),
)
# Titoli riquadro nel report baseline (per evidenziazione giallo pastello nel report completo).
BASELINE_JBOSS_RIQUADRO_TITOLI = frozenset(
    titolo for titolo, _ in BASELINE_JBOSS_ACRONIMI_RIQUADRI
) | {PRODUZIONE_CHART_LABEL}
JKAN_KPI_LABEL_SCOPE_BASELINE = "Acronimi concordati"


def _html_indice_sezioni_baseline_jboss():
    righe = "\n".join(
        f'      <li><a href="#{html.escape(sezione_id)}">'
        f"{html.escape(etichetta)}</a></li>"
        for sezione_id, etichetta in BASELINE_JBOSS_HTML_INDICE_SEZIONI
    )
    return f"""  <nav class="page-index" aria-label="Indice contenuti">
    <p class="page-index-heading">Indice</p>
    <ul>
{righe}
    </ul>
  </nav>"""


def _html_riquadri_acronimi_baseline(riepilogo, evidenzia_baseline=False):
    """Riquadri scope e colonne Kanban + Produzione (Done con tag)."""
    if not riepilogo:
        return ""
    per_colonna = riepilogo.get("acronimi_per_colonna", {})
    blocchi = []
    for titolo, chiave in BASELINE_JBOSS_ACRONIMI_RIQUADRI:
        if chiave == "acronimi_concordati":
            acronimi = riepilogo.get("acronimi_concordati", [])
        else:
            acronimi = per_colonna.get(chiave, [])
        n = len(acronimi)
        lista = _html_acronimi_virgola(acronimi)
        cls = _html_kpi_class_attr(titolo if evidenzia_baseline else None)
        blocchi.append(
            f'    <div{cls}><b>{n}</b><span>'
            f"{html.escape(titolo)}<br><small>Acronimi ({n}): {lista}</small>"
            f"</span></div>"
        )
    prod = riepilogo.get("acronimi_in_produzione", [])
    n_prod = len(prod)
    cls_prod = _html_kpi_class_attr(
        PRODUZIONE_CHART_LABEL if evidenzia_baseline else None
    )
    blocchi.append(
        f'    <div{cls_prod}><b>{n_prod}</b><span>'
        f"In Produzione<br><small>"
        f"Acronimi ({n_prod}): {_html_acronimi_virgola(prod)}</small>"
        f"</span></div>"
    )
    return "\n".join(blocchi)


def _html_griglia_colonne_kanban_baseline():
    cards = []
    for i, col in enumerate(KANBAN_SNAPSHOT_COLS):
        label = KANBAN_DISPLAY_LABELS[col]
        cards.append(
            f'    <div class="chart-card chart-card-col-lg">\n'
            f'      <h3>{label}</h3>\n'
            f'      <div class="chart-wrap-col-lg">'
            f'<canvas id="chart-col-{i}"></canvas></div>\n'
            f'    </div>'
        )
    cards.append(
        '    <div class="chart-card chart-card-col-lg">\n'
        f'      <h3>{html.escape(PRODUZIONE_CHART_LABEL)}</h3>\n'
        '      <div class="chart-wrap-col-lg">'
        '<canvas id="chart-col-produzione"></canvas></div>\n'
        "    </div>"
    )
    return "\n".join(cards)


def _js_griglia_colonne_kanban_baseline():
    blocks = []
    for i, col in enumerate(KANBAN_SNAPSHOT_COLS):
        label = json.dumps(KANBAN_DISPLAY_LABELS[col], ensure_ascii=False)
        color = json.dumps(KANBAN_CHART_COLORS[col])
        fill = json.dumps(KANBAN_CHART_FILL[col])
        key = json.dumps(col, ensure_ascii=False)
        blocks.append(f"""
  new Chart(document.getElementById("chart-col-{i}"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: {label},
        data: D.columns[{key}],
        borderColor: {color},
        backgroundColor: {fill},
        fill: true, tension: 0.3, pointRadius: 4
      }}]
    }},
    options: baseOptsCol
  }});""")
    prod_label = json.dumps(PRODUZIONE_CHART_LABEL, ensure_ascii=False)
    prod_color = json.dumps(PRODUZIONE_CHART_COLOR)
    prod_fill = json.dumps(PRODUZIONE_CHART_FILL)
    blocks.append(f"""
  new Chart(document.getElementById("chart-col-produzione"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: {prod_label},
        data: (D.produzione && D.produzione.cumulativa) ? D.produzione.cumulativa : [],
        borderColor: {prod_color},
        backgroundColor: {prod_fill},
        fill: true, tension: 0.3, pointRadius: 4
      }}]
    }},
    options: baseOptsCol
  }});""")
    return "".join(blocks)


def _js_griglia_colonne_kanban():
    """JavaScript: grafici linea per singola colonna Kanban."""
    blocks = []
    for i, col in enumerate(KANBAN_SNAPSHOT_COLS):
        label = json.dumps(KANBAN_DISPLAY_LABELS[col], ensure_ascii=False)
        color = json.dumps(KANBAN_CHART_COLORS[col])
        fill = json.dumps(KANBAN_CHART_FILL[col])
        key = json.dumps(col, ensure_ascii=False)
        blocks.append(f"""
  new Chart(document.getElementById("chart-col-{i}"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: {label},
        data: D.columns[{key}],
        borderColor: {color},
        backgroundColor: {fill},
        fill: true, tension: 0.3, pointRadius: 3
      }}]
    }},
    options: baseOptsSm
  }});""")
    prod_label = json.dumps(PRODUZIONE_CHART_LABEL, ensure_ascii=False)
    prod_color = json.dumps(PRODUZIONE_CHART_COLOR)
    prod_fill = json.dumps(PRODUZIONE_CHART_FILL)
    blocks.append(f"""
  new Chart(document.getElementById("chart-col-produzione"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: {prod_label},
        data: (D.produzione && D.produzione.cumulativa) ? D.produzione.cumulativa : [],
        borderColor: {prod_color},
        backgroundColor: {prod_fill},
        fill: true, tension: 0.3, pointRadius: 3
      }}]
    }},
    options: baseOptsSm
  }});""")
    return "".join(blocks)


def genera_html_jkan(
    df,
    html_path,
    data_ultimo_snapshot=None,
    riepilogo_acronimi=None,
    riepilogo_stima=None,
    finestre_attivita=None,
    card=None,
):
    """Genera report HTML Scrum/Kanban con burnup, burndown, CFD ed evoluzione colonne."""
    if df.empty:
        return

    dati = _dati_grafici_jkan(df)
    produzione_serie = serie_cumulativa_in_produzione_per_snapshot(df, card or [])
    dati["scrum"]["produzione"] = produzione_serie
    dati["produzione"] = {"cumulativa": produzione_serie}
    dati["burnup"]["produzione"] = produzione_serie
    done_senza_prod, in_prod_cfd = serie_cfd_done_senza_produzione_e_produzione(
        df, produzione_serie
    )
    dati["cfd"] = {
        "done_senza_produzione": done_senza_prod,
        "in_produzione": in_prod_cfd,
    }
    dati["stima"] = _dati_stima_ore_grafici(riepilogo_stima or [])
    dati_email = _dati_grafico_email_settimana(riepilogo_acronimi)
    dati["email_weekly"] = dati_email
    dati_email_mittente = _dati_grafico_email_mittente_acronimo_html(
        riepilogo_acronimi,
        finestre_attivita=finestre_attivita,
    )
    dati["email_mittente_acronimo"] = dati_email_mittente
    chart_json = json.dumps(dati, ensure_ascii=False)
    nota_email_html = _html_nota_grafico_email(dati_email)
    email_chart_html = _html_grafici_email_settimana(
        dati_email, "chart-email-weekly"
    )
    nota_email_filtrata_html = _html_nota_grafico_email_filtrato(dati_email)
    email_chart_filtrata_html = _html_grafici_email_settimana(
        dati_email.get("filtered"), "chart-email-weekly-excl"
    )
    nota_email_mittente_html = _html_nota_email_mittente_acronimo(
        dati_email_mittente
    )
    email_mittente_chart_html = _html_grafici_email_mittente_acronimo(
        dati_email_mittente
    )
    kpi_stima_html = _html_kpi_stima_ore(dati["stima"]["summary"])
    burndown_forecast_html = _html_burndown_forecast(dati["burndown"]["forecast"])
    griglia_html = _html_griglia_colonne_kanban()
    js_colonne = _js_griglia_colonne_kanban()
    kpi_acronimi_html = _html_kpi_acronimi(riepilogo_acronimi)
    riquadri_colonne_html = _html_riquadri_acronimi_baseline(
        riepilogo_acronimi, evidenzia_baseline=True
    )
    thead_cols = "".join(
        f"<th>{KANBAN_DISPLAY_LABELS[col]}</th>" for col in KANBAN_SNAPSHOT_COLS
    )
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    ultima = (
        data_ultimo_snapshot.strftime("%d/%m/%Y")
        if data_ultimo_snapshot
        else df["data"].iloc[-1].strftime("%d/%m/%Y")
    )
    tot_ultimo = int(somma_colonne_scope(df).iloc[-1])
    done_ultimo = int(df["Acronimi done"].iloc[-1])
    wip_ultimo = int(df[WIP_SNAPSHOT_COLS].iloc[-1].sum())
    not_started_ultimo = int(
        df["Under analysis"].iloc[-1] + df["backlog"].iloc[-1]
    )
    kpi_top_dettaglio_html = _html_kpi_top_row_dettaglio(
        riepilogo_acronimi,
        df,
        tot_ultimo,
        done_ultimo,
        wip_ultimo,
        not_started_ultimo,
    )

    tabella_rows = []
    for _, row in df.iterrows():
        cells = [row["data"].strftime("%d/%m/%Y")]
        cells += [str(int(row[col])) for col in KANBAN_SNAPSHOT_COLS]
        cells.append(str(int(somma_colonne_scope(df).loc[row.name])))
        tabella_rows.append(
            "<tr>" + "".join(f"<td>{c}</td>" for c in cells) + "</tr>"
        )
    tabella_html = "\n".join(tabella_rows)
    indice_html = _html_indice_sezioni_jkan()

    html = f"""<!DOCTYPE html>
<html lang="it">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>JKAN — Report Scrum Kanban</title>
  <style>
    :root {{
      --bg: #f8fafc; --card: #fff; --text: #1e293b; --muted: #64748b;
      --accent: #1a56db; --border: #e2e8f0;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: system-ui, -apple-system, sans-serif;
      background: var(--bg); color: var(--text); line-height: 1.5;
    }}
    main {{ max-width: 1200px; margin: 0 auto; padding: 1.5rem 1rem 3rem; }}
    h1 {{ margin: 0 0 .25rem; font-size: 1.6rem; }}
    .sub {{ color: var(--muted); margin: 0 0 1rem; font-size: .92rem; }}
    .sub.forecast {{ margin-top: -.35rem; }}
    .sub.forecast b {{ color: #0f766e; }}
    .kpis {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(130px, 1fr));
      gap: .75rem; margin-bottom: 1.5rem;
    }}
    .kpi {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: .85rem 1rem;
    }}
    .kpi.kpi-stato-baseline {{ background: #fffde7; }}
    .kpi b {{ display: block; font-size: 1.5rem; color: var(--accent); }}
    .kpi span {{ font-size: .85rem; color: var(--muted); }}
    .kpi span small {{ display: block; margin-top: .35rem; font-size: .78rem; line-height: 1.35; color: var(--muted); }}
    .kpis-acronimi {{
      grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
    }}
    .kpis-acronimi .kpi span small {{
      max-height: 14rem; overflow-y: auto;
    }}
    section {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: 1rem 1.25rem; margin-bottom: 1.25rem;
    }}
    section {{ scroll-margin-top: .75rem; }}
    section h2 {{ margin: 0 0 .75rem; font-size: 1.1rem; }}
    .page-index {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: .75rem 1rem 1rem; margin: 0 0 1.25rem;
    }}
    .page-index-heading {{
      margin: 0 0 .5rem; font-size: .95rem; font-weight: 600;
    }}
    .page-index ul {{
      margin: 0; padding: 0; list-style: none;
      display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
      gap: .35rem .75rem;
    }}
    .page-index a {{
      color: var(--accent); text-decoration: none; font-size: .9rem;
    }}
    .page-index a:hover {{ text-decoration: underline; }}
    .chart-wrap {{ position: relative; height: 340px; }}
    .chart-wrap-lg {{ position: relative; height: 400px; }}
    .chart-grid {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
      gap: 1rem;
    }}
    .chart-card {{
      border: 1px solid var(--border); border-radius: 6px; padding: .75rem;
      background: #fafbfc;
    }}
    .chart-card h3 {{ margin: 0 0 .5rem; font-size: .95rem; font-weight: 600; }}
    .chart-caption {{
      margin: 0 0 .75rem; font-size: .85rem; color: var(--muted); line-height: 1.45;
    }}
    .stima-scrum-heading {{
      margin: 1.25rem 0 .35rem; font-size: 1rem; font-weight: 600;
    }}
    .email-subsection {{ margin: 1.5rem 0 .5rem; font-size: 1rem; font-weight: 600; }}
    .chart-card-full {{ margin-top: 1rem; }}
    .chart-card-full .sub {{ margin: 0 0 .75rem; }}
    .chart-wrap-ratio-all {{ position: relative; width: 100%; min-height: 360px; }}
    .chart-wrap-sm {{ position: relative; height: 200px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: .9rem; }}
    th, td {{ border: 1px solid var(--border); padding: .45rem .6rem; text-align: center; }}
    th {{ background: #f1f5f9; }}
    td:first-child, th:first-child {{ text-align: left; }}
  </style>
</head>
<body>
<main>
  <h1>JKAN — Report Scrum Kanban</h1>
{indice_html}
  <p class="sub">Generato il {now_str} · ultimo snapshot: {ultima}</p>

  <div class="kpis">
    <div class="kpi"><b>{tot_ultimo}</b><span>Scope tracciato</span></div>
    <div class="kpi"><b>{SCOPE_TOTALE_CARD}</b><span>Target card</span></div>
    <div class="kpi"><b>{not_started_ultimo}</b><span>Non avviato (Under analysis + Backlog)</span></div>
    <div class="kpi"><b>{wip_ultimo}</b><span>In delivery (WIP)</span></div>
    <div class="kpi"><b>{done_ultimo}</b><span>Acronimi Done</span></div>
    <div class="kpi"><b>{len(df)}</b><span>Snapshot</span></div>
  </div>

  <div class="kpis kpis-acronimi">
{kpi_top_dettaglio_html}
  </div>

  <section id="acronimi-scope">
    <h2>Riepilogo acronimi</h2>
    <p class="sub">Snapshot corrente: target di progetto, scope concordato sul board Kanban, card in verifica e gap residuo. Generato il {now_str}.</p>
    <div class="kpis kpis-acronimi">
{kpi_acronimi_html}
    </div>
    <h3 class="sub" style="margin-top:1rem;font-size:.98rem;color:var(--text);font-weight:600;">Stato per colonna (come report baseline JBoss)</h3>
    <div class="kpis kpis-acronimi">
{riquadri_colonne_html}
    </div>
  </section>

  <section id="stima-ore">
    <h2>Bontà stima — colonne F/G (stima) vs T/U (lavorato)</h2>
    <p class="sub">Snapshot corrente del foglio <b>data-all</b>: <b>F</b> Giornate Stimate (tag <code># Estimate</code>), <b>G</b> Ore Stimate (F×8), <b>U</b> Totale ore lavorate (Working+Rework+Fix), <b>T</b> Totale Lavorate (gg). Nei grafici «tutti gli acronimi», le card <b>Acronimi Done</b> sono in verde. Utile in ottica Scrum per la retrospettiva sull'affidabilità delle stime di sprint/rilascio.</p>
{kpi_stima_html}
    <div class="chart-grid">
      <div class="chart-card">
        <h3>Delta ore per card Done</h3>
        <p class="chart-caption">Scostamento in ore tra stima e consuntivo: <b>G − U</b> (Ore Stimate meno Totale ore lavorate). Solo card in stato <b>Acronimi Done</b> con entrambi i valori. Barra verde: delta positivo (si è lavorato <em>meno</em> del previsto, margine sulla stima); rossa: delta negativo (si è superata la stima). Ordine per delta decrescente.</p>
        <div class="chart-wrap"><canvas id="chart-stima-delta"></canvas></div>
      </div>
      <div class="chart-card">
        <h3>Rapporto lavorato/stima (Done)</h3>
        <p class="chart-caption">Quanto del lavoro stimato è stato effettivamente consumato: <b>U ÷ G</b> (stesso insieme di card del grafico a sinistra). Valore <b>1,0</b> (linea tratteggiata) = stima in linea con il consuntivo; <b>&lt; 1</b> = sotto stima; <b>&gt; 1</b> = oltre stima. In retrospettiva Scrum indica se il team ha tendenza a sovrastimare o sottostimare il completamento.</p>
        <div class="chart-wrap"><canvas id="chart-stima-ratio"></canvas></div>
      </div>
    </div>
    <h3 class="stima-scrum-heading">Lettura Scrum — giornate stimate vs consuntivo</h3>
    <p class="sub">Confronti aggiuntivi sulle card <b>Acronimi Done</b> con stima valida: allineati alle colonne Excel e alle fasce colore della colonna <b>S — % Stimato/Lavorato</b> (≤75% verde, 76–85% giallo, 86–100% rosso pastello, &gt;100% rosso).</p>
    <div class="chart-grid">
      <div class="chart-card">
        <h3>Giornate stimate (F) vs giorni lavorati (T)</h3>
        <p class="chart-caption">Ogni punto è una card Done: asse X = <b>F</b>, asse Y = <b>T</b>. La diagonale indica <b>F = T</b>. Punti sotto la linea: meno giorni lavorati rispetto alla stima in giornate; sopra: più giorni effettivi.</p>
        <div class="chart-wrap"><canvas id="chart-stima-scatter-gg"></canvas></div>
      </div>
      <div class="chart-card">
        <h3>% lavorato su stima (col. S) — Done</h3>
        <p class="chart-caption">Percentuale <b>(U ÷ G) × 100</b> come in colonna S. <b>100%</b> = stima esaurita; oltre 100% = sforamento. Ordine per percentuale decrescente.</p>
        <div class="chart-wrap"><canvas id="chart-stima-percent-done"></canvas></div>
      </div>
      <div class="chart-card">
        <h3>Distribuzione accuratezza stime (Done)</h3>
        <p class="chart-caption">Quante card Done cadono in ciascuna fascia di colonna S. Aiuta a capire se le stime del backlog completato sono in genere conservative, realistiche o ottimistiche.</p>
        <div class="chart-wrap"><canvas id="chart-stima-buckets"></canvas></div>
      </div>
    </div>
    <div class="chart-card chart-card-full">
      <h3>Totali team — stima vs lavorato (Done confrontabili)</h3>
      <p class="chart-caption">Somma di <b>F</b> vs <b>T</b> (giornate) e <b>G</b> vs <b>U</b> (ore) su tutte le card Done con stima utilizzabile: vista aggregata per capacity/release planning, complementare ai grafici per singola card.</p>
      <div class="chart-wrap"><canvas id="chart-stima-team-totals"></canvas></div>
    </div>
    <div class="chart-card chart-card-full">
      <h3>Rapporto lavorato/stima — tutti gli acronimi</h3>
      <p class="sub">Card del foglio data-all in ordine alfabetico, esclusi Status <b>POC</b>, <b>POC 10</b> e <b>Abandoned</b> e l'acronimo <b>LIBRERIE list</b>. Barra assente se il rapporto non è calcolabile (ore stimate mancanti o pari a zero). Altezza del grafico adattata al numero di acronimi.</p>
      <div class="chart-wrap-ratio-all" id="chart-stima-ratio-all-wrap">
        <canvas id="chart-stima-ratio-all"></canvas>
      </div>
    </div>
    <div class="chart-card chart-card-full">
      <h3>Rapporto lavorato (V) e attesa (K) — Acronimi Done</h3>
      <p class="sub">Per ogni card completata: quota ore lavorate (col. V) e in attesa (col. K) sul totale V+K. Tooltip con valori in ore.</p>
      <div class="chart-wrap-ratio-all" id="chart-lavorato-attesa-done-wrap">
        <canvas id="chart-lavorato-attesa-done"></canvas>
      </div>
    </div>
    <div class="chart-card chart-card-full">
      <h3>Rapporto lavorato (V) e attesa (K) — tutti gli acronimi</h3>
      <p class="sub">Stesse esclusioni del grafico rapporto/stima (<b>POC</b>, <b>POC 10</b>, <b>Abandoned</b>, <b>LIBRERIE list</b>). Barre impilate se V+K &gt; 0.</p>
      <div class="chart-wrap-ratio-all" id="chart-lavorato-attesa-all-wrap">
        <canvas id="chart-lavorato-attesa-all"></canvas>
      </div>
    </div>
  </section>

  <section id="done-produzione">
    <h2>Acronimi Done e in Produzione</h2>
    <p class="sub">Andamento cumulativo Done e messa in produzione rispetto al tempo.</p>
    <div class="chart-wrap-lg"><canvas id="chart-done-produzione"></canvas></div>
  </section>

  <section id="cfd">
    <h2>Cumulative Flow Diagram (CFD)</h2>
    <p class="sub">Aree da colonne Kanban; <b>Acronimi Done</b> è scissa tra completati non ancora in produzione e <b>In Produzione</b>.</p>
    <div class="chart-wrap-lg"><canvas id="chart-cfd"></canvas></div>
  </section>

  <section id="columns-all">
    <h2>Evoluzione colonne Kanban — vista comparata</h2>
    <p class="sub">Andamento di tutte le colonne nello stesso grafico.</p>
    <div class="chart-wrap-lg"><canvas id="chart-columns-all"></canvas></div>
  </section>

  <section id="columns-grid">
    <h2>Evoluzione per colonna Kanban</h2>
    <p class="sub">Dettaglio snapshot-by-snapshot di ciascuna colonna del board.</p>
    <div class="chart-grid">
{griglia_html}
    </div>
  </section>

  <section id="scrum-pipeline">
    <h2>Pipeline Scrum — non avviato / in delivery / completato</h2>
    <p class="sub">Aggregazione per fase: analisi e backlog (upstream), lavorazione e test (delivery), acronimi completati.</p>
    <div class="chart-wrap"><canvas id="chart-scrum"></canvas></div>
  </section>

  <section id="burnup">
    <h2>Burnup — Acronimi Done vs scope</h2>
    <p class="sub">Scope tracciato = somma di tutte le colonne. Linea tratteggiata: target {SCOPE_TOTALE_CARD} card.</p>
    <div class="chart-wrap"><canvas id="chart-burnup"></canvas></div>
  </section>

  <section id="burndown">
    <h2>Burndown — card rimanenti vs target</h2>
    <p class="sub">Rimanente = target {SCOPE_TOTALE_CARD} − Acronimi Done. Linea tratteggiata: andamento ideale lineare dal primo all'ultimo snapshot.</p>
{burndown_forecast_html}
    <div class="chart-wrap"><canvas id="chart-burndown"></canvas></div>
  </section>

  <section id="stacked">
    <h2>Distribuzione card per colonna (barre impilate)</h2>
    <div class="chart-wrap"><canvas id="chart-stacked"></canvas></div>
  </section>

  <section id="wip">
    <h2>WIP — lavoro in corso</h2>
    <p class="sub">In progress + Waiting for fabric + Fab. Test in progress.</p>
    <div class="chart-wrap"><canvas id="chart-wip"></canvas></div>
  </section>

  <section id="velocity">
    <h2>Velocità — throughput per snapshot</h2>
    <p class="sub">Incremento di Acronimi Done rispetto allo snapshot precedente.</p>
    <div class="chart-wrap"><canvas id="chart-velocity"></canvas></div>
  </section>

  <section id="email-settimana">
    <h2>Email per acronimo e settimana</h2>
{nota_email_html}
{email_chart_html}
    <h3 class="email-subsection">Esclusi mittenti (ignora.addr / other.addr)</h3>
{nota_email_filtrata_html}
{email_chart_filtrata_html}
  </section>

  <section id="email-mittente-acronimo">
    <h2>Email per mittente e acronimo</h2>
{nota_email_mittente_html}
{email_mittente_chart_html}
  </section>

  <section id="tabella">
    <h2>Storico dbJKAN.csv</h2>
    <table>
      <thead>
        <tr>
          <th>Data</th>
          {thead_cols}
          <th>Totale</th>
        </tr>
      </thead>
      <tbody>
        {tabella_html}
      </tbody>
    </table>
  </section>
</main>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4/dist/chart.umd.min.js"></script>
<script>
(function() {{
  const D = {chart_json};
  const COLS = {json.dumps(KANBAN_SNAPSHOT_COLS, ensure_ascii=False)};
  const axisLabels = D.dates.map(function(d, i) {{ return [d, D.weeks[i]]; }});
  const baseOpts = {{
    responsive: true,
    maintainAspectRatio: false,
    plugins: {{ legend: {{ position: "top" }} }},
    scales: {{
      x: {{ ticks: {{ maxRotation: 0, autoSkip: true }} }},
      y: {{ beginAtZero: true, ticks: {{ precision: 0 }} }}
    }}
  }};
  const baseOptsSm = Object.assign({{}}, baseOpts, {{
    plugins: {{ legend: {{ display: false }} }}
  }});

  const serieInProduzione = (D.produzione && D.produzione.cumulativa)
    ? D.produzione.cumulativa
    : (D.scrum.produzione || []);
  const PROD_COLOR = {json.dumps(PRODUZIONE_CHART_COLOR)};
  const PROD_FILL = {json.dumps(PRODUZIONE_CHART_FILL)};
  const PROD_LABEL = {json.dumps(PRODUZIONE_CHART_LABEL, ensure_ascii=False)};

  function datasetInProduzioneLine(extra) {{
    return Object.assign({{
      label: PROD_LABEL,
      data: serieInProduzione,
      borderColor: PROD_COLOR,
      backgroundColor: "transparent",
      fill: false,
      tension: 0.25,
      pointRadius: 4,
      borderWidth: 2.5,
      order: 0
    }}, extra || {{}});
  }}

  function datasetInProduzioneArea(extra) {{
    return Object.assign({{
      label: PROD_LABEL,
      data: serieInProduzione,
      borderColor: PROD_COLOR,
      backgroundColor: PROD_FILL,
      fill: true,
      tension: 0.25,
      pointRadius: 4
    }}, extra || {{}});
  }}

  function colDataset(col, stackId) {{
    return {{
      label: D.column_labels[col] || col,
      data: D.stacked[col],
      borderColor: D.colors[col],
      backgroundColor: D.colors[col],
      stack: stackId,
      fill: true,
      tension: 0.25,
      pointRadius: 2
    }};
  }}

  function stackedCfdArea(label, data, color, stackId) {{
    return {{
      label: label,
      data: data,
      borderColor: color,
      backgroundColor: color,
      stack: stackId,
      fill: true,
      tension: 0.25,
      pointRadius: 2
    }};
  }}

  function legendeSoloPrimaSerie(datasets) {{
    return datasets.map(function(ds, index) {{
      return Object.assign({{}}, ds, {{ hidden: index !== 0 }});
    }});
  }}

  function buildCfdDatasets() {{
    const split = D.cfd || {{}};
    const out = [];
    COLS.forEach(function(col) {{
      if (col === "Acronimi done") {{
        out.push(stackedCfdArea(
          D.column_labels[col] || col,
          split.done_senza_produzione || D.stacked[col],
          D.colors[col],
          "cfd"
        ));
        out.push(stackedCfdArea(
          PROD_LABEL,
          split.in_produzione || [],
          PROD_COLOR,
          "cfd"
        ));
      }} else {{
        out.push(colDataset(col, "cfd"));
      }}
    }});
    return out;
  }}

  new Chart(document.getElementById("chart-cfd"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie(buildCfdDatasets())
    }},
    options: Object.assign({{}}, baseOpts, {{
      scales: {{
        x: {{ stacked: true, ticks: {{ maxRotation: 0, autoSkip: true }} }},
        y: {{ stacked: true, beginAtZero: true, ticks: {{ precision: 0 }} }}
      }},
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-columns-all"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie(COLS.map(function(col) {{
        return {{
          label: D.column_labels[col] || col,
          data: D.columns[col],
          borderColor: D.colors[col],
          backgroundColor: "transparent",
          fill: false,
          tension: 0.3,
          pointRadius: 3
        }};
      }}).concat([datasetInProduzioneLine({{ borderDash: [5, 3] }})]))
    }},
    options: Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-done-produzione"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie([
        {{
          label: "Acronimi Done",
          data: D.scrum.done,
          borderColor: "#10b981",
          backgroundColor: "rgba(16,185,129,0.12)",
          fill: true, tension: 0.25, pointRadius: 4
        }},
        datasetInProduzioneArea()
      ])
    }},
    options: Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-scrum"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [
        {{
          label: "Non avviato (Under analysis + Backlog)",
          data: D.scrum.not_started,
          borderColor: "#6366f1",
          backgroundColor: "rgba(99,102,241,0.12)",
          fill: true, tension: 0.25, pointRadius: 3
        }},
        {{
          label: "In delivery (WIP)",
          data: D.scrum.in_delivery,
          borderColor: "#1a56db",
          backgroundColor: "rgba(26,86,219,0.12)",
          fill: true, tension: 0.25, pointRadius: 3
        }},
        {{
          label: "Acronimi Done",
          data: D.scrum.done,
          borderColor: "#10b981",
          backgroundColor: "rgba(16,185,129,0.12)",
          fill: true, tension: 0.25, pointRadius: 3
        }}
      ]
    }},
    options: baseOpts
  }});

  new Chart(document.getElementById("chart-burnup"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie([
        {{
          label: "Acronimi Done",
          data: D.burnup.done,
          borderColor: "#10b981",
          backgroundColor: "rgba(16,185,129,0.15)",
          fill: true, tension: 0.25, pointRadius: 4
        }},
        datasetInProduzioneArea(),
        {{
          label: "Scope tracciato",
          data: D.burnup.scope,
          borderColor: "#64748b",
          borderDash: [6, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0.25, pointRadius: 3
        }},
        {{
          label: "Target card ({SCOPE_TOTALE_CARD})",
          data: D.burnup.target,
          borderColor: "#cbd5e1",
          borderDash: [2, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0, pointRadius: 0
        }}
      ])
    }},
    options: baseOpts
  }});

  new Chart(document.getElementById("chart-burndown"), {{
    type: "line",
    data: {{
      labels: D.burndown.dates.map(function(d, i) {{
        return [d, D.burndown.weeks[i]];
      }}),
      datasets: [
        {{
          label: "Rimanente (target − Done)",
          data: D.burndown.remaining_extended,
          borderColor: "#ef4444",
          backgroundColor: "rgba(239,68,68,0.12)",
          fill: true, tension: 0.25, pointRadius: 4
        }},
        {{
          label: "Ideale lineare",
          data: D.burndown.ideal_extended,
          borderColor: "#94a3b8",
          borderDash: [6, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0, pointRadius: 0
        }},
        {{
          label: "Stima completamento",
          data: D.burndown.forecast_projection,
          borderColor: "#0f766e",
          borderDash: [4, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0, pointRadius: 3, spanGaps: true
        }}
      ]
    }},
    options: baseOpts
  }});

  new Chart(document.getElementById("chart-stacked"), {{
    type: "bar",
    data: {{
      labels: axisLabels,
      datasets: COLS.map(function(col) {{
        return {{
          label: D.column_labels[col] || col,
          data: D.stacked[col],
          backgroundColor: D.colors[col],
          stack: "kanban"
        }};
      }})
    }},
    options: Object.assign({{}}, baseOpts, {{
      scales: {{
        x: {{ stacked: true, ticks: {{ maxRotation: 0, autoSkip: true }} }},
        y: {{ stacked: true, beginAtZero: true, ticks: {{ precision: 0 }} }}
      }},
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-wip"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: "WIP",
        data: D.wip,
        borderColor: "#1a56db",
        backgroundColor: "rgba(26,86,219,0.12)",
        fill: true, tension: 0.25, pointRadius: 4
      }}]
    }},
    options: baseOpts
  }});

  new Chart(document.getElementById("chart-velocity"), {{
    type: "bar",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: "Acronimi completati",
        data: D.velocity,
        backgroundColor: "#10b981"
      }}]
    }},
    options: baseOpts
  }});

  function renderEmailWeeklyBundle(bundle, canvasPrefix) {{
    if (!bundle || !bundle.available) {{
      return;
    }}
    const emailChartOpts = Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ position: "bottom" }} }},
      scales: {{
        x: {{
          stacked: true,
          title: {{ display: true, text: "Settimana ISO" }},
          ticks: {{ maxRotation: 45, autoSkip: true }}
        }},
        y: {{
          stacked: true,
          beginAtZero: true,
          ticks: {{ precision: 0 }},
          title: {{ display: true, text: "N. email" }}
        }}
      }}
    }});
    (bundle.charts || []).forEach(function(ch) {{
      const stackId = canvasPrefix + "-" + ch.index;
      const canvas = document.getElementById(canvasPrefix + "-" + ch.index);
      if (!canvas) {{
        return;
      }}
      new Chart(canvas, {{
        type: "bar",
        data: {{
          labels: bundle.labels,
          datasets: (ch.datasets || []).map(function(ds) {{
            return Object.assign({{}}, ds, {{ stack: stackId }});
          }})
        }},
        options: emailChartOpts
      }});
    }});
  }}

  if (D.email_weekly) {{
    renderEmailWeeklyBundle(D.email_weekly, "chart-email-weekly");
    renderEmailWeeklyBundle(D.email_weekly.filtered, "chart-email-weekly-excl");
  }}

  const activitySpanPlugin = {{
    id: "activitySpanLine",
    afterDatasetsDraw: function(chart) {{
      const span = chart.options.plugins && chart.options.plugins.activitySpan;
      if (!span || span.start_index == null || span.end_index == null) {{
        return;
      }}
      const xScale = chart.scales.x;
      const area = chart.chartArea;
      if (!xScale || !area) {{
        return;
      }}
      const x0 = xScale.getPixelForValue(span.start_index);
      const x1 = xScale.getPixelForValue(span.end_index);
      const y = area.top + (area.bottom - area.top) * 0.9;
      const ctx = chart.ctx;
      ctx.save();
      ctx.strokeStyle = (span && span.line_color) ? span.line_color : "#64748b";
      ctx.lineWidth = 4;
      ctx.beginPath();
      ctx.moveTo(x0, y);
      ctx.lineTo(x1, y);
      ctx.stroke();
      ctx.restore();
    }}
  }};
  if (typeof Chart !== "undefined" && Chart.register) {{
    Chart.register(activitySpanPlugin);
  }}

  function renderEmailMittentePerAcronimo(bundle) {{
    if (!bundle || !bundle.available) {{
      return;
    }}
    const settimanaOpts = Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ display: false }} }},
      scales: {{
        x: {{
          ticks: {{ maxRotation: 45, autoSkip: true }},
          title: {{ display: true, text: "Settimana ISO" }}
        }},
        y: {{
          beginAtZero: true,
          ticks: {{ precision: 0 }},
          title: {{ display: true, text: "N. email" }}
        }}
      }}
    }});
    (bundle.charts || []).forEach(function(ch, i) {{
      const canvas = document.getElementById("chart-email-mittente-" + i);
      if (!canvas) {{
        return;
      }}
      const weekLabels = ch.labels || bundle.labels || [];
      const chartOpts = Object.assign({{}}, settimanaOpts, {{
        plugins: Object.assign({{}}, settimanaOpts.plugins, {{
          activitySpan: ch.activity_span || null
        }})
      }});
      new Chart(canvas, {{
        type: "bar",
        data: {{
          labels: weekLabels,
          datasets: [{{
            label: "Email",
            data: ch.data || [],
            backgroundColor: "#1a56db"
          }}]
        }},
        options: chartOpts
      }});
    }});
  }}

  if (D.email_mittente_acronimo) {{
    renderEmailMittentePerAcronimo(D.email_mittente_acronimo);
  }}

  (function() {{
    const S = D.stima || {{}};
    const ratioChartOpts = Object.assign({{}}, baseOpts, {{
      scales: {{
        y: {{
          beginAtZero: true,
          title: {{ display: true, text: "Rapporto (1 = in linea)" }}
        }}
      }}
    }});
    function chartRapportoStima(canvasId, labels, values, barColors) {{
      new Chart(document.getElementById(canvasId), {{
        type: "bar",
        data: {{
          labels: labels,
          datasets: [
            {{
              label: "Lavorate / stimate",
              data: values,
              backgroundColor: barColors
            }},
            {{
              label: "Target 1,0",
              data: values.map(function() {{ return 1; }}),
              type: "line",
              borderColor: "#94a3b8",
              borderDash: [6, 4],
              pointRadius: 0,
              fill: false
            }}
          ]
        }},
        options: ratioChartOpts
      }});
    }}

    function impostaAltezzaGraficoAcronimi(wrapEl, n) {{
      if (wrapEl) {{
        wrapEl.style.height = Math.max(400, n * 30) + "px";
      }}
    }}
    function chartLavoratoAttesa(wrapEl, canvasId, block) {{
      const labels = block.labels || [];
      impostaAltezzaGraficoAcronimi(wrapEl, labels.length);
      const lav = (block.lavorato || []).map(function(v) {{
        return v === null || v === undefined ? 0 : v;
      }});
      const att = (block.attesa || []).map(function(v, i) {{
        if (block.lavorato[i] === null || block.lavorato[i] === undefined) {{
          return 0;
        }}
        return v === null || v === undefined ? 0 : v;
      }});
      new Chart(document.getElementById(canvasId), {{
        type: "bar",
        data: {{
          labels: labels,
          datasets: [
            {{
              label: "Rapporto lavorato (V)",
              data: lav,
              backgroundColor: "rgba(26,86,219,0.78)",
              stack: "vk"
            }},
            {{
              label: "Rapporto attesa (K)",
              data: att,
              backgroundColor: "rgba(245,158,11,0.85)",
              stack: "vk"
            }}
          ]
        }},
        options: Object.assign({{}}, baseOpts, {{
          indexAxis: "y",
          plugins: {{
            legend: {{ position: "top" }},
            tooltip: {{
              callbacks: {{
                label: function(ctx) {{
                  const pct = Math.round((ctx.raw || 0) * 1000) / 10;
                  return ctx.dataset.label + ": " + pct + "%";
                }},
                afterBody: function(items) {{
                  if (!items.length) {{
                    return "";
                  }}
                  const i = items[0].dataIndex;
                  const v = block.ore_lavorate[i];
                  const k = block.ore_attesa[i];
                  const vTxt = v === null || v === undefined ? "n/d" : v + " h";
                  const kTxt = k === null || k === undefined ? "n/d" : k + " h";
                  return "V = " + vTxt + ", K = " + kTxt;
                }}
              }}
            }}
          }},
          scales: {{
            x: {{
              stacked: true,
              min: 0,
              max: 1,
              title: {{ display: true, text: "Quota su V+K" }},
              ticks: {{
                callback: function(v) {{ return Math.round(v * 100) + "%"; }}
              }}
            }},
            y: {{
              stacked: true,
              ticks: {{ autoSkip: false, font: {{ size: 11 }} }}
            }}
          }}
        }})
      }});
    }}

    const ratioAll = S.ratio_all || {{ labels: [], values: [], done: [] }};
    const ratioAllWrap = document.getElementById("chart-stima-ratio-all-wrap");
    impostaAltezzaGraficoAcronimi(ratioAllWrap, ratioAll.labels.length);
    const ratioAllValues = (ratioAll.values || []).map(function(v) {{
      return v === null || v === undefined ? null : v;
    }});
    new Chart(document.getElementById("chart-stima-ratio-all"), {{
      type: "bar",
      data: {{
        labels: ratioAll.labels,
        datasets: [
          {{
            label: "Lavorate / stimate",
            data: ratioAllValues,
            backgroundColor: (ratioAll.done || []).map(function(d) {{
              return d
                ? "rgba(16,185,129,0.75)"
                : "rgba(100,116,139,0.55)";
            }})
          }},
          {{
            label: "Target 1,0",
            data: ratioAll.labels.map(function() {{ return 1; }}),
            type: "line",
            borderColor: "#94a3b8",
            borderDash: [6, 4],
            pointRadius: 0,
            fill: false
          }}
        ]
      }},
      options: Object.assign({{}}, baseOpts, {{
        indexAxis: "y",
        plugins: {{
          legend: {{ position: "top" }},
          tooltip: {{
            callbacks: {{
              label: function(ctx) {{
                if (ctx.datasetIndex !== 0) {{
                  return ctx.dataset.label;
                }}
                const v = ctx.raw;
                if (v === null || v === undefined || Number.isNaN(v)) {{
                  return "Rapporto non calcolabile (stima assente/zero o ore non disponibili)";
                }}
                return "Rapporto: " + v;
              }}
            }}
          }}
        }},
        scales: {{
          x: {{
            beginAtZero: true,
            title: {{ display: true, text: "Rapporto (1 = in linea)" }}
          }},
          y: {{
            ticks: {{
              autoSkip: false,
              font: {{ size: 11 }}
            }}
          }}
        }}
      }})
    }});

    const delta = S.delta_done || {{ labels: [], values: [] }};
    new Chart(document.getElementById("chart-stima-delta"), {{
      type: "bar",
      data: {{
        labels: delta.labels,
        datasets: [{{
          label: "Delta ore (stimate − lavorate)",
          data: delta.values,
          backgroundColor: delta.values.map(function(v) {{
            return v >= 0 ? "rgba(16,185,129,0.75)" : "rgba(239,68,68,0.75)";
          }})
        }}]
      }},
      options: Object.assign({{}}, baseOpts, {{
        indexAxis: "y",
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
          x: {{
            title: {{ display: true, text: "Ore" }},
            grid: {{ color: function(ctx) {{
              return ctx.tick.value === 0 ? "#64748b" : "#e2e8f0";
            }} }}
          }},
          y: {{ ticks: {{ autoSkip: false, font: {{ size: 10 }} }} }}
        }}
      }})
    }});

    const ratios = S.ratio_done || [];
    chartRapportoStima(
      "chart-stima-ratio",
      delta.labels,
      ratios,
      ratios.map(function() {{ return "rgba(26,86,219,0.65)"; }})
    );

    const scatterPts = S.scatter_gg_done || [];
    let maxGg = 1;
    scatterPts.forEach(function(p) {{
      maxGg = Math.max(maxGg, p.x, p.y);
    }});
    maxGg = Math.ceil(maxGg * 1.15 * 10) / 10;
    new Chart(document.getElementById("chart-stima-scatter-gg"), {{
      type: "scatter",
      data: {{
        datasets: [
          {{
            label: "Card Done",
            data: scatterPts.map(function(p) {{ return {{ x: p.x, y: p.y }}; }}),
            backgroundColor: "rgba(16,185,129,0.75)",
            pointRadius: 6
          }},
          {{
            label: "F = T (stima in giornate)",
            data: [{{ x: 0, y: 0 }}, {{ x: maxGg, y: maxGg }}],
            type: "line",
            borderColor: "#94a3b8",
            borderDash: [6, 4],
            pointRadius: 0,
            fill: false
          }}
        ]
      }},
      options: Object.assign({{}}, baseOpts, {{
        plugins: {{
          legend: {{ position: "top" }},
          tooltip: {{
            callbacks: {{
              label: function(ctx) {{
                if (ctx.datasetIndex !== 0 || !scatterPts[ctx.dataIndex]) {{
                  return ctx.dataset.label || "";
                }}
                const p = scatterPts[ctx.dataIndex];
                return p.label + " — F: " + p.x + " gg, T: " + p.y + " gg";
              }}
            }}
          }}
        }},
        scales: {{
          x: {{
            min: 0,
            max: maxGg,
            title: {{ display: true, text: "Giornate stimate (F)" }}
          }},
          y: {{
            min: 0,
            max: maxGg,
            title: {{ display: true, text: "Giorni lavorati (T)" }}
          }}
        }}
      }})
    }});

    const percentDone = S.percent_done || {{ labels: [], values: [] }};
    const percentWrap = document.getElementById("chart-stima-percent-done");
    if (percentWrap && percentWrap.parentElement) {{
      impostaAltezzaGraficoAcronimi(
        percentWrap.parentElement,
        Math.max(percentDone.labels.length, 4)
      );
    }}
  new Chart(document.getElementById("chart-stima-percent-done"), {{
      type: "bar",
      data: {{
        labels: percentDone.labels,
        datasets: [{{
          label: "% lavorato / stima (col. S)",
          data: percentDone.values,
          backgroundColor: (percentDone.values || []).map(function(v) {{
            if (v <= 75) {{ return "rgba(16,185,129,0.75)"; }}
            if (v <= 85) {{ return "rgba(245,158,11,0.85)"; }}
            if (v <= 100) {{ return "rgba(248,113,113,0.75)"; }}
            return "rgba(220,38,38,0.85)";
          }})
        }},
        {{
          label: "100% (stima esaurita)",
          data: (percentDone.labels || []).map(function() {{ return 100; }}),
          type: "line",
          borderColor: "#64748b",
          borderDash: [4, 4],
          pointRadius: 0,
          fill: false
        }}]
      }},
      options: Object.assign({{}}, baseOpts, {{
        indexAxis: "y",
        plugins: {{
          legend: {{ position: "top" }},
          tooltip: {{
            callbacks: {{
              label: function(ctx) {{
                if (ctx.datasetIndex !== 0) {{ return ctx.dataset.label; }}
                return ctx.raw + " %";
              }}
            }}
          }}
        }},
        scales: {{
          x: {{
            beginAtZero: true,
            title: {{ display: true, text: "Percentuale" }},
            ticks: {{
              callback: function(v) {{ return v + " %"; }}
            }}
          }},
          y: {{ ticks: {{ autoSkip: false, font: {{ size: 10 }} }} }}
        }}
      }})
    }});

    const buckets = S.buckets_done || {{ labels: [], values: [] }};
    const bucketColors = [
      "rgba(16,185,129,0.75)",
      "rgba(245,158,11,0.85)",
      "rgba(248,113,113,0.75)",
      "rgba(220,38,38,0.85)"
    ];
    new Chart(document.getElementById("chart-stima-buckets"), {{
      type: "bar",
      data: {{
        labels: buckets.labels,
        datasets: [{{
          label: "N. card Done",
          data: buckets.values,
          backgroundColor: bucketColors
        }}]
      }},
      options: Object.assign({{}}, baseOpts, {{
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
          y: {{
            beginAtZero: true,
            ticks: {{ precision: 0 }},
            title: {{ display: true, text: "Card" }}
          }}
        }}
      }})
    }});

    const team = S.team_totals_done;
    if (team) {{
      new Chart(document.getElementById("chart-stima-team-totals"), {{
        type: "bar",
        data: {{
          labels: ["Giornate (F / T)", "Ore (G / U)"],
          datasets: [
            {{
              label: "Stimate (F / G)",
              data: [team.sum_giornate_stimate, team.sum_ore_stimate],
              backgroundColor: "rgba(100,116,139,0.65)"
            }},
            {{
              label: "Lavorate (T / U)",
              data: [team.sum_giorni_lavorati, team.sum_ore_lavorate],
              backgroundColor: "rgba(26,86,219,0.72)"
            }}
          ]
        }},
        options: Object.assign({{}}, baseOpts, {{
          plugins: {{
            legend: {{ position: "top" }},
            tooltip: {{
              callbacks: {{
                afterTitle: function() {{
                  return "Su " + team.n_card + " card Done confrontabili";
                }}
              }}
            }}
          }},
          scales: {{
            y: {{
              beginAtZero: true,
              title: {{ display: true, text: "Totale" }}
            }}
          }}
        }})
      }});
    }}

    chartLavoratoAttesa(
      document.getElementById("chart-lavorato-attesa-done-wrap"),
      "chart-lavorato-attesa-done",
      S.lavorato_attesa_done || {{}}
    );
    chartLavoratoAttesa(
      document.getElementById("chart-lavorato-attesa-all-wrap"),
      "chart-lavorato-attesa-all",
      S.lavorato_attesa_all || {{}}
    );
  }})();
{js_colonne}
}})();
</script>
</body>
</html>"""

    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)


def genera_html_baseline_jboss(
    df,
    html_path,
    data_ultimo_snapshot=None,
    riepilogo_acronimi=None,
    riepilogo_stima=None,
    card=None,
):
    """Report HTML sintetico innalzamento baseline JBoss (sezioni richieste dal cliente)."""
    if df.empty:
        return

    dati = _dati_grafici_jkan(df)
    produzione_serie = serie_cumulativa_in_produzione_per_snapshot(df, card or [])
    dati["scrum"]["produzione"] = produzione_serie
    dati["produzione"] = {"cumulativa": produzione_serie}
    dati["burnup"]["produzione"] = produzione_serie
    done_senza_prod, in_prod_cfd = serie_cfd_done_senza_produzione_e_produzione(
        df, produzione_serie
    )
    dati["cfd"] = {
        "done_senza_produzione": done_senza_prod,
        "in_produzione": in_prod_cfd,
    }

    chart_json = json.dumps(dati, ensure_ascii=False)
    griglia_html = _html_griglia_colonne_kanban_baseline()
    js_colonne = _js_griglia_colonne_kanban_baseline()
    riquadri_html = _html_riquadri_acronimi_baseline(riepilogo_acronimi)
    indice_html = _html_indice_sezioni_baseline_jboss()

    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    ultima = (
        data_ultimo_snapshot.strftime("%d/%m/%Y")
        if data_ultimo_snapshot
        else df["data"].iloc[-1].strftime("%d/%m/%Y")
    )

    html = f"""<!DOCTYPE html>
<html lang="it">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Report attivita' di innalzamento baseline JBoss</title>
  <style>
    :root {{
      --bg: #f8fafc; --card: #fff; --text: #1e293b; --muted: #64748b;
      --accent: #1a56db; --border: #e2e8f0;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: system-ui, -apple-system, sans-serif;
      background: var(--bg); color: var(--text); line-height: 1.5;
    }}
    main {{ max-width: 1200px; margin: 0 auto; padding: 1.5rem 1rem 3rem; }}
    h1 {{ margin: 0 0 .25rem; font-size: 1.6rem; }}
    .sub {{ color: var(--muted); margin: 0 0 1rem; font-size: .92rem; }}
    section {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: 1rem 1.25rem; margin-bottom: 1.25rem;
      scroll-margin-top: .75rem;
    }}
    section h2 {{ margin: 0 0 .75rem; font-size: 1.1rem; }}
    .page-index {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: .75rem 1rem 1rem; margin: 0 0 1.25rem;
    }}
    .page-index-heading {{
      margin: 0 0 .5rem; font-size: .95rem; font-weight: 600;
    }}
    .page-index ul {{
      margin: 0; padding: 0; list-style: none;
      display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
      gap: .35rem .75rem;
    }}
    .page-index a {{
      color: var(--accent); text-decoration: none; font-size: .9rem;
    }}
    .page-index a:hover {{ text-decoration: underline; }}
    .kpis {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
      gap: .75rem; margin-bottom: .5rem;
    }}
    .kpi {{
      background: var(--card); border: 1px solid var(--border);
      border-radius: 8px; padding: .85rem 1rem;
    }}
    .kpi b {{ display: block; font-size: 1.35rem; color: var(--accent); }}
    .kpi span {{ font-size: .85rem; color: var(--muted); }}
    .kpi span small {{ display: block; margin-top: .35rem; font-size: .78rem; line-height: 1.35; }}
    .chart-wrap {{ position: relative; height: 340px; }}
    .chart-wrap-lg {{ position: relative; height: 400px; }}
    .chart-wrap-ratio-all {{ position: relative; width: 100%; min-height: 360px; }}
    .chart-grid-col-lg {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr));
      gap: 1rem;
    }}
    .chart-card {{
      border: 1px solid var(--border); border-radius: 6px; padding: .75rem;
      background: #fafbfc;
    }}
    .chart-card h3 {{ margin: 0 0 .5rem; font-size: .95rem; font-weight: 600; }}
    .chart-wrap-col-lg {{ position: relative; height: 320px; }}
    .chart-card-full {{ margin-top: 0; }}
  </style>
</head>
<body>
<main>
  <h1>Report attivita' di innalzamento baseline JBoss</h1>
{indice_html}
  <p class="sub">Generato il {now_str} · ultimo snapshot: {ultima}</p>

  <section id="acronimi-scope">
    <h2>Riepilogo acronimi</h2>
    <div class="kpis">
{riquadri_html}
    </div>
  </section>

  <section id="done-produzione">
    <h2>Acronimi Done e in Produzione</h2>
    <p class="sub">Andamento cumulativo Done e messa in produzione rispetto al tempo.</p>
    <div class="chart-wrap-lg"><canvas id="chart-done-produzione"></canvas></div>
  </section>

  <section id="cfd">
    <h2>Cumulative Flow Diagram (CFD)</h2>
    <p class="sub">Aree da colonne Kanban; <b>Acronimi Done</b> è scissa tra completati non ancora in produzione e <b>In Produzione</b>.</p>
    <div class="chart-wrap-lg"><canvas id="chart-cfd"></canvas></div>
  </section>

  <section id="columns-all">
    <h2>Evoluzione colonne Kanban</h2>
    <div class="chart-wrap-lg"><canvas id="chart-columns-all"></canvas></div>
  </section>

  <section id="columns-grid">
    <h2>Evoluzione per colonna Kanban</h2>
    <div class="chart-grid-col-lg">
{griglia_html}
    </div>
  </section>

  <section id="burnup">
    <h2>Burnup — Acronimi Done vs scope</h2>
    <p class="sub">Scope tracciato = Numero concordato.</p>
    <div class="chart-wrap"><canvas id="chart-burnup"></canvas></div>
  </section>

  <section id="wip">
    <h2>WIP — lavoro in corso</h2>
    <p class="sub">In progress + Waiting for fabric + Fab. Test in progress.</p>
    <div class="chart-wrap"><canvas id="chart-wip"></canvas></div>
  </section>
</main>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4/dist/chart.umd.min.js"></script>
<script>
(function() {{
  const D = {chart_json};
  const COLS = {json.dumps(KANBAN_SNAPSHOT_COLS, ensure_ascii=False)};
  const axisLabels = D.dates.map(function(d, i) {{ return [d, D.weeks[i]]; }});
  const baseOpts = {{
    responsive: true,
    maintainAspectRatio: false,
    plugins: {{ legend: {{ position: "top" }} }},
    scales: {{
      x: {{ ticks: {{ maxRotation: 0, autoSkip: true }} }},
      y: {{ beginAtZero: true, ticks: {{ precision: 0 }} }}
    }}
  }};
  const baseOptsCol = Object.assign({{}}, baseOpts, {{
    plugins: {{ legend: {{ position: "bottom" }} }}
  }});

  const serieInProduzione = (D.produzione && D.produzione.cumulativa)
    ? D.produzione.cumulativa
    : (D.scrum.produzione || []);
  const PROD_COLOR = {json.dumps(PRODUZIONE_CHART_COLOR)};
  const PROD_FILL = {json.dumps(PRODUZIONE_CHART_FILL)};
  const PROD_LABEL = {json.dumps(PRODUZIONE_CHART_LABEL, ensure_ascii=False)};

  function datasetInProduzioneLine(extra) {{
    return Object.assign({{
      label: PROD_LABEL,
      data: serieInProduzione,
      borderColor: PROD_COLOR,
      backgroundColor: "transparent",
      fill: false,
      tension: 0.25,
      pointRadius: 4,
      borderWidth: 2.5,
      order: 0
    }}, extra || {{}});
  }}

  function datasetInProduzioneArea(extra) {{
    return Object.assign({{
      label: PROD_LABEL,
      data: serieInProduzione,
      borderColor: PROD_COLOR,
      backgroundColor: PROD_FILL,
      fill: true,
      tension: 0.25,
      pointRadius: 4
    }}, extra || {{}});
  }}

  function colDataset(col, stackId) {{
    return {{
      label: D.column_labels[col] || col,
      data: D.stacked[col],
      borderColor: D.colors[col],
      backgroundColor: D.colors[col],
      stack: stackId,
      fill: true,
      tension: 0.25,
      pointRadius: 2
    }};
  }}

  function stackedCfdArea(label, data, color, stackId) {{
    return {{
      label: label,
      data: data,
      borderColor: color,
      backgroundColor: color,
      stack: stackId,
      fill: true,
      tension: 0.25,
      pointRadius: 2
    }};
  }}

  function legendeSoloPrimaSerie(datasets) {{
    return datasets.map(function(ds, index) {{
      return Object.assign({{}}, ds, {{ hidden: index !== 0 }});
    }});
  }}

  function buildCfdDatasets() {{
    const split = D.cfd || {{}};
    const out = [];
    COLS.forEach(function(col) {{
      if (col === "Acronimi done") {{
        out.push(stackedCfdArea(
          D.column_labels[col] || col,
          split.done_senza_produzione || D.stacked[col],
          D.colors[col],
          "cfd"
        ));
        out.push(stackedCfdArea(
          PROD_LABEL,
          split.in_produzione || [],
          PROD_COLOR,
          "cfd"
        ));
      }} else {{
        out.push(colDataset(col, "cfd"));
      }}
    }});
    return out;
  }}

  new Chart(document.getElementById("chart-cfd"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie(buildCfdDatasets())
    }},
    options: Object.assign({{}}, baseOpts, {{
      scales: {{
        x: {{ stacked: true, ticks: {{ maxRotation: 0, autoSkip: true }} }},
        y: {{ stacked: true, beginAtZero: true, ticks: {{ precision: 0 }} }}
      }},
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-columns-all"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie(COLS.map(function(col) {{
        return {{
          label: D.column_labels[col] || col,
          data: D.columns[col],
          borderColor: D.colors[col],
          backgroundColor: "transparent",
          fill: false,
          tension: 0.3,
          pointRadius: 3
        }};
      }}).concat([datasetInProduzioneLine({{ borderDash: [5, 3] }})]))
    }},
    options: Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-done-produzione"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie([
        {{
          label: "Acronimi Done",
          data: D.scrum.done,
          borderColor: "#10b981",
          backgroundColor: "rgba(16,185,129,0.12)",
          fill: true, tension: 0.25, pointRadius: 4
        }},
        datasetInProduzioneArea()
      ])
    }},
    options: Object.assign({{}}, baseOpts, {{
      plugins: {{ legend: {{ position: "bottom" }} }}
    }})
  }});

  new Chart(document.getElementById("chart-burnup"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: legendeSoloPrimaSerie([
        {{
          label: "Acronimi Done",
          data: D.burnup.done,
          borderColor: "#10b981",
          backgroundColor: "rgba(16,185,129,0.15)",
          fill: true, tension: 0.25, pointRadius: 4
        }},
        datasetInProduzioneArea(),
        {{
          label: "Scope tracciato",
          data: D.burnup.scope,
          borderColor: "#64748b",
          borderDash: [6, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0.25, pointRadius: 3
        }},
        {{
          label: "Target card ({SCOPE_TOTALE_CARD})",
          data: D.burnup.target,
          borderColor: "#cbd5e1",
          borderDash: [2, 4],
          backgroundColor: "transparent",
          fill: false, tension: 0, pointRadius: 0
        }}
      ])
    }},
    options: baseOpts
  }});

  new Chart(document.getElementById("chart-wip"), {{
    type: "line",
    data: {{
      labels: axisLabels,
      datasets: [{{
        label: "WIP",
        data: D.wip,
        borderColor: "#1a56db",
        backgroundColor: "rgba(26,86,219,0.12)",
        fill: true, tension: 0.25, pointRadius: 4
      }}]
    }},
    options: baseOpts
  }});

{js_colonne}
}})();
</script>
</body>
</html>"""

    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)


def elabora(input_csv):
    input_path = os.path.abspath(risolvi_percorso_input(input_csv))
    output_path = percorso_output_da_csv(input_path)
    html_path = percorso_html_da_xlsx(output_path)
    html_baseline_path = percorso_html_baseline_jboss_da_xlsx(output_path)

    if not os.path.exists(input_path):
        raise FileNotFoundError(f"File di input non trovato: {input_path}")

    rows = leggi_csv(input_path)
    sezioni, card = estrai_card_kanban(rows)

    if not card:
        raise ValueError(
            f"Nessuna card Kanban trovata nel file {input_path}"
        )

    data_snapshot = estrai_data_da_nome_file(input_path)
    conteggi, non_mappate = conteggio_per_colonna_kanban(card)
    df_storico = aggiorna_db_jkan(data_snapshot, conteggi)
    riepilogo_acronimi = riepilogo_acronimi_scope(card)
    riepilogo_stima, n_grafici_email, finestre_attivita, doc_export_path = scrivi_excel(
        card,
        output_path,
        df_storico=df_storico,
        riepilogo_acronimi=riepilogo_acronimi,
    )
    genera_html_jkan(
        df_storico,
        html_path,
        data_ultimo_snapshot=data_snapshot,
        riepilogo_acronimi=riepilogo_acronimi,
        riepilogo_stima=riepilogo_stima,
        finestre_attivita=finestre_attivita,
        card=card,
    )
    genera_html_baseline_jboss(
        df_storico,
        html_baseline_path,
        data_ultimo_snapshot=data_snapshot,
        riepilogo_acronimi=riepilogo_acronimi,
        riepilogo_stima=riepilogo_stima,
        card=card,
    )

    righe_output = len(espandi_card_con_tag(card))
    print(f"Sezioni kanban: {sezioni}")
    print(f"Card estratte: {len(card)}")
    print(f"Righe output: {righe_output}")
    print(f"Input: {input_path}")
    print(f"Output Excel: {output_path}")
    n_html_mittente = 0
    if riepilogo_acronimi is not None:
        dati_m = _dati_grafico_email_mittente_acronimo_html(
            riepilogo_acronimi,
            finestre_attivita=finestre_attivita,
        )
        n_html_mittente = len(dati_m.get("charts") or [])
    print(
        f"Grafici email per settimana/acronimo ({_etichetta_finestra_email_mittente()}): "
        f"Excel «{EMAIL_MITTENTI_SHEET}»={n_grafici_email}, HTML={n_html_mittente}."
    )
    print(f"Output HTML: {html_path}")
    print(f"Output HTML baseline JBoss: {html_baseline_path}")
    print(f"Output documento exportData: {doc_export_path}")
    print(f"Snapshot {data_snapshot.isoformat()}: {dict(conteggi)}")
    if non_mappate:
        print(f"Card con Status non mappato: {non_mappate}")
    print(f"Database: {DB_JKAN_CSV}")


def crea_parser():
    epilog = """\
Esempi:
  python elabora_JKAN.py
  python elabora_JKAN.py 2026-06-06-WIP.csv
  python elabora_JKAN.py /percorso/export-miro.csv

Parametri:
  input.csv   Export CSV MIRO (opzionale).
              Default: 2026-06-06-WIP.csv nella cartella dello script.

Output:
  <input>.xlsx, <input>.html, <input>.docx e <input>-Barison.docx (exportData per acronimo) — cartella del CSV.
  dbJKAN.csv   — storico snapshot (cartella dello script).
"""
    parser = argparse.ArgumentParser(
        description=(
            "Estrae le card da tutte le Kanban in un export MIRO "
            "e produce un file Excel con metriche temporali."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=epilog,
    )
    parser.add_argument(
        "input_csv",
        nargs="?",
        default="2026-06-06-WIP.csv",
        metavar="input.csv",
        help="export CSV MIRO (default: %(default)s)",
    )
    return parser


def main(argv=None):
    args = crea_parser().parse_args(argv)
    elabora(args.input_csv)


if __name__ == "__main__":
    main()
