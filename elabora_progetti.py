"""
elabora_progetti.py — Report settimanale risorse consulenza Red Hat Italy

Legge un file Excel di input (export da PSA/pianificazione) e produce un file
Excel di output multi-foglio con:
  - dati     : dati sorgente arricchiti con colonne derivate
  - RHProj   : una riga per Project Name (da tab dati); metadati in .prjDB.json
  - User     : giornate lavorate e pianificate per Risorsa / progetto / sotto-progetto
  - progetti : riepilogo contratti con giorni consuntivati vs. riscattati
  - Riepilogo Settimanale : pivot actual/estimated per attività e settimana
  - Dettaglio Ruoli       : pivot ruolo/milestone; celle settimana: actual se stima=consuntivo,
                            altrimenti estimated (giallo pastello se scostamento)
  - Tentative             : stati ≠ Scheduled/Commit più righe in aggregazioni miste K×L
  - Tabella di Export     : riepilogo giornate per codice interno (colonna A)
  - Tabella di Export 2   : riepilogo sintetico (righe fisse in colonna A; J/K da valorizzare)

Utilizzo:
    python elabora_progetti.py [cliente] [input] [output.xlsx]
    python elabora_progetti.py <input>
    python elabora_progetti.py --list-kl-combos [cliente] [input]
    python elabora_progetti.py -h

Parametri posizionali (tutti opzionali):
    cliente       Filtro sulla colonna "Cliente" (case-insensitive).
                  Default: Intesa. Per nessun filtro passare "" da shell, es.:
                  python elabora_progetti.py "" input.xlsx
    input         File di input (.xlsx, .xlsm, .xls o .csv), export PSA/pianificazione.
                  Default: input.xlsx nella cartella dello script.
    output.xlsx   File Excel di output generato.
                  Default: output_elaborato.xlsx nella cartella dello script.

    Se viene passato un solo argomento ed è un file .xlsx/.xlsm/.xls/.csv, viene
    interpretato come input; cliente resta Intesa e output il default.

Opzioni:
    --list-kl-combos   Elenca le coppie uniche colonna K×L del sorgente
                       (scheduling × commit/exclude) e termina senza Excel.

Configurazione (cartella dello script):
    script.config   Impostazioni generiche (sempre letto).
    cust.config     Configurazione cliente.
    .prjIgnore      Voci omesse solo in stampa tab progetti / Tabella di Export (e HTML):
                     - nome progetto PSA (Project: Project Name) → tab progetti;
                     - codice interno (colonna A, Tabella di Export) → tab Export/HTML.
                     I calcoli e il foglio dati usano solo record PSA conformi
                     (vedi validazione in caricamento → .RecordError / .RecordErrorAssignment).
    .Error          Dettaglio coerenza OPA/rif./progetto (righe Excel) e riepilogo combinazioni
                     distinte (non più in console).
    .prjDB.json     Per Project Name (cwd): Opportunity, End Date, days_redempted_*;
                     display=y (o assente) → riga RHProj; display=n → riga omessa.
"""

import argparse
import csv
import glob
import pandas as pd
import numpy as np
import os
import re
import sys
import logging
import subprocess
import traceback
import calendar
from datetime import datetime, timedelta, date
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
import json

logging.basicConfig(level=logging.INFO, format='%(message)s')
log = logging.getLogger(__name__)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
VENV_DIR = os.path.join(SCRIPT_DIR, 'venv')


def risolvi_percorso(nome_o_path):
    """Se il percorso è relativo, è relativo alla cartella che contiene questo script."""
    if os.path.isabs(nome_o_path):
        return nome_o_path
    return os.path.normpath(os.path.join(SCRIPT_DIR, nome_o_path))


def risolvi_config(nome_file):
    """Config/script aux: cartella script, poi script/venv/ (layout goAll)."""
    for base in (SCRIPT_DIR, VENV_DIR):
        path = os.path.join(base, nome_file)
        if os.path.isfile(path):
            return path
    return os.path.join(SCRIPT_DIR, nome_file)


def risolvi_percorso_input(nome_o_path):
    """Input: assoluto, poi cwd (es. venv/Data/...), poi cartella script."""
    if os.path.isabs(nome_o_path):
        return nome_o_path
    cwd_path = os.path.normpath(os.path.join(os.getcwd(), nome_o_path))
    if os.path.exists(cwd_path):
        return cwd_path
    return risolvi_percorso(nome_o_path)


def risolvi_percorso_output(nome_o_path):
    """Output: assoluto, altrimenti relativo alla cwd (es. venv/Data/)."""
    if os.path.isabs(nome_o_path):
        return nome_o_path
    return os.path.normpath(os.path.join(os.getcwd(), nome_o_path))

# --- FUNZIONI DI SUPPORTO ---

def carica_config(nome_file):
    """Legge un file .config chiave=valore e restituisce un dizionario.

    Ignora righe vuote e righe che iniziano con '#'.
    Usa UTF-8 per supportare caratteri accentati nei valori.

    Args:
        nome_file: percorso del file di configurazione.

    Returns:
        dict con le coppie chiave/valore; dizionario vuoto se il file non esiste.
    """
    config = {}
    if not os.path.exists(nome_file):
        return config
    with open(nome_file, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if line and "=" in line and not line.startswith('#'):
                key, value = line.split('=', 1)
                config[key.strip()] = value.strip()
    return config

# --- Config tab "Tabella di Export" (chiavi CodiceInterno* in cust.config) ---

RIGHE_TABELLA_EXPORT_2 = (
    'Giornate Residenti CELLI',
    'Giornate CNS',
    'Giornate Patching',
)

# Colonna I (gg/u acquistati), in ordine con RIGHE_TABELLA_EXPORT_2 (righe senza valore omesse).
GG_ACQUISTATI_TABELLA_EXPORT_2 = (280, 94, 77)

# Colonna A del foglio Export 2: Riferimento tabella 3 (match su COL_RIF_TABELLA_3 nel tab dati).
RIFERIMENTO_TABELLA_3_EXPORT_2 = (1, 5, 3)
# Riga «Giornate Patching»: colonne D/E/G/I (offset da _EXPORT2_COL, come Export 1 + col. A rif. tab. 3).
_EXPORT2_PATCHING_RIGA_IDX = 2
_EXPORT2_PATCHING_CAMPI = (
    (3, 'Fast Patching'),
    (4, 'Consulenza ed implementazione'),
    (6, 'Celli'),
    (8, 'Gruppo Residente Red Hat'),
)
# Righe Tabella di Export (1ª copia) → indice riga dati Export 2 (0=CELLI, 1=CNS): copia B–H in C–I.
_EXPORT2_COPIA_DA_EXPORT1 = ((17, 0), (18, 1))
_EXPORT1_COL_COPIA_INIZIO = 2   # B
_EXPORT1_COL_COPIA_FINE = 8     # H
_EXPORT2_COL_COPIA_INIZIO = 3   # C (allineato a B di Export 1)
EXPORT2_HDR_RIF_TAB3 = 'Riferimento Tabella 3'
# Colonne foglio Export 2 (+1 rispetto a Export 1 per la colonna Riferimento Tabella 3).
_EXPORT2_COL = 1
_EXPORT2_COL_GG_ACQUISTATI = 10
_EXPORT2_COL_GG_CONSUMATI = 11
_EXPORT2_LAST_COL = 15


def config_codice_interno_titolo(config):
    """Titolo riga 1 del foglio (ex Export1)."""
    return config.get('CodiceInternoTitolo') or config.get('Export1', '')


def config_codice_interno_intestazioni(config):
    """Intestazioni colonne A–M (ex Export2); colonna A = CODICE INTERNO."""
    return config.get('CodiceInternoIntestazioni') or config.get('Export2', '')


def iter_righe_codice_interno_config(config, start_idx=3, codici_ignorati=None):
    """Yield (chiave_config, codice_interno, vals) per ogni riga dati in cust.config.

    Le righe dati usano chiavi CodiceInterno3, CodiceInterno4, … (legacy: Export3, …).
    Il codice_interno è il primo campo (colonna A del foglio).
    Se codici_ignorati è valorizzato, salta le righe il cui codice interno vi compare
    (es. voci in .prjIgnore).
    """
    idx = start_idx
    while True:
        key = f'CodiceInterno{idx}'
        legacy = f'Export{idx}'
        if key in config:
            raw, used_key = config[key], key
        elif legacy in config:
            raw, used_key = config[legacy], legacy
        else:
            break
        vals = [p.strip() for p in raw.split(',')]
        codice = vals[0] if vals else ''
        if codici_ignorati and codice.strip() in codici_ignorati:
            idx += 1
            continue
        yield used_key, codice, vals
        idx += 1


def codici_interno_in_config(config):
    """Insieme dei codici interno (colonna A) definiti in cust.config."""
    return {codice.strip() for _, codice, _ in iter_righe_codice_interno_config(config) if codice.strip()}


def classifica_prj_ignore(progetti_ignorati, config, col_proj, df_dati_comp):
    """Classifica le voci .prjIgnore per tab progetti, Export e non riconosciute."""
    if not progetti_ignorati:
        return [], [], []
    codici_cfg = codici_interno_in_config(config)
    if df_dati_comp is not None and not df_dati_comp.empty:
        progetti_src = set(df_dati_comp[col_proj].astype(str).str.strip())
    else:
        progetti_src = set()
    per_progetti = sorted(n for n in progetti_ignorati if n in progetti_src)
    per_codice = sorted(n for n in progetti_ignorati if n in codici_cfg)
    non_riconosciuti = sorted(progetti_ignorati - set(per_progetti) - set(per_codice))
    return per_progetti, per_codice, non_riconosciuti


def elenco_righe_filtrate_prj_ignore(progetti_ignorati, config, col_proj, df_dati_comp):
    """Elenco (tab, voce, nota) delle righe omesse in stampa per .prjIgnore."""
    per_progetti, per_codice, non_riconosciuti = classifica_prj_ignore(
        progetti_ignorati, config, col_proj, df_dati_comp)
    righe = []
    for voce in per_progetti:
        righe.append(('progetti', voce, ''))
    for voce in per_codice:
        righe.append(('Tabella di Export', voce, ''))
    for voce in non_riconosciuti:
        righe.append(('', voce, 'nessuna corrispondenza nel sorgente/config'))
    return righe


def log_prj_ignore(progetti_ignorati, config, col_proj, df_dati_comp):
    """Logga l'effetto delle voci .prjIgnore sulla stampa tab progetti e codice interno."""
    if not progetti_ignorati:
        return
    per_progetti, per_codice, non_riconosciuti = classifica_prj_ignore(
        progetti_ignorati, config, col_proj, df_dati_comp)
    log.info("   .prjIgnore: %d voce/i", len(progetti_ignorati))
    if per_progetti:
        log.info("      tab progetti (nome PSA): %s", ', '.join(per_progetti))
    if per_codice:
        log.info("      tab codice interno (col. A): %s", ', '.join(per_codice))
    if non_riconosciuti:
        log.info("      (nessuna corrispondenza nel sorgente/config): %s",
                 ', '.join(non_riconosciuti))


def carica_prj_ignore(nome_file='.prjIgnore'):
    """Legge .prjIgnore: una voce per riga da omettere solo in stampa tabellare.

    Ogni riga può essere:
    - un nome progetto PSA (colonna Project: Project Name) → non stampato nel tab
      ``progetti`` (e tabella HTML Progetti); i calcoli restano su tutti i dati;
    - un codice interno (colonna A del tab ``Tabella di Export``, da cust.config)
      → la riga non compare nel tab Export né nella tabella HTML omonima; J/K restano
      calcolati su tutte le ore sorgente.

    Ignora righe vuote e righe che iniziano con '#'. Confronto dopo strip(),
    case-sensitive.

    Returns:
        set di stringhe da escludere dalla stampa.
    """
    path = risolvi_config(nome_file)
    if not os.path.exists(path):
        return set()
    progetti = set()
    with open(path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith('#'):
                progetti.add(line)
    return progetti


PRJ_DB_NOME_FILE = ".prjDB.json"


def percorso_prj_db():
    """Percorso .prjDB.json nella directory da cui è stato lanciato lo script (cwd)."""
    return os.path.join(os.getcwd(), PRJ_DB_NOME_FILE)


PRJ_DB_CAMPI = (
    ("opportunity", "Opportunity (col. C)"),
    ("end_date", "End Date (col. D)"),
    ("days_redempted_project_manager", "Days redempted — Project Manager (col. E)"),
    ("days_redempted_consulting", "Days redempted — Consulting (col. F)"),
)

PRJ_DB_CAMPI_NUMERICI = frozenset(
    {"days_redempted_project_manager", "days_redempted_consulting"}
)


def carica_prj_db(path=None):
    """Carica il database progetti RHProj (dict indicizzato per Project Name)."""
    if path is None:
        path = percorso_prj_db()
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError(f"{path}: atteso un oggetto JSON con chiavi Project Name.")
    return data


def salva_prj_db(db, path=None):
    """Salva .prjDB.json nella cwd di lancio, con indentazione leggibile."""
    if path is None:
        path = percorso_prj_db()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, indent=2)
        f.write("\n")
    log.info("Salvato %s", os.path.abspath(path))


def _prj_db_valore_presente(val):
    if val is None:
        return False
    if isinstance(val, str) and not val.strip():
        return False
    return True


_PRJ_DB_PAROLE_NUMERO = {
    "zero": 0,
    "uno": 1,
    "due": 2,
    "tre": 3,
    "quattro": 4,
    "cinque": 5,
    "sei": 6,
    "sette": 7,
    "otto": 8,
    "nove": 9,
    "dieci": 10,
}


def _parse_prj_db_numero(testo):
    """Converte input utente in float (cifre, virgola decimale o parole italiane base)."""
    t = testo.strip().lower()
    if t in _PRJ_DB_PAROLE_NUMERO:
        return float(_PRJ_DB_PAROLE_NUMERO[t])
    return float(t.replace(",", "."))


def rhproj_mostra_in_tabella(meta):
    """False se display è 'n' (case-insensitive); assente o altro valore → visibile."""
    if "display" not in meta:
        return True
    val = meta.get("display")
    if val is None:
        return True
    return str(val).strip().lower() != "n"


def prj_db_progetto_visibile(prj_db, project_name):
    """True se il Project Name non è nascosto (display=n) in .prjDB.json."""
    if not project_name:
        return True
    name = str(project_name).strip()
    if not prj_db or name not in prj_db:
        return True
    return rhproj_mostra_in_tabella(prj_db[name])


def progetto_completo_in_prj_db(db, project_name):
    """True se il Project Name ha in .prjDB tutti i campi richiesti."""
    if project_name not in db:
        return False
    entry = db[project_name]
    return all(_prj_db_valore_presente(entry.get(key)) for key, _ in PRJ_DB_CAMPI)


def completa_entry_prj_db(db, project_name):
    """Richiede su stdin i campi mancanti; ritorna True se il DB è stato aggiornato."""
    entry = db.setdefault(project_name, {})
    modified = False
    for key, label in PRJ_DB_CAMPI:
        if _prj_db_valore_presente(entry.get(key)):
            continue
        while True:
            print()
            log.info(
                "Manca in %s per progetto %r: %s",
                PRJ_DB_NOME_FILE,
                project_name,
                label,
            )
            log.info("Percorso file: %s", os.path.abspath(percorso_prj_db()))
            if key in PRJ_DB_CAMPI_NUMERICI:
                log.info(
                    "Inserire un numero di giorni (es. 120, 12,5; accettate anche parole "
                    "zero–dieci in italiano)."
                )
            try:
                risposta = input(f"{project_name} — {label}: ").strip()
            except EOFError:
                raise SystemExit(
                    f"Esecuzione interrotta: manca '{key}' per {project_name!r} in "
                    f"{PRJ_DB_NOME_FILE} (input non interattivo)."
                ) from None
            if not risposta:
                print()
                log.warning("Valore obbligatorio; riprovare.")
                continue
            if key in PRJ_DB_CAMPI_NUMERICI:
                try:
                    valore = _parse_prj_db_numero(risposta)
                except ValueError:
                    print()
                    log.warning(
                        "Valore numerico non valido per %s (ricevuto %r). Riprova.",
                        label,
                        risposta,
                    )
                    continue
                entry[key] = valore
            else:
                entry[key] = risposta
            break
        modified = True
        salva_prj_db(db)
    return modified


def escludi_progetti_ignorati(df, col_proj, progetti_ignorati):
    """Rimuove righe il cui progetto compare in progetti_ignorati."""
    if not progetti_ignorati or df is None or df.empty:
        return df
    mask = ~df[col_proj].astype(str).str.strip().isin(progetti_ignorati)
    return df.loc[mask].reset_index(drop=True)

def escludi_righe_progetti_ignorati(rows_progetti, progetti_ignorati):
    """Filtra la lista rows_progetti escludendo i progetti in progetti_ignorati."""
    if not progetti_ignorati:
        return rows_progetti
    return [r for r in rows_progetti if str(r.get('A', '')).strip() not in progetti_ignorati]

def escludi_pivot_progetti_ignorati(pivot, col_proj, progetti_ignorati):
    """Rimuove righe pivot il cui progetto compare in progetti_ignorati."""
    if not progetti_ignorati or pivot is None or pivot.empty:
        return pivot
    if col_proj not in pivot.columns:
        return pivot
    mask = ~pivot[col_proj].astype(str).str.strip().isin(progetti_ignorati)
    return pivot.loc[mask].reset_index(drop=True)

def indicizza_contratti(config):
    """Costruisce un indice inverso {nome_contratto -> suffisso} dalla config.

    Le chiavi ContractName1, ContractName2, … vengono mappate ai rispettivi
    suffissi numerici in modo da recuperare velocemente Opportunity, EndDate e
    DaysRedempted per ogni contratto senza scorrere tutta la config ogni volta.

    Args:
        config: dizionario restituito da carica_config.

    Returns:
        dict {contract_name_string: suffix_string}
    """
    contratti = {}
    for key, value in config.items():
        if key.startswith("ContractName"):
            suffix = key.replace("ContractName", "")
            contratti[value.strip()] = suffix
    return contratti

def trova_valore_config(contract_name, contratti_idx, config, prefisso):
    """Recupera un valore di config per un contratto dato il suo nome.

    Esempio: trova_valore_config("ISP_GPSteam25...", idx, cfg, "Opportunity")
    restituisce il valore di Opportunity1 se ContractName1=="ISP_GPSteam25...".

    Args:
        contract_name:  nome del contratto (valore colonna A del sorgente).
        contratti_idx:  indice restituito da indicizza_contratti.
        config:         dizionario della configurazione.
        prefisso:       prefisso della chiave da cercare (es. "Opportunity").

    Returns:
        Stringa con il valore trovato, oppure stringa vuota se non presente.
    """
    suffix = contratti_idx.get(str(contract_name).strip())
    if suffix is None:
        return ""
    return config.get(f"{prefisso}{suffix}", "")

def estrai_settimana(testo):
    """Estrae il numero di settimana da una stringa nel formato *W<nn>*.

    Usata per ricavare la settimana ISO dal campo periodo (es. "CY2025-W14").

    Args:
        testo: stringa o NaN.

    Returns:
        int con il numero di settimana, o None se non trovato/NaN.
    """
    if pd.isna(testo):
        return None
    match = re.search(r'W(\d+)', str(testo), re.IGNORECASE)
    return int(match.group(1)) if match else None

def get_date_range(year, start_week, end_week):
    """Calcola la data di inizio e fine di un intervallo di settimane ISO.

    Usa il 4 gennaio come ancora ISO per trovare il lunedì della prima settimana
    (conforme alla norma ISO 8601).

    Args:
        year:       anno di riferimento.
        start_week: prima settimana ISO dell'intervallo.
        end_week:   ultima settimana ISO dell'intervallo.

    Returns:
        Tuple (data_inizio, data_fine) in formato "dd/mm/yyyy"; ("N/A", "N/A")
        in caso di errore.
    """
    try:
        d = datetime(year, 1, 4)
        start_date = d + timedelta(weeks=(start_week - 1), days=-d.weekday())
        end_date = d + timedelta(weeks=(end_week - 1), days=-d.weekday() + 6)
        return start_date.strftime("%d/%m/%Y"), end_date.strftime("%d/%m/%Y")
    except Exception:
        return "N/A", "N/A"

def calcola_date_settimana(week_str):
    """Restituisce l'intervallo di date (lun-dom) per una settimana ISO.

    Args:
        week_str: stringa nel formato "YYYY-Www" (es. "2025-W14").

    Returns:
        Stringa "dd/mm - dd/mm" con inizio e fine settimana, o None se il
        formato non è riconosciuto.
    """
    match = re.search(r'(\d{4})-W(\d+)', week_str, re.IGNORECASE)
    if not match:
        return None
    year, week = int(match.group(1)), int(match.group(2))
    try:
        lunedi = datetime.fromisocalendar(year, week, 1)
        domenica = datetime.fromisocalendar(year, week, 7)
        return f"{lunedi.strftime('%d/%m')} - {domenica.strftime('%d/%m')}"
    except Exception:
        return None

COL_RIF_TABELLA_1 = "Riferimento tabella 1"
COL_RIF_TABELLA_2 = "Riferimento tabella 2"
COL_RIF_TABELLA_3 = "Riferimento tabella 3"
COL_RIF_TABELLA_4 = "Riferimento tabella 4"

COLONNE_ASSEGNAZIONE_DERIVATE = [
    "Nome risorsa", "RifInterno PSA", "Cliente", "Sotto progetto",
    COL_RIF_TABELLA_1, COL_RIF_TABELLA_2, COL_RIF_TABELLA_3,
    COL_RIF_TABELLA_4, "Commento",
]

# Separatori ref-key nel 5° segmento assegnazione: @ (attuale) o & (legacy).
_RIF_TAB_SEP_RE = re.compile(r'\s*[@&]\s*')
_REF_KEY_TOKEN_RE = re.compile(r'^\d+(?:\.\d+)?$')
FILLS_GRIGIO_ASSEGNAZIONE = PatternFill(fill_type='solid', fgColor='D9D9D9')
FILLS_GIALLO_REF_KEY_DATI = PatternFill(fill_type='solid', fgColor='FFFDE7')
FILLS_GRIGIO_PRJ_IGNORE = FILLS_GRIGIO_ASSEGNAZIONE


def assegnazione_conforme(val):
    """Alias di ``assignment_name_conforme`` (6 campi ``|`` nell'Assignment Name)."""
    return assignment_name_conforme(val)


def _segmenti_assegnazione(val):
    if pd.isna(val):
        return []
    s = str(val).strip()
    if not s:
        return []
    return [p.strip() for p in s.split('|')]


def _quinto_segmento_ref_key(val):
    parti = _segmenti_assegnazione(val)
    if len(parti) >= 5:
        return parti[4]
    return ''


def allocazione_struttura_standard(val):
    """True se Assignment Name ha esattamente 6 campi ``|`` (i singoli campi possono essere vuoti)."""
    return len(_segmenti_assegnazione(val)) == PSA_N_SEGMENTI_ASSIGNMENT


def ref_key_segmento_formato_standard(ref_field):
    """True solo se ref-key è esattamente ``A@B@C@D`` o ``A&B&C&D`` (quattro codici numerici)."""
    if pd.isna(ref_field):
        return False
    s = str(ref_field).strip()
    if not s:
        return False
    if '@' in s and '&' in s:
        return False
    if '@' not in s and '&' not in s:
        return False
    sep = '@' if '@' in s else '&'
    parts = [p.strip() for p in s.split(sep) if p.strip()]
    if len(parts) != 4:
        return False
    return all(_REF_KEY_TOKEN_RE.match(p) for p in parts)


def _to_int_riferimento_tabella(s):
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return s


def parse_segmenti_riferimento_tabella(ref_field):
    """Estrae fino a quattro codici numerici dal 5° segmento dell'assegnazione.

    Formati supportati: ``6``, ``6@4``, ``6@4@9``, ``6@4@9@3`` (accetta anche ``&``).
    I primi tre valori alimentano tab. 1–3; il quarto (tab. 4) serve solo al foglio
    «Tabella di Export 2».
    """
    if pd.isna(ref_field):
        return '', '', '', ''
    s = str(ref_field).strip()
    if not s:
        return '', '', '', ''
    parts = [p.strip() for p in _RIF_TAB_SEP_RE.split(s) if p.strip()]
    rif1 = _to_int_riferimento_tabella(parts[0]) if len(parts) >= 1 else ''
    rif2 = _to_int_riferimento_tabella(parts[1]) if len(parts) >= 2 else ''
    rif3 = _to_int_riferimento_tabella(parts[2]) if len(parts) >= 3 else ''
    rif4 = _to_int_riferimento_tabella(parts[3]) if len(parts) >= 4 else ''
    return rif1, rif2, rif3, rif4


def splitta_assegnazione(val):
    """Divide il campo assegnazione (colonna C del sorgente) in colonne derivate.

    Il formato atteso è: "Nome|RifInterno PSA|Cliente|Sottoprogetto|ref-key|Commento"
    Il Commento può mancare (5 segmenti). Il ref-key può contenere uno o più valori numerici
    separati da ``@`` (es. ``6@4``, ``6@4@9``, ``6@4@1@3``): tab. 1–3 come prima; tab. 4
    solo per «Tabella di Export 2».

    Args:
        val: stringa grezza della cella, o NaN.

    Returns:
        Lista di esattamente 9 elementi (stesso ordine di ``COLONNE_ASSEGNAZIONE_DERIVATE``).
    """
    parti = [p.strip() for p in str(val).split('|')] if pd.notna(val) else []
    while len(parti) < 6:
        parti.append("")
    parti = parti[:6]

    rif1, rif2, rif3, rif4 = parse_segmenti_riferimento_tabella(parti[4])

    return [parti[0], parti[1], parti[2], parti[3], rif1, rif2, rif3, rif4, parti[5]]


def rif_impatta_somme_codice_interno(val):
    """True se 'Riferimento tabella 1' contribuisce alle somme del tab Codice interno.

    Righe con riferimento vuoto, mancante o pari a zero restano nel flusso
    normale (pivot, progetti, riepilogo) ma non entrano nelle somme J/K.
    """
    if pd.isna(val):
        return False
    s = str(val).strip()
    if not s:
        return False
    try:
        return float(s.replace(',', '.')) != 0.0
    except (ValueError, TypeError):
        return True


def df_per_somme_codice_interno(df_per_calc, col_rif=COL_RIF_TABELLA_1):
    """Sottoinsieme di df_per_calc usato per le somme del tab 'Tabella di Export'."""
    mask = df_per_calc[col_rif].apply(rif_impatta_somme_codice_interno)
    return df_per_calc.loc[mask]


def norm_ref_key(k):
    """Normalizza codice riferimento per lookup (1, '1' e 1.0 equivalenze)."""
    if k is None or (isinstance(k, float) and pd.isna(k)):
        return ''
    s = str(k).strip()
    if not s:
        return ''
    try:
        f = float(s.replace(',', '.'))
        if f == int(f):
            return str(int(f))
    except (ValueError, TypeError):
        pass
    return s


def _norm_valore_foglio_dati(val):
    if pd.isna(val):
        return ''
    return str(val).strip()


def carica_tabella_rif_tab1_opa_progetto(config):
    """Tabella di riferimento da ``RifTab1OpaProgettoN`` in cust.config (OPA|rif1|Progetto)."""
    if not config:
        return []
    righe = []
    for key in sorted(config.keys()):
        if not key.startswith('RifTab1OpaProgetto'):
            continue
        suffix = key[len('RifTab1OpaProgetto'):]
        if not suffix.isdigit():
            continue
        val = (config.get(key) or '').strip()
        if not val:
            continue
        parti = val.split('|', 2)
        if len(parti) != 3:
            log.warning("   %s: formato non valido (atteso OPA|rif1|Progetto)", key)
            continue
        righe.append({
            'opa': parti[0].strip(),
            'rif1': norm_ref_key(parti[1].strip()),
            'progetto': parti[2].strip(),
        })
    return righe


def _righe_excel_dati_tripla(df_dati, col_proj, rif1, opa=None, progetto=None):
    col_b = df_dati.columns[1]
    col_rif = COL_RIF_TABELLA_1
    out = []
    for idx, row in df_dati.iterrows():
        r1 = norm_ref_key(row[col_rif])
        if r1 != rif1:
            continue
        o = _norm_valore_foglio_dati(row[col_b])
        p = _norm_valore_foglio_dati(row[col_proj])
        if opa is not None and o != opa:
            continue
        if progetto is not None and p != progetto:
            continue
        out.append(int(idx) + 2)
    return sorted(out)


def calcola_verifica_coerenza_opa_rif_progetto(
    df_dati,
    col_proj,
    tabella_effettiva,
    tabella_riferimento=None,
):
    """Verifica OPA / rif. tabella 1 / Progetto sul tab dati.

    Usa le combinazioni distinte effettive (tabella riepilogo) e, se presente, la tabella
    di riferimento da cust.config. Segnala più combinazioni per lo stesso rif. tabella 1
    e triple non allineate al riferimento.
    """
    vuoto = {
        'n_codici_distinti': 0,
        'n_codici_con_discrepanza': 0,
        'righe': [],
    }
    if df_dati is None or df_dati.empty:
        return vuoto

    col_rif = COL_RIF_TABELLA_1
    candidati = df_dati[df_dati[col_rif].map(norm_ref_key).astype(bool)]
    if candidati.empty:
        return vuoto

    if tabella_effettiva is None:
        tabella_effettiva = tabella_riepilogo_opa_rif_progetto(df_dati, col_proj)

    atteso_per_rif = {}
    if tabella_riferimento:
        for row in tabella_riferimento:
            atteso_per_rif[row['rif1']] = row

    by_rif = {}
    for row in tabella_effettiva:
        by_rif.setdefault(row['rif1'], []).append(row)

    righe_report = []
    codici_disc = set()
    viste_chiavi = set()

    def _aggiungi_riga(motivo, rif1, opa, progetto, opa_atteso='', progetto_atteso=''):
        chiave = (rif1, opa, progetto, motivo)
        if chiave in viste_chiavi:
            return
        viste_chiavi.add(chiave)
        codici_disc.add(rif1)
        n_gruppo = len(_righe_excel_dati_tripla(df_dati, col_proj, rif1))
        excel_rows = _righe_excel_dati_tripla(df_dati, col_proj, rif1, opa, progetto)
        righe_report.append({
            'rif1': rif1,
            'opa': opa,
            'progetto': progetto,
            'opa_atteso': opa_atteso,
            'progetto_atteso': progetto_atteso,
            'motivo': motivo,
            'n_righe_gruppo': n_gruppo,
            'righe_excel': ', '.join(str(r) for r in excel_rows),
        })

    for rif1, entries in sorted(by_rif.items(), key=lambda x: str(x[0])):
        if len(entries) > 1:
            for e in entries:
                exp = atteso_per_rif.get(rif1, {})
                _aggiungi_riga(
                    'più combinazioni OPA/progetto per stesso rif. tabella 1',
                    rif1,
                    e['opa'],
                    e['progetto'],
                    exp.get('opa', ''),
                    exp.get('progetto', ''),
                )

    if atteso_per_rif:
        for row in tabella_effettiva:
            rif1 = row['rif1']
            exp = atteso_per_rif.get(rif1)
            if not exp:
                _aggiungi_riga(
                    'rif. tabella 1 assente in tabella di riferimento',
                    rif1,
                    row['opa'],
                    row['progetto'],
                )
                continue
            if row['opa'] != exp['opa'] or row['progetto'] != exp['progetto']:
                _aggiungi_riga(
                    'OPA/progetto diversi dal riferimento',
                    rif1,
                    row['opa'],
                    row['progetto'],
                    exp['opa'],
                    exp['progetto'],
                )

    return {
        'n_codici_distinti': int(candidati[col_rif].map(norm_ref_key).nunique()),
        'n_codici_con_discrepanza': len(codici_disc),
        'righe': righe_report,
    }


def verifica_coerenza_ab_per_riferimento_tabella_1(
    df_dati,
    col_proj,
    tabella_effettiva=None,
    tabella_riferimento=None,
    error_path=None,
):
    """Controlla coerenza OPA / rif. tabella 1 / Progetto (tab riepilogo + cust.config)."""
    report = calcola_verifica_coerenza_opa_rif_progetto(
        df_dati, col_proj, tabella_effettiva, tabella_riferimento,
    )
    n_discrepanze = report['n_codici_con_discrepanza']
    n_codici = report['n_codici_distinti']

    dettaglio_file = []
    for block in _iter_blocchi_log_coerenza_opa_rif(report):
        rif1, n_gruppo, dettagli = block
        dettaglio_file.append(
            f"Discrepanza OPA/progetto per Rif. tabella 1={rif1!r} "
            f"({n_gruppo} righe nel tab dati):"
        )
        for det in dettagli:
            dettaglio_file.append(
                f"  OPA={det['opa']!r}  Progetto={det['progetto']!r}  [{det['motivo']}] "
                f"atteso OPA={det['opa_atteso']!r} Progetto={det['progetto_atteso']!r} "
                f"→ righe Excel: {det['righe_excel']}"
            )

    if dettaglio_file:
        _append_file_error(error_path, [
            '## Coerenza OPA / Rif. tabella 1 / Progetto',
            '',
            *_intervalla_righe_file_error(dettaglio_file),
            '',
        ])

    if n_discrepanze:
        log.warning(
            "Verifica OPA/rif. tabella 1/progetto: %d codici con discrepanze su %d distinti "
            "(dettaglio righe Excel in %s).",
            n_discrepanze,
            n_codici,
            FILE_ERROR,
        )
    elif n_codici:
        log.info(
            "Verifica OPA/rif. tabella 1/progetto: nessuna discrepanza (%d codici distinti).",
            n_codici,
        )
    return report


def tabella_riepilogo_opa_rif_progetto(df_dati, col_proj):
    """Combinazioni distinte OPA (col. B), Rif. tabella 1 e nome progetto (col. A)."""
    if df_dati is None or df_dati.empty:
        return []
    col_b = df_dati.columns[1]
    col_rif = COL_RIF_TABELLA_1
    viste = []
    visti = set()
    for _, row in df_dati.iterrows():
        opa = _norm_valore_foglio_dati(row[col_b])
        progetto = _norm_valore_foglio_dati(row[col_proj])
        rif1 = norm_ref_key(row[col_rif])
        chiave = (opa, rif1, progetto)
        if chiave in visti:
            continue
        visti.add(chiave)
        viste.append({'opa': opa, 'rif1': rif1, 'progetto': progetto})
    viste.sort(key=lambda r: (str(r['rif1']), r['opa'], r['progetto']))
    return viste


def scrivi_riepilogo_opa_rif_progetto_su_error(error_path, righe):
    """Scrive il riepilogo combinazioni distinte in ``.Error`` (non in console)."""
    lines = [
        '## Riepilogo OPA / Rif. tabella 1 / Progetto (combinazioni distinte)',
        '',
    ]
    if not righe:
        lines.append('(nessuna riga)')
    else:
        righe_log = [
            f"  OPA={row['opa']!r}  Rif. tabella 1={row['rif1']!r}  "
            f"Progetto={row['progetto']!r}"
            for row in righe
        ]
        lines.extend(_intervalla_righe_file_error(righe_log))
    lines.append('')
    _append_file_error(error_path, lines)
    log.info(
        "   Riepilogo OPA / Rif. tabella 1 / Progetto: %d combinazioni → %s",
        len(righe),
        FILE_ERROR,
    )


def _iter_blocchi_log_coerenza_opa_rif(report):
    """Raggruppa le righe flatten del report per rif1 (solo gruppi con discrepanza)."""
    by_rif = {}
    for row in report.get('righe', []):
        rif1 = row['rif1']
        if rif1 not in by_rif:
            by_rif[rif1] = {'n_righe_gruppo': row['n_righe_gruppo'], 'dettagli': []}
        by_rif[rif1]['dettagli'].append({
            'opa': row.get('opa', ''),
            'progetto': row.get('progetto', ''),
            'opa_atteso': row.get('opa_atteso', ''),
            'progetto_atteso': row.get('progetto_atteso', ''),
            'motivo': row.get('motivo', ''),
            'righe_excel': row.get('righe_excel', ''),
        })
    for rif1 in sorted(by_rif.keys(), key=str):
        entry = by_rif[rif1]
        yield rif1, entry['n_righe_gruppo'], entry['dettagli']


def somme_giornate_dict(df, group_col, col_actual):
    """Somma ore per group_col convertite in gg, chiavi riferimento normalizzate."""
    if df is None or df.empty:
        return {}
    raw = (df.groupby(group_col)[col_actual].sum() / 8.0).to_dict()
    out = {}
    for k, v in raw.items():
        nk = norm_ref_key(k)
        if nk:
            out[nk] = out.get(nk, 0.0) + float(v)
    return out


def ref_key_riga_codice_interno(vals):
    """Codice riferimento (colonna N) da una riga CodiceInternoN in cust.config.

    Formato atteso: 14 campi — A–M (campi 1–13, M vuoto) + codice in colonna N
    (campo 14, indice 13). Accetta legacy con codice in colonna M (indice 12).
    """
    if not vals:
        return ''
    if len(vals) > 13:
        s = str(vals[13]).strip()
        if s and s != '-':
            return norm_ref_key(s)
    if len(vals) > 12:
        s = str(vals[12]).strip()
        if s and s != '-':
            return norm_ref_key(s)
    last = str(vals[-1]).strip()
    return norm_ref_key(last) if last and last != '-' else ''


def lookup_somma_ref(somme, ref_key):
    """Lookup in somme_giornate_dict con chiave normalizzata."""
    if not ref_key:
        return 0.0
    return float(somme.get(norm_ref_key(ref_key), 0.0))


def diagnostica_codice_interno_config(config):
    """Riepilogo righe CodiceInternoN per log e foglio VERIFICA."""
    righe = []
    for used_key, codice, vals in iter_righe_codice_interno_config(config):
        ref = ref_key_riga_codice_interno(vals)
        righe.append({
            'chiave': used_key,
            'codice_interno': codice,
            'campi': len(vals),
            'ref_key': ref,
            'gg_acq': vals[8] if len(vals) > 8 else '',
        })
        if vals and codice != '-' and not ref:
            log.warning(
                "%s (%s): ref_key VUOTO (%d campi in config) — colonna J resterà 0. "
                "Il codice riferimento deve essere in colonna N (campo 14). Riga config: %s",
                used_key, codice, len(vals), ','.join(vals)[:80],
            )
    return righe


MILESTONE_NON_BILLABLE_LABOR = "Non-Billable Labor"


def is_milestone_non_billable_labor(val):
    """True se la milestone è Non-Billable Labor (confronto case-insensitive)."""
    if pd.isna(val):
        return False
    return str(val).strip().lower() == MILESTONE_NON_BILLABLE_LABOR.lower()


def df_per_detrazione_giornate(df, col_role_name):
    """Righe che consumano giornate riscattate/disponibili (esclude Non-Billable Labor)."""
    mask = ~df[col_role_name].apply(is_milestone_non_billable_labor)
    return df.loc[mask]


_RESULT_PSA_OUTPUT_PLAIN_RE = re.compile(r'-Result-PSA\.xlsx$', re.IGNORECASE)
_RESULT_PSA_OUTPUT_STAMP_RE = re.compile(
    r'-Result-PSA-\d{2}-\d{2}-\d{2}\.xlsx$', re.IGNORECASE,
)


def percorso_output_result_psa_timestamp(file_output, quando=None):
    """Da ``…-Result-PSA.xlsx`` produce ``…-Result-PSA-HH-MM-SS.xlsx`` (unico output)."""
    quando = quando or datetime.now()
    if _RESULT_PSA_OUTPUT_STAMP_RE.search(file_output):
        return file_output
    if not _RESULT_PSA_OUTPUT_PLAIN_RE.search(file_output):
        return file_output
    root, _ = os.path.splitext(file_output)
    return f"{root}-{quando.strftime('%H-%M-%S')}.xlsx"


def _risolvi_output_finale_psa(file_output):
    """Output Result-PSA solo con suffisso orario (``…-Result-PSA-HH-MM-SS.xlsx``)."""
    plain = file_output
    finale = percorso_output_result_psa_timestamp(file_output)
    if finale != plain:
        log.info("Output report (solo con timestamp): %s", finale)
    return finale


def rimuovi_result_psa_senza_timestamp_in_cartella(file_output_salvato):
    """Elimina ``*-Result-PSA.xlsx`` (senza HH-MM-SS) nella cartella dell'output."""
    out_dir = os.path.dirname(os.path.abspath(file_output_salvato))
    if not out_dir or not os.path.isdir(out_dir):
        return
    salvato = os.path.abspath(file_output_salvato)
    for nome in os.listdir(out_dir):
        if not _RESULT_PSA_OUTPUT_PLAIN_RE.search(nome):
            continue
        path = os.path.abspath(os.path.join(out_dir, nome))
        if path == salvato:
            continue
        if not os.path.isfile(path):
            continue
        try:
            os.remove(path)
            log.info("Rimosso output senza timestamp: %s", path)
        except OSError as exc:
            log.warning("Impossibile rimuovere %s: %s", path, exc)


# --- CARICAMENTO E PREPARAZIONE DATI ---

PSA_SEPARATORE_RECORD = ';'
PSA_IDX_ASSIGNMENT_NAME = 2
FILE_RECORD_ERROR = '.RecordError'
FILE_RECORD_ERROR_ASSIGNMENT = '.RecordErrorAssignment'
FILE_ERROR = '.Error'
# Cache intestazione letta da un export DvP (sopravvive alla rimozione del file DvP).
FILE_INTESTAZIONE_PSA_CACHE = '.psaIntestazioneRiferimento'
PSA_N_SEGMENTI_ASSIGNMENT = 6


def _norm_intestazione_psa(h):
    return str(h).strip().casefold()


def _n_colonne_psa(intestazione_attesa):
    return len(intestazione_attesa)


def intestazione_psa_conforme(intestazioni, intestazione_attesa):
    """True se ``intestazioni`` coincide con l'intestazione di riferimento (es. file DvP)."""
    if len(intestazioni) != len(intestazione_attesa):
        return False
    lette = [_norm_intestazione_psa(h) for h in intestazioni]
    attese = [_norm_intestazione_psa(h) for h in intestazione_attesa]
    return attese == lette


def _trova_file_dvp_in_cartella(directory):
    """Percorso di un file ``DvP*`` nella cartella, o ``None`` se assente."""
    candidati = []
    for pattern in (
        'DvP*.xlsx', 'DvP*.xlsm', 'DvP*.xls', 'DvP*.csv',
        'DvPFilter*.xlsx', 'DvPFilter*.xlsm', 'DvPFilter*.xls', 'DvPFilter*.csv',
    ):
        candidati.extend(glob.glob(os.path.join(directory, pattern)))
    candidati = sorted({os.path.abspath(p) for p in candidati if os.path.isfile(p)})
    return candidati[-1] if candidati else None


def _salva_intestazione_psa_cache(directory, intestazione):
    path = os.path.join(directory, FILE_INTESTAZIONE_PSA_CACHE)
    with open(path, 'w', encoding='utf-8', newline='') as fh:
        csv.writer(fh, delimiter=PSA_SEPARATORE_RECORD).writerow(list(intestazione))


def _carica_intestazione_psa_cache(directory):
    path = os.path.join(directory, FILE_INTESTAZIONE_PSA_CACHE)
    if not os.path.isfile(path):
        return None
    with open(path, encoding='utf-8', newline='') as fh:
        row = next(csv.reader(fh, delimiter=PSA_SEPARATORE_RECORD), None)
    if not row:
        return None
    return tuple(row)


def _leggi_intestazione_file_psa(path):
    """Prima riga / intestazione colonne del file PSA (Excel o CSV)."""
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        for enc in ('utf-8-sig', 'utf-8', 'latin-1'):
            try:
                with open(path, encoding=enc, newline='') as fh:
                    first = fh.readline()
                if first:
                    return next(
                        csv.reader([first.rstrip('\r\n')], delimiter=PSA_SEPARATORE_RECORD),
                        [],
                    )
            except OSError:
                continue
        raise ValueError(f"Impossibile leggere intestazione CSV: {path}")
    return [str(c) for c in pd.read_excel(path, nrows=0).columns]


def risolvi_intestazione_psa_attesa(input_path):
    """Intestazione PSA: da file DvP*, altrimenti cache, altrimenti intestazione del sorgente."""
    abspath = os.path.abspath(input_path)
    directory = os.path.dirname(abspath)
    base = os.path.basename(abspath)

    ref_dvp = abspath if base.startswith('DvP') else _trova_file_dvp_in_cartella(directory)
    if ref_dvp is not None:
        intestazione = tuple(_leggi_intestazione_file_psa(ref_dvp))
        _salva_intestazione_psa_cache(directory, intestazione)
        log.info(
            "   Intestazione riferimento da %s (%d colonne, cache aggiornata)",
            os.path.basename(ref_dvp),
            len(intestazione),
        )
        return intestazione

    cached = _carica_intestazione_psa_cache(directory)
    if cached:
        log.info(
            "   Intestazione riferimento da %s (%d colonne, file DvP assente)",
            FILE_INTESTAZIONE_PSA_CACHE,
            len(cached),
        )
        return cached

    intestazione = tuple(_leggi_intestazione_file_psa(abspath))
    log.info(
        "   Intestazione riferimento dal sorgente in elaborazione (%d colonne)",
        len(intestazione),
    )
    return intestazione


def _percorso_file_record_error(input_path, nome_file):
    return os.path.join(os.path.dirname(os.path.abspath(input_path)), nome_file)


def _percorso_file_error(input_path):
    return _percorso_file_record_error(input_path, FILE_ERROR)


def _init_file_error(path, input_path):
    """Sovrascrive ``.Error`` con intestazione run (sezioni appendute in seguito)."""
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(path, 'w', encoding='utf-8') as fh:
        fh.write(f"# elabora_progetti — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        fh.write(f"# Input: {os.path.abspath(input_path)}\n\n")


_N_RIGHE_VUOTE_TRA_LOG_ERROR = 10


def _intervalla_righe_file_error(righe_log):
    """Inserisce ``_N_RIGHE_VUOTE_TRA_LOG_ERROR`` righe vuote tra messaggi ex-console."""
    if not righe_log:
        return []
    out = []
    blank = [''] * _N_RIGHE_VUOTE_TRA_LOG_ERROR
    for i, line in enumerate(righe_log):
        if i:
            out.extend(blank)
        out.append(line)
    return out


def _append_file_error(path, lines):
    if not path or not lines:
        return
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(path, 'a', encoding='utf-8') as fh:
        for line in lines:
            fh.write(f"{line.rstrip()}\n")


def _normalizza_campi_record_psa(row, n_colonne):
    fields = list(row)
    if len(fields) < n_colonne:
        fields.extend([''] * (n_colonne - len(fields)))
    elif len(fields) > n_colonne:
        fields = fields[:n_colonne]
    return fields


def _motivo_intestazione_non_conforme(intestazioni, intestazione_attesa):
    """Testo debug per intestazione file PSA non conforme."""
    n_att = len(intestazione_attesa)
    n = len(intestazioni)
    if n != n_att:
        return (
            f"Intestazione non conforme: {n} colonne invece di {n_att} "
            f"(schema file DvP di riferimento)"
        )
    for i, (exp, got) in enumerate(zip(intestazione_attesa, intestazioni)):
        if _norm_intestazione_psa(exp) != _norm_intestazione_psa(got):
            return (
                f"Intestazione non conforme alla colonna {i + 1}: "
                f"atteso {exp!r}, trovato {got!r}"
            )
    return "Intestazione non conforme allo schema DvP di riferimento"


def _motivo_errore_struttura_riga(fields, *, header_ok, motivo_intestazione='', n_colonne=0):
    if not header_ok:
        if motivo_intestazione:
            return (
                f"Record scartato perché l'intestazione del file non è valida "
                f"({motivo_intestazione})"
            )
        return "Record scartato perché l'intestazione del file non è valida"
    if not fields:
        return "Riga non parsabile come record CSV (delimitatore ;)"
    if _riga_sorgente_vuota(fields):
        return "Riga dati vuota (tutti i campi assenti o solo spazi)"
    n = len(fields)
    if n_colonne and n != n_colonne:
        return f"Numero campi nella riga: {n} invece di {n_colonne}"
    return "Record fuori standard (controllo struttura)"


def _scrivi_file_record_error(path, righe, intestazione_attesa):
    """Sovrascrive il file con intestazione PSA e le righe errate."""
    n_col = _n_colonne_psa(intestazione_attesa)
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(path, 'w', encoding='utf-8', newline='') as fh:
        writer = csv.writer(fh, delimiter=PSA_SEPARATORE_RECORD)
        writer.writerow(list(intestazione_attesa))
        for row in righe:
            writer.writerow(_normalizza_campi_record_psa(row, n_col))


def _scrivi_file_record_error_con_debug(path, entries, intestazione_attesa):
    """Scrive ``.RecordError``: per ogni voce, riga # DEBUG, record, due righe bianche."""
    n_col = _n_colonne_psa(intestazione_attesa)
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    blank = [''] * n_col
    with open(path, 'w', encoding='utf-8', newline='') as fh:
        writer = csv.writer(fh, delimiter=PSA_SEPARATORE_RECORD)
        writer.writerow(list(intestazione_attesa))
        for motivo, row in entries:
            debug_row = [f"# DEBUG: {motivo}"] + [''] * (n_col - 1)
            writer.writerow(debug_row)
            writer.writerow(_normalizza_campi_record_psa(row, n_col))
            writer.writerow(blank)
            writer.writerow(blank)


def _riga_sorgente_vuota(fields):
    return not any(str(v).strip() for v in fields if v is not None and not (isinstance(v, float) and pd.isna(v)))


def _df_riga_a_campi(row):
    out = []
    for v in row:
        if pd.isna(v):
            out.append('')
        else:
            out.append(str(v))
    return out


def log_diagnostica_campi_sorgente(df, intestazione_attesa, conteggi_campi_riga=None):
    """Log su costanza colonne record e segmenti ``|`` in Assignment Name."""
    from collections import Counter

    n_col = _n_colonne_psa(intestazione_attesa)
    if conteggi_campi_riga is not None:
        c = Counter(conteggi_campi_riga)
        tot = sum(c.values())
        solo_n = len(c) == 1 and n_col in c and c[n_col] == tot
        log.info(
            "   Diagnostica campi per riga: attesi %d — %s",
            n_col,
            dict(sorted(c.items())),
        )
        log.info(
            "   Colonne record: %s",
            "costante" if solo_n else "non costante",
        )
    elif df.empty:
        log.info("   Diagnostica sorgente: nessuna riga da analizzare.")
    else:
        log.info(
            "   Diagnostica colonne record (Excel): %d colonne su tutte le righe — costante",
            n_col,
        )

    if df.empty:
        return

    col_assign = intestazione_attesa[PSA_IDX_ASSIGNMENT_NAME]
    if col_assign in df.columns:
        assign_col = df[col_assign]
    else:
        assign_col = df.iloc[:, PSA_IDX_ASSIGNMENT_NAME]

    def n_segmenti(v):
        if pd.isna(v) or not str(v).strip():
            return 0
        return len(str(v).split('|'))

    seg_counts = Counter(n_segmenti(v) for v in assign_col)
    n_distinct = len(seg_counts)
    log.info(
        "   Diagnostica Assignment Name (segmenti |): %s",
        dict(sorted(seg_counts.items())),
    )
    log.info(
        "   Segmenti Assignment Name: %s",
        "costante" if n_distinct == 1 else f"non costante ({n_distinct} valori distinti)",
    )


def _carica_csv_psa_validato(path, intestazione_attesa):
    """Legge CSV PSA; righe con numero campi ≠ attesi o intestazione non conforme → errori."""
    n_col = _n_colonne_psa(intestazione_attesa)
    last_err = None
    for enc in ('utf-8-sig', 'utf-8', 'latin-1'):
        try:
            with open(path, encoding=enc, newline='') as fh:
                lines = fh.readlines()
            break
        except Exception as exc:
            last_err = exc
            lines = None
    if lines is None:
        raise ValueError(f"Impossibile leggere il CSV: {path}") from last_err

    if not lines:
        raise ValueError(f"CSV vuoto: {path}")

    cols_attesa = list(intestazione_attesa)
    struct_error_entries = []
    header_fields = next(csv.reader([lines[0].rstrip('\r\n')], delimiter=PSA_SEPARATORE_RECORD), [])
    header_ok = intestazione_psa_conforme(header_fields, intestazione_attesa)
    motivo_header = (
        '' if header_ok
        else _motivo_intestazione_non_conforme(header_fields, intestazione_attesa)
    )

    data_lines = lines[1:]
    valid_field_rows = []
    conteggi_campi = []
    for line in data_lines:
        raw = line.rstrip('\r\n')
        if not raw.strip():
            continue
        fields = next(csv.reader([raw], delimiter=PSA_SEPARATORE_RECORD), [])
        conteggi_campi.append(len(fields))
        if not header_ok or len(fields) != n_col or _riga_sorgente_vuota(fields):
            payload = fields if fields else [raw]
            motivo = _motivo_errore_struttura_riga(
                payload,
                header_ok=header_ok,
                motivo_intestazione=motivo_header,
                n_colonne=n_col,
            )
            struct_error_entries.append((motivo, payload))
            continue
        valid_field_rows.append(fields)

    if valid_field_rows:
        df = pd.DataFrame(valid_field_rows, columns=cols_attesa)
    else:
        df = pd.DataFrame(columns=cols_attesa)
    return df, struct_error_entries, conteggi_campi


def _carica_excel_psa_validato(path, intestazione_attesa):
    """Legge Excel; colonne allineate all'intestazione file DvP di riferimento."""
    n_col = _n_colonne_psa(intestazione_attesa)
    cols_attesa = list(intestazione_attesa)
    df_raw = pd.read_excel(path)
    struct_error_entries = []
    colonne_file = list(df_raw.columns)
    if not intestazione_psa_conforme(colonne_file, intestazione_attesa):
        motivo_header = _motivo_intestazione_non_conforme(colonne_file, intestazione_attesa)
        for _, row in df_raw.iterrows():
            fields = _df_riga_a_campi(row.tolist())
            if _riga_sorgente_vuota(fields):
                continue
            motivo = _motivo_errore_struttura_riga(
                fields, header_ok=False, motivo_intestazione=motivo_header, n_colonne=n_col,
            )
            struct_error_entries.append((motivo, fields))
        return pd.DataFrame(columns=cols_attesa), struct_error_entries, df_raw

    if len(colonne_file) != n_col:
        motivo_file = f"File Excel con {len(colonne_file)} colonne invece di {n_col}"
        for _, row in df_raw.iterrows():
            fields = _df_riga_a_campi(row.tolist())
            if _riga_sorgente_vuota(fields):
                continue
            struct_error_entries.append((f"Record scartato: {motivo_file}", fields))
        return pd.DataFrame(columns=cols_attesa), struct_error_entries, df_raw

    keep_idx = []
    for idx, row in df_raw.iterrows():
        fields = _df_riga_a_campi(row.tolist())
        if _riga_sorgente_vuota(fields):
            motivo = _motivo_errore_struttura_riga(fields, header_ok=True, n_colonne=n_col)
            struct_error_entries.append((motivo, fields))
            continue
        keep_idx.append(idx)
    df = df_raw.loc[keep_idx].copy()
    df.columns = cols_attesa
    return df, struct_error_entries, df_raw


def assignment_name_conforme(val):
    """True se Assignment Name ha esattamente 6 sottocampi ``|`` (primo non vuoto)."""
    if pd.isna(val):
        return False
    s = str(val).strip()
    if not s:
        return False
    parti = [p.strip() for p in s.split('|')]
    if len(parti) != PSA_N_SEGMENTI_ASSIGNMENT:
        return False
    return bool(parti[0])


def filtra_assegnazioni_e_scrivi_errori(df, input_path, intestazione_attesa):
    """Esclude righe con Assignment Name non conforme; scrive ``.RecordErrorAssignment``."""
    path_err = _percorso_file_record_error(input_path, FILE_RECORD_ERROR_ASSIGNMENT)
    if df.empty:
        _scrivi_file_record_error(path_err, [], intestazione_attesa)
        return df

    col_assign = df.columns[PSA_IDX_ASSIGNMENT_NAME]
    assign_ok = df[col_assign].apply(assignment_name_conforme)
    err_rows = [_df_riga_a_campi(row) for _, row in df.loc[~assign_ok].iterrows()]
    df_ok = df.loc[assign_ok].reset_index(drop=True)

    _scrivi_file_record_error(path_err, err_rows, intestazione_attesa)
    return df_ok


def carica_e_valida_sorgente(input_path):
    """Carica il sorgente PSA applicando validazione strutturale e su Assignment Name.

    L'intestazione attesa è letta da un file ``DvP*`` nella stessa cartella.

    Scrive (sovrascrivendo) accanto al file di input:
    - ``.RecordError`` per record con sintassi colonne non conforme;
    - ``.RecordErrorAssignment`` se Assignment Name ha meno di 6 campi ``|`` (o ≠ 6).

    Returns:
        Tuple (df_valido, n_errori_struttura, n_errori_assegnazione).
    """
    intestazione_attesa = risolvi_intestazione_psa_attesa(input_path)
    ext = os.path.splitext(input_path)[1].lower()
    conteggi_campi = None
    df_raw_diag = None
    if ext == '.csv':
        df, struct_error_entries, conteggi_campi = _carica_csv_psa_validato(
            input_path, intestazione_attesa,
        )
        df_raw_diag = None
        for enc in ('utf-8-sig', 'utf-8', 'latin-1'):
            try:
                trial = pd.read_csv(
                    input_path, sep=PSA_SEPARATORE_RECORD, encoding=enc,
                )
                if intestazione_psa_conforme(list(trial.columns), intestazione_attesa):
                    df_raw_diag = trial
                    break
            except Exception:
                continue
    else:
        df, struct_error_entries, df_raw_diag = _carica_excel_psa_validato(
            input_path, intestazione_attesa,
        )
        conteggi_campi = None

    log_diagnostica_campi_sorgente(
        df_raw_diag if df_raw_diag is not None else df,
        intestazione_attesa,
        conteggi_campi_riga=conteggi_campi,
    )

    path_struct = _percorso_file_record_error(input_path, FILE_RECORD_ERROR)
    _scrivi_file_record_error_con_debug(path_struct, struct_error_entries, intestazione_attesa)

    n_struct = len(struct_error_entries)
    n_before_assign = len(df)
    df = filtra_assegnazioni_e_scrivi_errori(df, input_path, intestazione_attesa)
    n_assign = n_before_assign - len(df)

    return df, n_struct, n_assign


def leggi_file_input(path):
    """Legge il sorgente PSA validato (solo record conformi alle due sintassi)."""
    df, n_struct, n_assign = carica_e_valida_sorgente(path)
    if n_struct or n_assign:
        log.info(
            "   Validazione input: %d record struttura errata → %s; "
            "%d Assignment Name non conformi → %s; %d record nel tab dati.",
            n_struct,
            FILE_RECORD_ERROR,
            n_assign,
            FILE_RECORD_ERROR_ASSIGNMENT,
            len(df),
        )
    return df


def carica_dati(file_excel_input, config):
    """Carica il file sorgente (Excel o CSV) e prepara il DataFrame arricchito.

    Le colonne di interesse (ruolo, ore stimate, ore effettive, progetto, periodo)
    vengono lette per indice: i valori di default sono compatibili con il formato
    PSA standard ma possono essere sovrascritta tramite config (ColIdxRuolo, ecc.).

    Espande anche la colonna assegnazione (colonna C) nelle colonne derivate (vedi
    ``COLONNE_ASSEGNAZIONE_DERIVATE``)
    (Nome risorsa, RifInterno PSA, Cliente, Sottoprogetto, ref-key, Commento).

    Args:
        file_excel_input: percorso del file di input (.xlsx/.xlsm/.xls/.csv).
        config:           dizionario della configurazione.

    Returns:
        Tuple (df_src, df_dati_comp, col_proj, col_period,
               col_role_name, col_estimated, col_actual)
        dove df_src è il DataFrame originale e df_dati_comp è quello arricchito.
    """
    df_src = leggi_file_input(file_excel_input)

    idx_ruolo = int(config.get('ColIdxRuolo', 4))
    idx_stimato = int(config.get('ColIdxStimato', 7))
    idx_effettivo = int(config.get('ColIdxEffettivo', 8))
    idx_proj = int(config.get('ColIdxProgetto', 0))
    idx_period = int(config.get('ColIdxPeriodo', 9))

    col_role_name = df_src.columns[idx_ruolo]
    col_estimated = df_src.columns[idx_stimato]
    col_actual = df_src.columns[idx_effettivo]

    # Normalizza le ore: virgola decimale → punto, valori non numerici → 0
    for c in [col_actual, col_estimated]:
        df_src[c] = pd.to_numeric(df_src[c].astype(str).str.replace(',', '.'), errors='coerce').fillna(0.0)

    nuove_col = list(COLONNE_ASSEGNAZIONE_DERIVATE)
    df_split = pd.DataFrame(df_src.iloc[:, 2].apply(splitta_assegnazione).tolist(), columns=nuove_col)
    df_dati_comp = pd.concat([df_src, df_split], axis=1)

    col_proj = df_dati_comp.columns[idx_proj]
    col_period = df_dati_comp.columns[idx_period]

    return df_src, df_dati_comp, col_proj, col_period, col_role_name, col_estimated, col_actual

# Coppie Status × Forecast Category (normalizzate) con colore pastel in Dettaglio Ruoli e Tentative.
# Ordine usato anche per la leggenda sul foglio. Chiavi fuori dall'insieme sono "Altro" (viola).
COMBO_KL_LEGENDA = [
    (('scheduled', 'commit'),   'C8E6C9', ('Scheduled', 'Commit')),
    (('tentative', 'exclude'), 'FFCDD2', ('Tentative', 'Exclude')),
    (('tentative', 'upside'),  'FFF9C4', ('Tentative', 'Upside')),
    (('scheduled', 'exclude'), 'BBDEFB', ('Scheduled', 'Exclude')),
    (('scheduled', 'upside'),  'FFE0B2', ('Scheduled', 'Upside')),
    (('tentative', 'commit'),  'B2DFDB', ('Tentative', 'Commit')),
]

FILLS_COMBO_KL = {
    pair: PatternFill(fill_type='solid', fgColor=hx) for pair, hx, _ in COMBO_KL_LEGENDA
}
FILLS_VIOLA_KL = PatternFill(fill_type='solid', fgColor='E1BEE7')
CHIAVI_COMBO_KL_TRACCIATE = frozenset(FILLS_COMBO_KL.keys())


def _norm_val_stato_kl(v):
    """Normalizza come nel lookup celle Dettaglio Ruoli (strip + lower; vuoto se NaN)."""
    if pd.isna(v):
        return ''
    return str(v).strip().lower()


def coppia_dominante_stato_kl(subset, col_status_k, col_status_l, col_estimated):
    """Sceglie (K,L) normalizzati per colorare una cella del Dettaglio Ruoli.

    Se più righe collassano nella stessa cella con coppie diverse, si usa la coppia
    con la maggior somma di ore stimate; se tutte nulle si segue ``COMBO_KL_LEGENDA``.
    """
    if subset.empty:
        return '', ''
    h = pd.to_numeric(subset[col_estimated], errors='coerce').fillna(0.0)
    kser = subset[col_status_k].map(_norm_val_stato_kl)
    lser = subset[col_status_l].map(_norm_val_stato_kl)
    gb = pd.DataFrame({'_k': kser, '_l': lser, '_h': h}).groupby(
        ['_k', '_l'], as_index=False)['_h'].sum()
    if gb['_h'].sum() > 0:
        row = gb.loc[gb['_h'].idxmax()]
        return row['_k'], row['_l']
    seen = {(a, b) for a, b in zip(kser.tolist(), lser.tolist())}
    for pair, _hx, _ in COMBO_KL_LEGENDA:
        if pair in seen:
            return pair
    return tuple(sorted(seen)[0])


def chiavi_buckets_kl_misti(df_dati_comp, col_proj, col_role_name, col_period,
                            col_status_k, col_status_l):
    """Chiavi progetto × … × settimana con più di una coppia (K,L) sulle righe."""
    tmp = df_dati_comp.assign(
        _k=df_dati_comp[col_status_k].map(_norm_val_stato_kl),
        _l=df_dati_comp[col_status_l].map(_norm_val_stato_kl),
    )
    gcols = [col_proj, 'Sotto progetto', col_role_name, COL_RIF_TABELLA_1, col_period]
    mixed = set()
    for key, grp in tmp.groupby(gcols):
        pairs = {(a, b) for a, b in zip(grp['_k'], grp['_l'])}
        if len(pairs) > 1:
            mixed.add(tuple(key) if isinstance(key, tuple) else (key,))
    return mixed


def dataframe_foglio_tentative(df_dati_comp, col_proj, col_role_name, col_period,
                               col_status_k, col_status_l):
    """DataFrame righe Tentative: non Scheduled/Commit **o** parte di bucket K×L misto."""
    kn = df_dati_comp[col_status_k].map(_norm_val_stato_kl)
    ln = df_dati_comp[col_status_l].map(_norm_val_stato_kl)
    sched_commit = (kn == 'scheduled') & (ln == 'commit')
    keys_mixed = chiavi_buckets_kl_misti(
        df_dati_comp, col_proj, col_role_name, col_period, col_status_k, col_status_l)
    col_rif = COL_RIF_TABELLA_1

    def bucket_key_series(df):
        return list(zip(
            df[col_proj].astype(str),
            df['Sotto progetto'].astype(str),
            df[col_role_name].astype(str),
            df[col_rif].astype(str),
            df[col_period].astype(str),
        ))

    in_misto = [bk in keys_mixed for bk in bucket_key_series(df_dati_comp)]
    return df_dati_comp[~sched_commit | pd.Series(in_misto, index=df_dati_comp.index)].copy()


def riepilogo_combinazioni_k_l(df_dati_comp, col_k, col_l):
    """Conta le coppie uniche (colonna K, colonna L) sulle righe del foglio dati.

    Args:
        df_dati_comp: DataFrame arricchito (stesso usato per export 'dati').
        col_k:        nome colonna indice 10 (scheduling / colonna K sorgente).
        col_l:        nome colonna indice 11 (commit-exclude / colonna L sorgente).

    Returns:
        DataFrame con colonne k_norm, l_norm, righe, tracciata, es_k, es_l
        (ultime due: un esempio di valore grezzo per quella combinazione).
    """
    tmp = df_dati_comp[[col_k, col_l]].copy()
    tmp['_k'] = tmp[col_k].map(_norm_val_stato_kl)
    tmp['_l'] = tmp[col_l].map(_norm_val_stato_kl)
    tmp['_tr'] = tmp.apply(
        lambda r: (r['_k'], r['_l']) in CHIAVI_COMBO_KL_TRACCIATE, axis=1)

    # un esempio di testo grezzo per ogni gruppo (prima riga del gruppo)
    first_idx = tmp.groupby(['_k', '_l']).head(1).index
    esempi = tmp.loc[first_idx][['_k', '_l', col_k, col_l]].rename(
        columns={col_k: 'es_k', col_l: 'es_l'})
    vc = tmp.groupby(['_k', '_l']).size().reset_index(name='righe')
    out = vc.merge(esempi, on=['_k', '_l'], how='left')
    out['tracciata'] = out.apply(
        lambda r: (r['_k'], r['_l']) in CHIAVI_COMBO_KL_TRACCIATE, axis=1)
    return out.rename(columns={'_k': 'k_norm', '_l': 'l_norm'}).sort_values(
        'righe', ascending=False).reset_index(drop=True)


def list_kl_combos_su_file(file_excel_input, file_cust_config='cust.config', cliente_filter=''):
    """Stampa su log tutte le coppie K×L nel sorgente; utile per trovare valori fuori schema."""
    file_excel_input = risolvi_percorso_input(file_excel_input)
    path_script_cfg = risolvi_config('script.config')
    path_cust_cfg = risolvi_config(file_cust_config)
    if not os.path.isfile(path_cust_cfg):
        log.error("cust.config non trovato: %s", os.path.abspath(path_cust_cfg))
        return
    config = {
        **carica_config(path_script_cfg),
        **carica_config(path_cust_cfg),
    }
    if not os.path.exists(file_excel_input):
        log.error("File di input non trovato: %s", file_excel_input)
        return
    _df_src, df_dati_comp, _cp, _pe, _cr, _ce, _ca = carica_dati(file_excel_input, config)
    if cliente_filter:
        mask = df_dati_comp['Cliente'].str.strip().str.lower() == cliente_filter.strip().lower()
        df_dati_comp = df_dati_comp[mask].reset_index(drop=True)
        log.info("Filtro cliente %r → %d righe", cliente_filter, len(df_dati_comp))

    col_k = df_dati_comp.columns[10]
    col_l = df_dati_comp.columns[11]
    log.info("Colonne analizzate: K[%d]=%r  L[%d]=%r", 10, col_k, 11, col_l)

    tab = riepilogo_combinazioni_k_l(df_dati_comp, col_k, col_l)
    altre = tab[~tab['tracciata']]
    log.info("Totale combinazioni distinte (dopo normalizzazione): %d", len(tab))
    log.info("Di cui tracciate dalla colorazione: %d", int(tab['tracciata'].sum()))
    log.info("Combinazioni NON tracciate (esistono nei dati): %d", len(altre))
    if len(altre):
        log.info(
            "--- Righe per combinazioni non tracciate (stesso formato usato nel foglio Excel) ---"
        )
        pd.set_option('display.max_columns', None)
        pd.set_option('display.width', None)
        pd.set_option('display.max_colwidth', 40)
        print(altre.to_string(index=False))
    else:
        log.info("Nessuna coppia K×L fuori dalle combinazioni con colore dedicato.")

    log.info(
        "Nota: in Dettaglio Ruoli più righe nella stessa cella con K/L diversi usano il colore "
        "della coppia con più ore stimate nel bucket; il foglio Tentative include anche le "
        "righe Scheduled/Commit se condividono la stessa chiave con altre coppie K×L.")

# --- CALCOLO PIVOT ---

def calcola_pivot(df_dati_comp, col_period, col_actual, col_estimated,
                  col_proj, col_role_name, weeks_limit_active, start_w, end_w):
    """Calcola le tre pivot table (actual, estimated, estimated per ruolo).

    Se weeks_limit_active è True, filtra le righe in base alla colonna
    'sett_calc' (settimana estratta dal periodo) nell'intervallo [start_w, end_w).

    Le ore vengono convertite in giornate dividendo per 8.

    Args:
        df_dati_comp:        DataFrame arricchito.
        col_period:          nome della colonna periodo (es. "CY2025-W14").
        col_actual:          nome della colonna ore consuntivate.
        col_estimated:       nome della colonna ore stimate.
        col_proj:            nome della colonna progetto.
        col_role_name:       nome della colonna ruolo.
        weeks_limit_active:  True se il filtro settimane è attivo.
        start_w:             prima settimana del filtro (inclusa).
        end_w:               ultima settimana del filtro (esclusa).

    Returns:
        Tuple (df_per_calc, pivot_actual, pivot_estimated, pivot_role_est)
        dove df_per_calc è il DataFrame filtrato usato per i calcoli.
    """
    col_sottoproj = "Sotto progetto"
    col_rif = COL_RIF_TABELLA_1

    df_per_calc = df_dati_comp.copy()
    if weeks_limit_active:
        mask = (df_dati_comp['sett_calc'].notna()) & \
               (df_dati_comp['sett_calc'] >= start_w) & \
               (df_dati_comp['sett_calc'] < end_w)
        df_per_calc = df_dati_comp[mask].copy()

    def create_pivot(df_input, value_col, index_cols):
        """Pivot con colonne = settimane, valori in giornate, totale riga."""
        temp_df = df_input.copy()
        temp_df[value_col] = temp_df[value_col] / 8.0
        pivot = temp_df.pivot_table(index=index_cols, columns=col_period, values=value_col, aggfunc='sum').fillna(0)
        pivot['TOTALE RIGA'] = pivot.sum(axis=1)
        return pivot.reset_index()

    index_attivita = [col_proj, col_sottoproj, col_role_name, col_rif]
    pivot_actual = create_pivot(df_per_calc, col_actual, index_attivita)
    pivot_estimated = create_pivot(df_per_calc, col_estimated, index_attivita)
    pivot_role_est = create_pivot(df_per_calc, col_estimated, index_attivita)

    pivot_actual = aggiungi_colonne_attivita_dettaglio_ruoli(
        pivot_actual, df_per_calc, col_proj, col_role_name)
    pivot_estimated = aggiungi_colonne_attivita_dettaglio_ruoli(
        pivot_estimated, df_per_calc, col_proj, col_role_name)
    pivot_role_est = aggiungi_colonne_attivita_dettaglio_ruoli(
        pivot_role_est, df_per_calc, col_proj, col_role_name)

    return df_per_calc, pivot_actual, pivot_estimated, pivot_role_est


def aggiungi_colonne_attivita_dettaglio_ruoli(pivot_df, df_per_calc, col_proj, col_role_name):
    """Aggiunge Milestone, Commento e Resource: Full Name prima del riferimento."""
    out = pivot_df.rename(columns={col_role_name: 'Milestone'})
    out = aggiungi_colonna_risorse_dettaglio_ruoli(out, df_per_calc, col_proj, col_role_name)
    out = aggiungi_colonna_commenti_dettaglio_ruoli(out, df_per_calc, col_proj, col_role_name)
    return out


def _lookup_valori_aggregati_attivita(df_per_calc, col_proj, col_role_name, col_valore):
    """Valori distinti non vuoti per chiave attività, uniti con virgola e a capo."""
    col_rif = COL_RIF_TABELLA_1
    col_sotto = 'Sotto progetto'

    def _valori_univoci(series):
        vals = series.dropna().astype(str).str.strip()
        return sorted(v for v in vals.unique() if v)

    lookup = {}
    for keys, grp in df_per_calc.groupby([col_proj, col_sotto, col_role_name, col_rif], dropna=False):
        lookup[keys] = ',\n'.join(_valori_univoci(grp[col_valore]))
    return lookup


def _inserisci_colonna_dopo_milestone(pivot_role_est, df_per_calc, col_proj, col_role_name,
                                      col_hdr, col_valore):
    col_rif = COL_RIF_TABELLA_1
    col_sotto = 'Sotto progetto'
    lookup = _lookup_valori_aggregati_attivita(df_per_calc, col_proj, col_role_name, col_valore)
    valori = pivot_role_est.apply(
        lambda row: lookup.get(
            (row[col_proj], row[col_sotto], row['Milestone'], row[col_rif]), ''), axis=1)
    out = pivot_role_est.copy()
    out.insert(out.columns.get_loc('Milestone') + 1, col_hdr, valori)
    return out


def aggiungi_colonna_risorse_dettaglio_ruoli(pivot_role_est, df_per_calc, col_proj, col_role_name):
    """Inserisce 'Resource: Full Name' tra Milestone e Riferimento tabella 1.

    Per ogni riga del pivot elenca le risorse distinte che compaiono su quell'attività
    (stesse chiavi progetto / sotto progetto / milestone / riferimento), una per riga
    nella cella, separate da virgola.
    """
    col_res = 'Resource: Full Name' if 'Resource: Full Name' in df_per_calc.columns else 'Nome risorsa'
    return _inserisci_colonna_dopo_milestone(
        pivot_role_est, df_per_calc, col_proj, col_role_name, 'Resource: Full Name', col_res)


def aggiungi_colonna_commenti_dettaglio_ruoli(pivot_role_est, df_per_calc, col_proj, col_role_name):
    """Inserisce 'Commento' tra Milestone e le colonne successive (es. Resource).

    Stessa logica della colonna risorse: valori distinti per attività, uno per riga
    nella cella, separati da virgola.
    """
    return _inserisci_colonna_dopo_milestone(
        pivot_role_est, df_per_calc, col_proj, col_role_name, 'Commento', 'Commento')


def _inserisci_colonna_dopo_riferimento_tabella1(pivot_df, df_per_calc, col_proj, col_role_name,
                                                 col_hdr, col_valore_sorgente):
    """Inserisce una colonna subito a destra di Riferimento tabella 1 (es. Riferimento Tabella 2)."""
    col_rif = COL_RIF_TABELLA_1
    col_sotto = 'Sotto progetto'
    lookup = _lookup_valori_aggregati_attivita(
        df_per_calc, col_proj, col_role_name, col_valore_sorgente)
    valori = pivot_df.apply(
        lambda row: lookup.get(
            (row[col_proj], row[col_sotto], row['Milestone'], row[col_rif]), ''), axis=1)
    out = pivot_df.copy()
    rif_loc = out.columns.get_loc(col_rif)
    out.insert(rif_loc + 1, col_hdr, valori)
    return out


HDR_RIF_TABELLA_1_DR = 'Riferimento Tabella 1'
HDR_RIF_TABELLA_2_DR = 'Riferimento Tabella 2'
HDR_RIF_TABELLA_3_DR = 'Riferimento Tabella 3'


def prepara_pivot_dettaglio_ruoli(pivot_role_est, df_per_calc, col_proj, col_role_name):
    """Colonne riferimento tabella 1–3 per foglio/HTML Dettaglio Ruoli (valori da tab dati)."""
    pivot = _inserisci_colonna_dopo_riferimento_tabella1(
        pivot_role_est, df_per_calc, col_proj, col_role_name,
        HDR_RIF_TABELLA_3_DR, COL_RIF_TABELLA_3)
    pivot = _inserisci_colonna_dopo_riferimento_tabella1(
        pivot, df_per_calc, col_proj, col_role_name,
        HDR_RIF_TABELLA_2_DR, COL_RIF_TABELLA_2)
    return pivot.rename(columns={COL_RIF_TABELLA_1: HDR_RIF_TABELLA_1_DR})


_RE_COLONNA_PERIODO_PSA = re.compile(r'CY\d{4}-W\d+', re.IGNORECASE)


def colonne_settimana_pivot(df):
    """Colonne pivot con periodo PSA (es. CY2026-W14)."""
    return [c for c in df.columns if _RE_COLONNA_PERIODO_PSA.fullmatch(str(c).strip())]


def applica_regola_est_actual_dettaglio_ruoli(pivot_est, pivot_act):
    """Valori celle settimana Dettaglio Ruoli e maschera scostamento stima/consuntivo.

    Per ogni allocazione e settimana (giornate, da pivot /8):
    - se estimated ≈ actual → valore actual;
    - altrimenti → valore estimated (mismatch True → giallo pastello in output).

    Returns:
        (display_df, mismatch_df) con stesse righe/colonne di pivot_est.
    """
    out = pivot_est.copy()
    mismatch = pd.DataFrame(False, index=out.index, columns=out.columns)
    week_cols = colonne_settimana_pivot(out)
    if not week_cols or pivot_act is None or pivot_act.empty:
        return out, mismatch

    key_cols = [c for c in out.columns if c not in week_cols and c != 'TOTALE RIGA']
    act_lookup = pivot_act.set_index(key_cols)[week_cols] if key_cols else pivot_act[week_cols]

    for w in week_cols:
        e = pd.to_numeric(out[w], errors='coerce').fillna(0.0)
        if key_cols:
            keys = [tuple(x) for x in out[key_cols].itertuples(index=False, name=None)]
            a = pd.Series(
                [float(act_lookup.at[k, w]) if k in act_lookup.index else 0.0 for k in keys],
                index=out.index,
            )
        else:
            a = pd.to_numeric(pivot_act[w], errors='coerce').fillna(0.0).reindex(out.index).fillna(0.0)
        same = np.isclose(e.to_numpy(), a.to_numpy(), rtol=0.0, atol=1e-6)
        out[w] = np.where(same, a, e)
        mismatch[w] = ~same

    if 'TOTALE RIGA' in out.columns:
        out['TOTALE RIGA'] = out[week_cols].sum(axis=1)
    return out, mismatch


def applica_sfondo_scostamento_est_actual_dr(ws_dr, mismatch_df, data_start_row, ultima_riga_ws,
                                             hdr_row=2, first_week_col=1, ultima_col=None):
    """Giallo pastello sulle celle settimana con scostamento estimated vs actual."""
    if mismatch_df is None or mismatch_df.empty:
        return
    if ultima_col is None:
        ultima_col = ws_dr.max_column
    for c in range(first_week_col, ultima_col + 1):
        hdr = str(ws_dr.cell(row=hdr_row, column=c).value or '').strip()
        if not _RE_COLONNA_PERIODO_PSA.fullmatch(hdr):
            continue
        if hdr not in mismatch_df.columns:
            continue
        for r in range(data_start_row, ultima_riga_ws + 1):
            df_row = r - data_start_row
            if df_row < 0 or df_row >= len(mismatch_df):
                continue
            if bool(mismatch_df.iloc[df_row][hdr]):
                ws_dr.cell(row=r, column=c).fill = FILL_GIALLO_PASTELLO_DR


def filtra_pivot_senza_totale_zero(df):
    """Esclude righe con TOTALE RIGA uguale a zero."""
    if df is None or df.empty or 'TOTALE RIGA' not in df.columns:
        return df
    tot = pd.to_numeric(df['TOTALE RIGA'], errors='coerce').fillna(0.0)
    return df.loc[tot != 0].copy()

# --- PREPARAZIONE RIGHE PROGETTI ---

def prepara_righe_progetti(df_src, df_dati_comp, df_per_calc, col_proj, col_role_name,
                           col_actual, config, contratti_idx):
    """Costruisce la lista di dizionari da scrivere nel foglio 'progetti'.

    Per ogni progetto unico nel sorgente calcola:
    - giorni PM (ore con profilo @pm o @pc, diviso 8)
    - giorni Consulting (ore rimanenti, diviso 8)
    - giorni riscattati (da DaysRedempted<N> nel config, formato "pm, consulting")
    - opportunity, end date e riferimento da config

    Le ore con milestone "Non-Billable Labor" non entrano nei giorni usati (G/H)
    e quindi non riducono i giorni rimanenti; restano visibili negli altri fogli.

    Args:
        df_src:         DataFrame originale.
        df_dati_comp:   DataFrame arricchito (per leggere i metadati di riga).
        df_per_calc:    DataFrame filtrato usato per i calcoli.
        col_proj:       nome della colonna progetto.
        col_role_name:  nome della colonna milestone/ruolo.
        col_actual:     nome della colonna ore consuntivate.
        config:         dizionario della configurazione.
        contratti_idx:  indice {nome_contratto -> suffisso}.

    Returns:
        Lista di dict con chiavi A..K corrispondenti alle colonne del foglio.
    """
    rows_progetti = []
    for proj in df_src[col_proj].unique():
        df_p_full = df_dati_comp[df_dati_comp[col_proj] == proj]
        df_p_calc = df_per_detrazione_giornate(
            df_per_calc[df_per_calc[col_proj] == proj], col_role_name)

        # @pm e @pc sono i profili di Project Manager / Project Coordinator
        pm_mask = df_p_calc['RifInterno PSA'].str.contains('@pm|@pc', case=False, na=False)
        giorni_pm = float(df_p_calc.loc[pm_mask, col_actual].sum()) / 8.0
        giorni_cons = float(df_p_calc.loc[~pm_mask, col_actual].sum()) / 8.0

        rif_val_raw = df_p_full.iloc[0][COL_RIF_TABELLA_1]
        rif_val = str(rif_val_raw) if pd.notna(rif_val_raw) else ""

        red_s = trova_valore_config(proj, contratti_idx, config, "DaysRedempted")
        if red_s and "," in red_s:
            try: giorni_pm_red   = float(red_s.split(",")[0].strip())
            except ValueError:   giorni_pm_red   = 0.0
            try: giorni_cons_red = float(red_s.split(",")[1].strip())
            except ValueError:   giorni_cons_red = 0.0
        else:
            giorni_pm_red, giorni_cons_red = 0.0, 0.0

        rows_progetti.append({
            'A': proj,
            'B': df_p_full.iloc[0, 1],
            'C': trova_valore_config(proj, contratti_idx, config, "Opportunity"),
            'D': trova_valore_config(proj, contratti_idx, config, "EndDate"),
            'E': giorni_pm_red,
            'F': giorni_cons_red,
            'G': giorni_pm,
            'H': giorni_cons,
            'I': "",
            'J': "",
            'K': rif_val
        })
    return rows_progetti


def _metriche_rhproj_per_progetto(
    proj,
    df_dati_comp,
    df_per_calc,
    col_proj,
    col_role_name,
    col_actual,
    meta,
):
    """Campi C–K RHProj: C,D,E,F da .prjDB; G,H da ore consuntivate (come tab progetti)."""
    df_p_full = df_dati_comp[df_dati_comp[col_proj] == proj]
    df_p_calc = df_per_detrazione_giornate(
        df_per_calc[df_per_calc[col_proj] == proj], col_role_name
    )
    # Stessa logica del tab progetti: ore consuntivate sulle righe dati del progetto / 8
    pm_mask = df_p_calc["RifInterno PSA"].str.contains("@pm|@pc", case=False, na=False)
    giorni_pm = float(df_p_calc.loc[pm_mask, col_actual].sum()) / 8.0
    giorni_cons = float(df_p_calc.loc[~pm_mask, col_actual].sum()) / 8.0

    rif_val_raw = df_p_full.iloc[0][COL_RIF_TABELLA_1]
    rif_val = str(rif_val_raw) if pd.notna(rif_val_raw) else ""

    return {
        "C": meta["opportunity"],
        "D": meta["end_date"],
        "E": meta["days_redempted_project_manager"],
        "F": meta["days_redempted_consulting"],
        "G": giorni_pm,
        "H": giorni_cons,  # Days Used Consulting: somma giorni da righe tab dati
        "I": "",
        "J": "",
        "K": rif_val,
    }


def prepara_righe_rhproj(
    df_dati_comp,
    df_per_calc,
    col_proj,
    col_role_name,
    col_actual,
    prj_db,
    col_opa_idx=1,
):
    """Una riga RHProj per Project Name; si scorrono tutte le righe dati per censire .prjDB."""
    col_opa = df_dati_comp.columns[col_opa_idx]
    rows_rhproj = []
    progetti_visti = set()
    progetti_nuovi_db = 0
    progetti_nascosti = 0

    for _, row in df_dati_comp.iterrows():
        if pd.isna(row[col_proj]):
            continue
        proj = str(row[col_proj]).strip()
        if not proj or proj in progetti_visti:
            continue
        progetti_visti.add(proj)

        if progetto_completo_in_prj_db(prj_db, proj):
            log.info(
                "RHProj: Project Name già in %s, riuso valori salvati: %r",
                PRJ_DB_NOME_FILE,
                proj,
            )
        else:
            era_nuovo = proj not in prj_db
            log.info(
                "RHProj: %s in %s, richiesta dati mancanti: %r",
                "nuovo Project Name" if era_nuovo else "Project Name incompleto",
                PRJ_DB_NOME_FILE,
                proj,
            )
            completa_entry_prj_db(prj_db, proj)
            if era_nuovo:
                progetti_nuovi_db += 1

        meta = prj_db[proj]
        if not rhproj_mostra_in_tabella(meta):
            progetti_nascosti += 1
            log.info(
                "RHProj: riga omessa per %r (display=n in %s)",
                proj,
                PRJ_DB_NOME_FILE,
            )
            continue

        df_p = df_dati_comp[df_dati_comp[col_proj] == proj]
        opa = df_p.iloc[0][col_opa]
        metriche = _metriche_rhproj_per_progetto(
            proj,
            df_dati_comp,
            df_per_calc,
            col_proj,
            col_role_name,
            col_actual,
            meta,
        )
        rows_rhproj.append({"A": proj, "B": opa, **metriche})

    log.info(
        "RHProj: %d righe in tabella; %d Project Name con display=n omessi; "
        "%d nuovi in %s in questa esecuzione.",
        len(rows_rhproj),
        progetti_nascosti,
        progetti_nuovi_db,
        PRJ_DB_NOME_FILE,
    )

    if prj_db and not os.path.exists(percorso_prj_db()):
        salva_prj_db(prj_db)
    return rows_rhproj


USER_COLONNE = [
    "Risorsa",
    "progetto",
    "sotto-progetto",
    "giornate lavorate/consuntivate",
    "giornate pianificate",
]


def _colonna_risorsa_user(df):
    if "Resource: Full Name" in df.columns:
        return "Resource: Full Name"
    return "Nome risorsa"


def prepara_tabella_user(df, col_proj, col_actual, col_estimated, prj_db=None):
    """Aggrega giornate consuntivate (/ 8) e pianificate (stimate − consuntivate) per gruppo."""
    col_risorsa = _colonna_risorsa_user(df)
    col_sotto = "Sotto progetto"
    col_lavorate = USER_COLONNE[3]
    col_pianificate = USER_COLONNE[4]
    tmp = df.copy()
    tmp["_giornate_lavorate"] = (
        pd.to_numeric(tmp[col_actual], errors="coerce").fillna(0.0) / 8.0
    )
    tmp["_giornate_stimate"] = (
        pd.to_numeric(tmp[col_estimated], errors="coerce").fillna(0.0) / 8.0
    )
    mask_risorsa = tmp[col_risorsa].astype(str).str.strip().ne("") & tmp[col_risorsa].notna()
    tmp = tmp.loc[mask_risorsa]
    if prj_db is not None:
        mask_progetto = tmp[col_proj].apply(
            lambda p: prj_db_progetto_visibile(prj_db, p)
        )
        tmp = tmp.loc[mask_progetto]
    if tmp.empty:
        return []
    gruppo = (
        tmp.groupby([col_risorsa, col_proj, col_sotto], dropna=False)[
            ["_giornate_lavorate", "_giornate_stimate"]
        ]
        .sum()
        .reset_index()
        .sort_values([col_risorsa, col_proj, col_sotto], kind="stable")
    )
    righe = []
    for _, row in gruppo.iterrows():
        giornate_lavorate = float(row["_giornate_lavorate"])
        giornate_stimate = float(row["_giornate_stimate"])
        if giornate_lavorate == 0:
            continue
        righe.append(
            {
                "Risorsa": row[col_risorsa],
                "progetto": row[col_proj],
                "sotto-progetto": row[col_sotto],
                col_lavorate: giornate_lavorate,
                col_pianificate: giornate_stimate - giornate_lavorate,
            }
        )
    return righe


def formatta_foglio_user(ws, bold, left):
    """Intestazioni tab User e allineamento colonne a sinistra."""
    for col_idx, titolo in enumerate(USER_COLONNE, start=1):
        cella = ws.cell(row=1, column=col_idx)
        cella.value = titolo
        cella.font = bold
        cella.alignment = left
    for row in range(2, ws.max_row + 1):
        for col_idx in range(1, len(USER_COLONNE) + 1):
            ws.cell(row=row, column=col_idx).alignment = left

# --- SCRITTURA FOGLI BASE ---

def formatta_assegnazione_dati(ws, df_dati_out, idx_col_assegnazione=2):
    """Colora le righe del tab dati in base a struttura allocazione e formato ref-key.

    - Grigio: struttura non standard (≠ 6 campi ``|``; i campi possono essere vuoti).
    - Giallo pastello: ref-key (5° segmento) diverso da ``A@B@C@D`` / ``A&B&C&D`` (vuoto, 1–3 codici, altro).
    """
    col_assign = df_dati_out.columns[idx_col_assegnazione]
    n_cols = len(df_dati_out.columns)
    for i, val in enumerate(df_dati_out[col_assign]):
        row = i + 2
        if not allocazione_struttura_standard(val):
            fill = FILLS_GRIGIO_ASSEGNAZIONE
        elif not ref_key_segmento_formato_standard(_quinto_segmento_ref_key(val)):
            fill = FILLS_GIALLO_REF_KEY_DATI
        else:
            continue
        for ci in range(1, n_cols + 1):
            ws.cell(row=row, column=ci).fill = fill


def evidenzia_progetti_prj_ignore_dettaglio_ruoli(ws_dr, data_start_row, ultima_riga,
                                                  progetti_filtrati):
    """Colonne A–F in grigio chiaro per Project Name in .prjIgnore (solo stampa tab progetti)."""
    if not progetti_filtrati:
        return
    for r in range(data_start_row, ultima_riga + 1):
        proj = ws_dr.cell(row=r, column=1).value
        if proj is None or str(proj).strip() not in progetti_filtrati:
            continue
        for c in range(1, 7):
            ws_dr.cell(row=r, column=c).fill = FILLS_GRIGIO_PRJ_IGNORE


def scrivi_fogli_base(file_output, df_dati_comp, rows_progetti, rows_rhproj, rows_user):
    """Scrive i fogli con dati grezzi nel file di output.

    I fogli Riepilogo Settimanale, Dettaglio Ruoli, Tentative, Tabella di Export e
    Tabella di Export 2 vengono creati vuoti qui; la formattazione e i dati vengono
    aggiunti nelle funzioni successive tramite openpyxl diretto.

    Il foglio 'dati' parte dalla riga 4 (righe 1-3 riservate a metadati).
    'RHProj' e 'progetti' partono dalla riga 11 (righe 1-10 per intestazioni).

    Args:
        file_output:    percorso del file Excel da creare/sovrascrivere.
        df_dati_comp:   DataFrame arricchito (senza la colonna temporanea sett_calc).
        rows_progetti:  lista di dict prodotta da prepara_righe_progetti.
        rows_rhproj:    lista di dict prodotta da prepara_righe_rhproj.
        rows_user:      lista di dict prodotta da prepara_tabella_user.
    """
    with pd.ExcelWriter(file_output, engine='openpyxl') as writer:
        df_dati_comp.drop(columns=['sett_calc']).to_excel(writer, sheet_name='dati', index=False, startrow=0)
        pd.DataFrame(rows_rhproj).to_excel(writer, sheet_name='RHProj', index=False, startrow=10, header=False)
        pd.DataFrame(rows_user, columns=USER_COLONNE).to_excel(
            writer, sheet_name='User', index=False
        )
        pd.DataFrame(rows_progetti).to_excel(writer, sheet_name='progetti', index=False, startrow=10, header=False)
        pd.DataFrame().to_excel(writer, sheet_name='Riepilogo Settimanale', index=False)
        pd.DataFrame().to_excel(writer, sheet_name='Dettaglio Ruoli', index=False)
        pd.DataFrame().to_excel(writer, sheet_name='Tentative', index=False)
        pd.DataFrame().to_excel(writer, sheet_name='Tabella di Export', index=False)
        pd.DataFrame().to_excel(writer, sheet_name='Tabella di Export 2', index=False)

# --- UTILITÀ FORMATTAZIONE ---

def autofit_columns(ws, scan_rows=12, min_width=8, max_width=60):
    """Imposta la larghezza di ogni colonna in base al testo degli header."""
    for col in ws.columns:
        max_len = min_width
        for cell in list(col)[:scan_rows]:
            if cell.value is not None:
                try:
                    max_len = max(max_len, len(str(cell.value)))
                except Exception:
                    pass
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, max_width)


def _parse_end_date_progetto(val):
    """Converte End Date progetto in date, o None se non valida.

    Accetta date/datetime, seriali Excel e stringhe dd/mm/yyyy o yyyy-mm-dd.
    """
    if val is None or val == "":
        return None
    if isinstance(val, float) and pd.isna(val):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, pd.Timestamp):
        return val.date()
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            dt = from_excel(val)
            return dt.date() if isinstance(dt, datetime) else dt
        except (ValueError, OverflowError, TypeError):
            return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _float_rem(val):
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def _aggiungi_mesi(d, mesi):
    """Aggiunge mesi di calendario a una data (stesso giorno se possibile)."""
    m = d.month - 1 + mesi
    y = d.year + m // 12
    m = m % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def _stato_end_date_ad(end_date, oggi=None):
    """Colore pastel colonne A–D in cascata: scaduta, entro 1 mese, entro 2 mesi."""
    if end_date is None:
        return None
    if oggi is None:
        oggi = datetime.now().date()
    if end_date < oggi:
        return 'gray'
    if end_date <= _aggiungi_mesi(oggi, 1):
        return 'light_red'
    if end_date <= _aggiungi_mesi(oggi, 2):
        return 'light_yellow'
    return None


def _applica_colori_progetto(end_date, rem_i, rem_j, oggi=None):
    """Colori progetti: A–D da End Date, I/J da giorni residui (senza sovrapposizioni).

    Returns:
        (stato_ad, stato_i, stato_j) — stato_ad per colonne A–D; stato_i/stato_j per I/J.
    """
    if oggi is None:
        oggi = datetime.now().date()
    stato_ad = _stato_end_date_ad(end_date, oggi)

    stato_i = None
    ri = _float_rem(rem_i)
    if ri < 5:
        stato_i = 'light_red'
    elif ri < 40:
        stato_i = 'light_yellow'

    stato_j = None
    rj = _float_rem(rem_j)
    if rj < 10:
        stato_j = 'light_red'
    elif rj < 80:
        stato_j = 'light_yellow'

    return stato_ad, stato_i, stato_j


_PROJETTI_FILL = {
    'gray': 'E8E8E8',
    'light_red': 'FFEBEE',
    'light_yellow': 'FFFDE7',
}


def _riga_legenda_progetti(n_righe):
    """Prima riga della legenda colori dopo le due tabelle del foglio progetti."""
    dup_header_row = 10 + n_righe + 6
    return dup_header_row + n_righe + 3


def _riga_note_progetti(n_righe):
    """Prima riga libera sotto legenda colori (prima delle eventuali note filtro)."""
    return _riga_legenda_progetti(n_righe) + 5

# --- FORMATTAZIONE TAB PROGETTI ---

def formatta_tab_progetti(
    ws_p,
    config,
    rows_progetti,
    weeks_limit_active,
    bold,
    center,
    col_a_header="Contract name",
):
    """Applica intestazioni, formattazione e tabella dati al foglio progetti/RHProj.

    La struttura del foglio è:
      - Righe 3-4  : intestazioni titolo (merge A:K)
      - Righe 5-7  : informazioni cliente (da config Intestazione8a/9a/10a)
      - Righe 9-10 : header tabella (con merge per gruppi di colonne)
      - Righe 11+  : dati progetti
      - Tabella duplicata a distanza fissa (per layout di stampa)
      - Legenda colori End Date sotto le due tabelle (colonna A)

    Grigio (col. A–D): End Date scaduta.
    Rosso/giallo pastello (col. A–D): End Date entro 1 / 2 mesi.
    Colonna I: rosso chiaro se < 5, giallo chiaro se < 40.
    Colonna J: rosso chiaro se < 10, giallo chiaro se < 80.

    Args:
        ws_p:               worksheet 'progetti' openpyxl.
        config:             dizionario della configurazione.
        rows_progetti:      lista di dict prodotta da prepara_righe_progetti.
        weeks_limit_active: True se il filtro settimane è attivo.
        bold:               Font(bold=True) precostruito.
        center:             Alignment(horizontal='center') precostruito.
    """
    ws_p.merge_cells("A3:K3")
    ws_p['A3'] = config.get('Intestazione5', '')
    ws_p['A3'].font = Font(bold=True, sz=14)
    ws_p['A3'].alignment = center

    ws_p.merge_cells("A4:K4")
    ws_p['A4'] = config.get('Intestazione6', '')
    ws_p['A4'].font = Font(bold=True, sz=12)
    ws_p['A4'].alignment = center

    ws_p['A5'] = config.get('Intestazione8a', '')
    ws_p['A6'] = config.get('Intestazione9a', '')
    ws_p['A7'] = config.get('Intestazione10a', '')

    gray_past_fill = PatternFill(fill_type="solid", fgColor="E8E8E8")
    light_red_fill = PatternFill(fill_type="solid", fgColor="FFEBEE")
    light_yellow_fill = PatternFill(fill_type="solid", fgColor="FFFDE7")
    fill_by_stato = {
        'gray': gray_past_fill,
        'light_red': light_red_fill,
        'light_yellow': light_yellow_fill,
    }
    oggi = datetime.now().date()

    def scrivi_intestazione(base_row):
        """Scrive l'intestazione a due righe della tabella contratti."""
        for col_lett, titolo in [('A', col_a_header), ('B', 'OPA Number'),
                                  ('C', 'Opportunity'), ('D', 'End Date'), ('K', 'Riferimento')]:
            ws_p[f'{col_lett}{base_row}'] = titolo
            ws_p.merge_cells(f'{col_lett}{base_row}:{col_lett}{base_row + 1}')
        ws_p.merge_cells(f'E{base_row}:F{base_row}')
        ws_p[f'E{base_row}'] = 'Days redempted'
        ws_p.merge_cells(f'G{base_row}:H{base_row}')
        ws_p[f'G{base_row}'] = 'Days Used'
        ws_p.merge_cells(f'I{base_row}:J{base_row}')
        ws_p[f'I{base_row}'] = 'Days remaining'
        for i, testo in enumerate(["Project Manager", "Consulting"] * 3):
            ws_p.cell(row=base_row + 1, column=5 + i).value = testo
        for riga in [base_row, base_row + 1]:
            for cella in ws_p[riga]:
                cella.font, cella.alignment = bold, center

    def scrivi_dati(data_start_row, arrotonda_gh=False):
        """Scrive le righe dati e applica highlight per scadenze imminenti."""
        for i, row in enumerate(rows_progetti):
            r = data_start_row + i
            ws_p.cell(row=r, column=1).value = row['A']
            ws_p.cell(row=r, column=2).value = row['B']
            ws_p.cell(row=r, column=3).value = row['C']
            d_cell = ws_p.cell(row=r, column=4)
            d_cell.value = row['D']
            ws_p.cell(row=r, column=5).value = row['E']
            ws_p.cell(row=r, column=6).value = row['F']
            g_val, h_val = row['G'], row['H']
            if arrotonda_gh:
                try: g_val = round(float(g_val))
                except (ValueError, TypeError): pass
                try: h_val = round(float(h_val))
                except (ValueError, TypeError): pass
            ws_p.cell(row=r, column=7).value = g_val
            ws_p.cell(row=r, column=8).value = h_val
            ws_p.cell(row=r, column=11).value = row['K']
            try:
                rem_i = float(row['E']) - float(g_val)
            except (ValueError, TypeError):
                rem_i = 0.0
            try:
                rem_j = float(row['F']) - float(h_val)
            except (ValueError, TypeError):
                rem_j = 0.0
            ws_p.cell(row=r, column=9).value = rem_i
            ws_p.cell(row=r, column=10).value = rem_j
            end_date = _parse_end_date_progetto(d_cell.value)
            stato_ad, stato_i, stato_j = _applica_colori_progetto(
                end_date, rem_i, rem_j, oggi)
            if stato_ad:
                for col in range(1, 5):
                    ws_p.cell(row=r, column=col).fill = fill_by_stato[stato_ad]
            if stato_i:
                ws_p.cell(row=r, column=9).fill = fill_by_stato[stato_i]
            if stato_j:
                ws_p.cell(row=r, column=10).fill = fill_by_stato[stato_j]
            ws_p.cell(row=r, column=2).alignment = center
            ws_p.cell(row=r, column=5).alignment = center
            for col in range(6, 11):
                ws_p.cell(row=r, column=col).alignment = center
            ws_p.cell(row=r, column=11).alignment = center

    scrivi_intestazione(9)
    scrivi_dati(11, arrotonda_gh=True)

    # Tabella duplicata: distanza fissa dalla prima per il layout di stampa
    n = len(rows_progetti)
    dup_header_row = 10 + n + 6

    fill_pastello = PatternFill(fill_type="solid", fgColor="D9E1F2")
    for r in range(dup_header_row, dup_header_row + n + 2):
        for c in range(1, 12):
            ws_p.cell(row=r, column=c).fill = fill_pastello

    scrivi_intestazione(dup_header_row)
    scrivi_dati(dup_header_row + 2)

    leg_start = _riga_legenda_progetti(n)
    ws_p.cell(row=leg_start, column=1).value = 'Legenda colori'
    ws_p.cell(row=leg_start, column=1).font = bold
    legenda_voci = (
        (gray_past_fill, 'End Date scaduta (col. A–D)'),
        (light_red_fill, 'End Date entro 1 mese (col. A–D)'),
        (light_yellow_fill, 'End Date entro 2 mesi (col. A–D)'),
        (light_red_fill, 'Rem. PM < 5 / Rem. Cons. < 10'),
        (light_yellow_fill, 'Rem. PM < 40 / Rem. Cons. < 80'),
    )
    thin = Side(style='thin', color='999999')
    leg_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, (fill, testo) in enumerate(legenda_voci, start=1):
        r = leg_start + i
        ws_p.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
        cell = ws_p.cell(row=r, column=1)
        cell.value = testo
        cell.fill = fill
        cell.border = leg_border
        cell.alignment = Alignment(horizontal='left', vertical='center')
        for c in range(2, 12):
            ws_p.cell(row=r, column=c).border = leg_border

# --- FORMATTAZIONE TAB RIEPILOGO SETTIMANALE ---

FILL_AZZURRO_PASTELLO_DR = PatternFill(fill_type='solid', fgColor='D6EAF8')
FILL_GIALLO_PASTELLO_DR = PatternFill(fill_type='solid', fgColor='FFFDE7')
GRID_SIDE_DR = Side(style='thin', color='B0BEC5')


def _somma_celle_settimane(ws_dr, row, start_col, end_col_inclusive):
    """Somma valori numerici nelle colonne settimana [start_col, end_col_inclusive]."""
    if end_col_inclusive < start_col:
        return None
    totale = 0.0
    ha_valori = False
    for c in range(start_col, end_col_inclusive + 1):
        val = ws_dr.cell(row=row, column=c).value
        if isinstance(val, (int, float)):
            totale += val
            ha_valori = True
    return totale if ha_valori else None


def _applica_azzurro_con_griglia(cella, fill=None, alignment=None):
    """Sfondo azzurro pastello con bordi sottili per mostrare griglia righe/colonne."""
    if fill is None:
        fill = FILL_AZZURRO_PASTELLO_DR
    cella.fill = fill
    cella.border = Border(
        left=GRID_SIDE_DR,
        right=GRID_SIDE_DR,
        top=GRID_SIDE_DR,
        bottom=GRID_SIDE_DR,
    )
    if alignment is not None:
        cella.alignment = alignment


def _inserisci_colonna_somma_settimane_dr(
    ws_dr,
    insert_col,
    titolo,
    sum_start_col,
    sum_end_col_inclusive,
    data_start_row,
    ultima_riga_ws,
    bold,
    center,
):
    """Inserisce colonna somma (azzurro + griglia) prima di insert_col."""
    ws_dr.insert_cols(insert_col)

    ws_dr.merge_cells(
        start_row=2, start_column=insert_col,
        end_row=4, end_column=insert_col,
    )
    hdr = ws_dr.cell(row=2, column=insert_col)
    hdr.value = titolo
    hdr.font = bold
    hdr_center_wrap = Alignment(horizontal='center', vertical='center', wrap_text=True)
    _applica_azzurro_con_griglia(hdr, alignment=hdr_center_wrap)

    for r in range(data_start_row, ultima_riga_ws + 1):
        cella = ws_dr.cell(row=r, column=insert_col)
        totale = _somma_celle_settimane(ws_dr, r, sum_start_col, sum_end_col_inclusive)
        if totale is not None:
            cella.value = totale
        _applica_azzurro_con_griglia(cella, alignment=center)

    tot_col = 0.0
    ha_tot = False
    for r in range(data_start_row, ultima_riga_ws + 1):
        val = ws_dr.cell(row=r, column=insert_col).value
        if isinstance(val, (int, float)):
            tot_col += val
            ha_tot = True
    tot_cell = ws_dr.cell(row=ultima_riga_ws + 1, column=insert_col)
    if ha_tot:
        tot_cell.value = tot_col
    tot_cell.font = bold
    _applica_azzurro_con_griglia(tot_cell, alignment=center)


def formatta_riepilogo(ws_rs, ws_dr, pivot_actual, pivot_estimated, pivot_role_est,
                       current_week_str, bold, center, green_fill, red_thick,
                       fill_verde, fill_nero, font_bianco_bold,
                       df_dati_comp, col_proj, col_role_name, col_period, col_status_k, col_status_l,
                       df_per_calc, col_actual, col_estimated, progetti_prj_ignore_stampa=None):
    """Riempie i fogli 'Riepilogo Settimanale' e 'Dettaglio Ruoli'.

    Riepilogo Settimanale: due pivot (actual e estimated) in sequenza verticale,
    con colonne Milestone, Commento e Resource: Full Name come in Dettaglio Ruoli.
    Nella tabella Actual, righe con TOTALE RIGA zero sono omesse.
    Intestazioni del foglio Riepilogo con stile Tabella di Export (titolo verde, header nero).

    Dettaglio Ruoli: pivot per ruolo con valori settimana da stima/consuntivo:
    se estimated ≈ actual per allocazione/settimana si mostra l'actual;
    altrimenti l'estimated con sfondo giallo pastello.
    - Riga 3: intervallo date di ogni settimana (lun-dom)
    - Riga 4: nome del mese (o "mese1-mese2" se la settimana è a cavallo di mese)
    - Colorazione pastello dalla settimana corrente in poi: per ogni cella si applica
      il colore della coppia (Status, Forecast) con **maggior peso in ore stimate**
      tra le righe che collassano nella cella (stesse chiavi pivot + settimana);
      viola solo per coppie davvero sconosciute o valori mancanti dopo normalizzazione.
    - Bordo blu spesso sulla settimana corrente
    - Colonna "Somma precedente" (azzurro pastello) prima della settimana corrente:
      somma delle settimane dalla prima (col. G) fino a quella precedente la corrente
    - Colonna "Somma da corrente" (azzurro pastello) dopo l'ultima settimana:
      somma dalla settimana corrente all'ultima settimana (prima di TOTALE RIGA)
    - Colonna "Commento" tra Milestone e Resource: Full Name
    - Colonna "Resource: Full Name" tra Commento e Riferimento Tabella 1
    - Colonne "Riferimento Tabella 2" e "Riferimento Tabella 3" (da tab dati)
    - Colonna extra "Actual Hours (Giornate)" a destra della tabella
    - Legenda colori in fondo alla tabella

    Args:
        ws_rs:            worksheet 'Riepilogo Settimanale'.
        ws_dr:            worksheet 'Dettaglio Ruoli'.
        pivot_actual:     DataFrame pivot ore consuntivate.
        pivot_estimated:  DataFrame pivot ore stimate.
        pivot_role_est:   DataFrame pivot ore stimate per ruolo.
        current_week_str: stringa settimana corrente es. "CY2025-W14".
        bold:             Font(bold=True).
        center:           Alignment(horizontal='center').
        green_fill:       PatternFill verde chiaro per evidenziare la settimana corrente.
        red_thick:        Side(style='thick', color='FF0000') per bordi gruppi.
        fill_verde:       PatternFill verde scuro per titoli sezione Riepilogo.
        fill_nero:        PatternFill nero per header colonne Riepilogo.
        font_bianco_bold: Font bianco grassetto per titoli/header Riepilogo.
        df_dati_comp:     DataFrame arricchito (per lookup stato schedulazione).
        col_proj:         nome colonna progetto.
        col_role_name:    nome colonna ruolo.
        col_period:       nome colonna periodo.
        col_status_k:     nome colonna stato schedulazione (colonna K sorgente).
        col_status_l:     nome colonna stato commit/exclude (colonna L sorgente).
        df_per_calc:      DataFrame filtrato per i calcoli.
        col_actual:       nome colonna ore consuntivate.
        col_estimated:    nome colonna ore stimate (peso per scegliere il colore se K/L misti).
    """
    def write_pivot(ws, start_row, df, title, border_group=False, extra_center_cols=None,
                    wrap_text_cols=None, export_style=False):
        """Scrive una pivot su un worksheet a partire da start_row.

        Aggiunge:
        - riga titolo in grassetto (verde/bianco se export_style)
        - riga header colonne in grassetto/centrato (nero/bianco se export_style)
        - righe dati con allineamento numerico centrato
        - evidenziazione verde sulla colonna della settimana corrente
        - bordi rossi spessi per raggruppare righe con stesso progetto
          (solo se border_group=True)
        - riga TOTALE SETTIMANA in fondo

        Returns:
            int: prima riga disponibile dopo la sezione (start_row + altezza + 5).
        """
        if extra_center_cols is None:
            extra_center_cols = set()
        if wrap_text_cols is None:
            wrap_text_cols = set()
        wrap_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        n_cols = len(df.columns)
        tcell = ws.cell(row=start_row, column=1)
        tcell.value = title
        if export_style:
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=n_cols)
            tcell.fill = fill_verde
            tcell.font = font_bianco_bold
            tcell.alignment = center
        else:
            tcell.font = Font(bold=True, sz=12)

        for c_idx, col in enumerate(df.columns):
            cella = ws.cell(row=start_row + 1, column=c_idx + 1)
            cella.value = str(col)
            if export_style:
                cella.fill = fill_nero
                cella.font = font_bianco_bold
            else:
                cella.font = bold
            cella.alignment = center

        num_cols_idx = len(df.columns) - len(df.select_dtypes(include=['number']).columns)
        for r_idx, row in enumerate(df.values):
            for c_idx, val in enumerate(row):
                cella = ws.cell(row=start_row + 2 + r_idx, column=c_idx + 1)
                cella.value = val
                if c_idx == 2 or c_idx >= num_cols_idx or c_idx in extra_center_cols:
                    cella.alignment = center
                if c_idx in wrap_text_cols and val:
                    cella.alignment = wrap_center

        ultima_riga = start_row + 2 + len(df) - 1
        ultima_col = len(df.columns)
        hdr_row = start_row + 1
        data_first = start_row + 2

        for r in range(start_row + 1, ultima_riga + 1):
            cella_tot_col = ws.cell(row=r, column=ultima_col)
            if export_style and r == hdr_row:
                cella_tot_col.font = font_bianco_bold
            else:
                cella_tot_col.font = bold

        for c in range(1, ultima_col):
            if current_week_str in str(ws.cell(row=hdr_row, column=c).value):
                for r in range(data_first if export_style else hdr_row, ultima_riga + 2):
                    ws.cell(row=r, column=c).fill = green_fill

        if border_group:
            grp_start = start_row + 2
            for r in range(grp_start, ultima_riga + 1):
                if r == ultima_riga or ws.cell(row=r, column=1).value != ws.cell(row=r + 1, column=1).value:
                    for riga in range(grp_start, r + 1):
                        ws.cell(row=riga, column=1).border = Border(
                            left=red_thick,
                            top=ws.cell(row=riga, column=1).border.top,
                            bottom=ws.cell(row=riga, column=1).border.bottom
                        )
                        ws.cell(row=riga, column=ultima_col).border = Border(
                            right=red_thick,
                            top=ws.cell(row=riga, column=ultima_col).border.top,
                            bottom=ws.cell(row=riga, column=ultima_col).border.bottom
                        )
                    for col in range(1, ultima_col + 1):
                        ws.cell(row=grp_start, column=col).border = Border(
                            top=red_thick,
                            left=ws.cell(row=grp_start, column=col).border.left,
                            right=ws.cell(row=grp_start, column=col).border.right
                        )
                        ws.cell(row=r, column=col).border = Border(
                            bottom=red_thick,
                            left=ws.cell(row=r, column=col).border.left,
                            right=ws.cell(row=r, column=col).border.right
                        )
                    grp_start = r + 1

        ws.cell(row=ultima_riga + 1, column=1).value = "TOTALE SETTIMANA"
        ws.cell(row=ultima_riga + 1, column=1).font = bold
        for c in range(num_cols_idx + 1, ultima_col + 1):
            s = sum(
                ws.cell(row=r, column=c).value
                for r in range(start_row + 2, ultima_riga + 1)
                if isinstance(ws.cell(row=r, column=c).value, (int, float))
            )
            cella_tot = ws.cell(row=ultima_riga + 1, column=c)
            cella_tot.value = s
            cella_tot.font = bold
            cella_tot.alignment = center

        return ultima_riga + 5

    data_prod = datetime.now().strftime('%d/%m/%Y')
    wrap_attivita = {3, 4}
    pivot_actual_rs = filtra_pivot_senza_totale_zero(pivot_actual)
    rs_style = dict(export_style=True, border_group=True)
    r_next = write_pivot(ws_rs, 1, pivot_actual_rs, f"ACTUAL HOURS (GIORNATE) - {data_prod}",
                         wrap_text_cols=wrap_attivita, **rs_style)
    r_next = write_pivot(ws_rs, r_next, pivot_estimated, f"ESTIMATED HOURS (GIORNATE) - {data_prod}",
                         wrap_text_cols=wrap_attivita, **rs_style)

    pivot_role_est_prep = prepara_pivot_dettaglio_ruoli(
        pivot_role_est, df_per_calc, col_proj, col_role_name)
    pivot_role_act_prep = prepara_pivot_dettaglio_ruoli(
        pivot_actual, df_per_calc, col_proj, col_role_name)
    pivot_role_display, mismatch_dr = applica_regola_est_actual_dettaglio_ruoli(
        pivot_role_est_prep, pivot_role_act_prep)
    dr_next = write_pivot(ws_dr, 1, pivot_role_display,
                          f"DETTAGLIO RUOLI - {data_prod}",
                          border_group=True, extra_center_cols={1, 5, 6, 7},
                          wrap_text_cols=wrap_attivita)
    ultima_riga_dr = dr_next - 5

    # Inserisce riga 3 (date settimane) e riga 4 (mesi)
    ws_dr.insert_rows(3)
    ws_dr.insert_rows(4)
    num_idx = len(pivot_role_display.columns) - len(pivot_role_display.select_dtypes(include=['number']).columns)
    ultima_col = len(pivot_role_display.columns)

    # Merge colonne indice e TOTALE RIGA su righe 2-4
    for col in range(1, num_idx + 1):
        col_letter = ws_dr.cell(row=2, column=col).column_letter
        ws_dr.merge_cells(f'{col_letter}2:{col_letter}4')
        ws_dr.cell(row=2, column=col).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    last_col_letter = ws_dr.cell(row=2, column=ultima_col).column_letter
    ws_dr.merge_cells(f'{last_col_letter}2:{last_col_letter}4')
    ws_dr.cell(row=2, column=ultima_col).alignment = Alignment(horizontal='center', vertical='center')

    mesi_it = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno',
               'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre']

    current_week_col_dr = None
    for col in range(num_idx + 1, ultima_col):
        header_val = ws_dr.cell(row=2, column=col).value
        if not header_val:
            continue
        if current_week_str in str(header_val) and current_week_col_dr is None:
            current_week_col_dr = col
        # Riga 3: date settimana
        date_str = calcola_date_settimana(str(header_val))
        if date_str:
            c3 = ws_dr.cell(row=3, column=col)
            c3.value = date_str
            c3.alignment = center
            c3.font = bold
        # Riga 4: mesi
        match = re.search(r'(\d{4})-W(\d+)', str(header_val), re.IGNORECASE)
        if match:
            yr, wk = int(match.group(1)), int(match.group(2))
            try:
                lun = datetime.fromisocalendar(yr, wk, 1)
                dom = datetime.fromisocalendar(yr, wk, 7)
                ml, md = mesi_it[lun.month - 1], mesi_it[dom.month - 1]
                c4 = ws_dr.cell(row=4, column=col)
                c4.value = ml if ml == md else f"{ml}-{md}"
                c4.alignment = center
                c4.font = bold
            except Exception:
                pass

    no_fill          = PatternFill(fill_type=None)

    data_start_row = 5
    ultima_riga_ws = ultima_riga_dr + 2
    col_rif_src    = COL_RIF_TABELLA_1

    first_week_col = num_idx + 1

    # Colonna somma settimane precedenti (subito prima della settimana corrente)
    if current_week_col_dr is not None and current_week_col_dr >= first_week_col:
        somma_prec_col = current_week_col_dr
        _inserisci_colonna_somma_settimane_dr(
            ws_dr,
            somma_prec_col,
            "Somma precedente",
            first_week_col,
            somma_prec_col - 1,
            data_start_row,
            ultima_riga_ws,
            bold,
            center,
        )
        current_week_col_dr += 1
        ultima_col += 1

    # Colonna somma da settimana corrente a ultima settimana (prima di TOTALE RIGA)
    if current_week_col_dr is not None and ultima_col > current_week_col_dr:
        last_week_col = ultima_col - 1
        somma_da_corr_col = ultima_col
        _inserisci_colonna_somma_settimane_dr(
            ws_dr,
            somma_da_corr_col,
            "Somma da corrente",
            current_week_col_dr,
            last_week_col,
            data_start_row,
            ultima_riga_ws,
            bold,
            center,
        )
        ultima_col += 1

    # Rimuove green_fill dalla colonna settimana corrente e aggiunge bordi blu spessi
    if current_week_col_dr is not None:
        blue_thick = Side(style='thick', color='0070C0')
        first_week_col = num_idx + 1
        for r in range(2, ultima_riga_ws + 2):
            # Bordo sinistro e destro sulla settimana corrente
            cw = ws_dr.cell(row=r, column=current_week_col_dr)
            cw.fill = no_fill
            eb = cw.border
            cw.border = Border(top=eb.top, bottom=eb.bottom, left=blue_thick, right=blue_thick)
            # Bordo destro sulla colonna prima della settimana corrente
            if current_week_col_dr > 1:
                cp = ws_dr.cell(row=r, column=current_week_col_dr - 1)
                ep = cp.border
                cp.border = Border(top=ep.top, bottom=ep.bottom, left=ep.left, right=blue_thick)
            # Bordo sinistro sulla colonna dopo la settimana corrente
            cn = ws_dr.cell(row=r, column=current_week_col_dr + 1)
            en = cn.border
            cn.border = Border(top=en.top, bottom=en.bottom, left=blue_thick, right=en.right)
            # Bordo prima della prima colonna settimana (se diversa dalla corrente)
            if first_week_col != current_week_col_dr:
                cf = ws_dr.cell(row=r, column=first_week_col)
                ef = cf.border
                cf.border = Border(top=ef.top, bottom=ef.bottom, left=blue_thick, right=ef.right)
                ci = ws_dr.cell(row=r, column=first_week_col - 1)
                ei = ci.border
                ci.border = Border(top=ei.top, bottom=ei.bottom, left=ei.left, right=blue_thick)

    # Colorazione pastello dalla settimana corrente in poi (inclusa)
    if current_week_col_dr is not None:
        for c in range(current_week_col_dr, ultima_col):
            week_val = str(ws_dr.cell(row=2, column=c).value or '')
            if not week_val:
                continue
            for r in range(data_start_row, ultima_riga_ws + 1):
                proj      = ws_dr.cell(row=r, column=1).value
                if not proj:
                    continue
                sottoprog = ws_dr.cell(row=r, column=2).value
                milestone = ws_dr.cell(row=r, column=3).value
                rif       = ws_dr.cell(row=r, column=6).value

                mask = (
                    (df_dati_comp[col_proj].astype(str)        == str(proj))      &
                    (df_dati_comp['Sotto progetto'].astype(str) == str(sottoprog)) &
                    (df_dati_comp[col_role_name].astype(str)   == str(milestone)) &
                    (df_dati_comp[col_rif_src].astype(str)     == str(rif))       &
                    (df_dati_comp[col_period].astype(str)      == week_val)
                )
                subset = df_dati_comp[mask]
                if subset.empty:
                    continue

                cella = ws_dr.cell(row=r, column=c)
                kk, ll = coppia_dominante_stato_kl(
                    subset, col_status_k, col_status_l, col_estimated)
                cella.fill = FILLS_COMBO_KL.get((kk, ll), FILLS_VIOLA_KL)

    applica_sfondo_scostamento_est_actual_dr(
        ws_dr, mismatch_dr, data_start_row, ultima_riga_ws,
        hdr_row=2, first_week_col=first_week_col, ultima_col=ultima_col - 1)

    # Colonna Actual Hours (Giornate) — ultima_col + 2 (lascia una colonna vuota)
    act_col = ultima_col + 2
    actual_grp = (
        df_per_calc.groupby([col_proj, 'Sotto progetto', col_role_name, col_rif_src])[col_actual]
        .sum() / 8.0
    ).to_dict()

    act_hdr = ws_dr.cell(row=2, column=act_col)
    act_hdr.value = "Actual Hours (Giornate)"
    act_hdr.font = bold
    act_hdr.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws_dr.merge_cells(
        start_row=2, start_column=act_col,
        end_row=4,   end_column=act_col
    )

    totale_actual = 0.0
    for r in range(data_start_row, ultima_riga_ws + 1):
        proj      = ws_dr.cell(row=r, column=1).value
        if not proj:
            continue
        sottoprog = ws_dr.cell(row=r, column=2).value
        milestone = ws_dr.cell(row=r, column=3).value
        rif       = ws_dr.cell(row=r, column=6).value
        val = actual_grp.get((proj, sottoprog, milestone, rif), 0.0)
        c_act = ws_dr.cell(row=r, column=act_col)
        c_act.value = val
        c_act.alignment = center
        totale_actual += val

    tot_act = ws_dr.cell(row=ultima_riga_ws + 1, column=act_col)
    tot_act.value = totale_actual
    tot_act.font = bold
    tot_act.alignment = center

    evidenzia_progetti_prj_ignore_dettaglio_ruoli(
        ws_dr, data_start_row, ultima_riga_ws, progetti_prj_ignore_stampa)

    # Legenda colori sotto la tabella a partire dalla colonna settimana corrente
    if current_week_col_dr is not None:
        green_med  = Side(style='medium', color='00B050')
        green_thin = Side(style='thin',   color='00B050')
        leggenda = [
            (_lt1, _lt2, FILLS_COMBO_KL[_pair])
            for _pair, _hx, (_lt1, _lt2) in COMBO_KL_LEGENDA
        ]
        leggenda.append(("Non mappato", "", FILLS_VIOLA_KL))
        leg_start = ultima_riga_ws + 3
        lc1, lc2  = current_week_col_dr, current_week_col_dr + 1
        n_leg     = len(leggenda)

        for i, (t1, t2, fill) in enumerate(leggenda):
            r        = leg_start + i
            is_top   = (i == 0)
            is_bot   = (i == n_leg - 1)
            for off, txt in [(0, t1), (1, t2)]:
                c   = lc1 + off
                cel = ws_dr.cell(row=r, column=c)
                cel.value     = txt
                cel.fill      = fill
                cel.alignment = center
                cel.font      = bold
                cel.border    = Border(
                    top    = green_med  if is_top else green_thin,
                    bottom = green_med  if is_bot else green_thin,
                    left   = green_med  if off == 0 else green_thin,
                    right  = green_med  if off == 1 else green_thin,
                )
        # Merge cella "Altro" sulle due colonne
        ws_dr.merge_cells(
            start_row=leg_start + n_leg - 1, start_column=lc1,
            end_row=leg_start + n_leg - 1,   end_column=lc2
        )

        leg_scost = leg_start + n_leg + 1
        c_leg = ws_dr.cell(row=leg_scost, column=lc1)
        ws_dr.merge_cells(start_row=leg_scost, start_column=lc1, end_row=leg_scost, end_column=lc2)
        c_leg.value = "Scostamento stima / consuntivo"
        c_leg.fill = FILL_GIALLO_PASTELLO_DR
        c_leg.font = bold
        c_leg.alignment = center
        c_leg.border = Border(
            top=green_med, bottom=green_med, left=green_med, right=green_med)

    return mismatch_dr


def formatta_foglio_tentative(ws_t, df_dati_comp, col_proj, col_role_name, col_period,
                              col_estimated, col_status_k, col_status_l,
                              bold, center):
    """Foglio 'Tentative': non solo Scheduled/Commit, più bucket K×L misti.

    Esclude righe con stimate ore = 0; nella colonna stime mostra giornate (ore/8).
    Colori riga come Dettaglio Ruoli (per coppia sulla singola riga).
    """
    def pick_src(intestazione, fb):
        if isinstance(fb, str) and fb in df_dati_comp.columns:
            return fb
        if intestazione in df_dati_comp.columns:
            return intestazione
        log.warning("Foglio Tentative: colonna mancante nel sorgente (%s)", intestazione)
        return None

    header_src = (
        ('Project: Project Name', col_proj),
        ('Resource: Full Name', 'Resource: Full Name'),
        ('Estimated Hours', col_estimated),
        ('Time Period: Time Period Name', col_period),
        ('Assignment: Status', col_status_k),
        ('Assignment: Forecast Category', col_status_l),
        ('Sotto progetto', 'Sotto progetto'),
        (COL_RIF_TABELLA_1, COL_RIF_TABELLA_1),
        (COL_RIF_TABELLA_2, COL_RIF_TABELLA_2),
        (COL_RIF_TABELLA_3, COL_RIF_TABELLA_3),
        (COL_RIF_TABELLA_4, COL_RIF_TABELLA_4),
        ('Commento', 'Commento'),
    )
    headers = [t[0] for t in header_src]
    src_cols = [pick_src(d, fb) for d, fb in header_src]

    df_nt = dataframe_foglio_tentative(
        df_dati_comp, col_proj, col_role_name, col_period, col_status_k, col_status_l)
    est_num = pd.to_numeric(df_nt[col_estimated], errors='coerce').fillna(0.0)
    df_nt = df_nt.loc[est_num != 0].copy()

    hdr_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for jc, hdr in enumerate(headers, start=1):
        hc = ws_t.cell(row=1, column=jc)
        hc.value = hdr
        hc.font = bold
        hc.alignment = hdr_alignment

    for jr, (_, row) in enumerate(df_nt.iterrows(), start=2):
        nk = _norm_val_stato_kl(row[col_status_k])
        nl = _norm_val_stato_kl(row[col_status_l])
        row_fill = FILLS_COMBO_KL.get((nk, nl), FILLS_VIOLA_KL)
        for jc, sk in enumerate(src_cols, start=1):
            cell = ws_t.cell(row=jr, column=jc)
            if sk is not None:
                if sk == col_estimated:
                    raw = pd.to_numeric(row[sk], errors='coerce')
                    cell.value = (float(raw) / 8.0) if pd.notna(raw) else 0.0
                else:
                    cell.value = row[sk]
            cell.fill = row_fill
            cell.alignment = center

# --- FORMATTAZIONE TAB CODICE INTERNO (foglio "Tabella di Export") ---

def formatta_tabella_codice_interno(ws_e, config, df_per_calc, col_rif, col_role_name, col_actual,
                                    fill_verde, fill_nero, font_bianco_bold, center, right_align,
                                    codici_ignorati=None):
    """Riempie il foglio 'Tabella di Export' con il riepilogo giornate per codice interno.

    Legge le righe dalla config (CodiceInterno3, CodiceInterno4, …): ogni riga
    è una lista di valori separati da virgola; il primo campo è la colonna A
    (CODICE INTERNO).

    Per ogni riga incrocia ref-key (colonna N) con Riferimento tabella 1 del
    sorgente e riporta le ore consuntivate (in giornate) nella colonna J.

    La colonna K (giornate rimanenti) detrae solo le ore billable; le milestone
    "Non-Billable Labor" compaiono in J ma non riducono il residuo.

    Le righe con "Riferimento tabella 1" vuoto o pari a zero sono escluse
    dalle somme (restano visibili negli altri fogli).

    Le voci in codici_ignorati (.prjIgnore) il cui valore coincide con il codice
    interno (colonna A) non vengono scritte nel foglio (i calcoli J/K usano tutte
    le ore del sorgente, incluse quelle dei codici omessi in stampa).

    Come per il foglio progetti, la tabella è duplicata: la prima copia ha
    valori esatti, la seconda arrotonda le giornate all'intero più vicino.

    Returns:
        Tuple (ultima riga tabella duplicata, calcoli J per VERIFICA, somme dict).
    """
    df_ci = df_per_somme_codice_interno(df_per_calc, col_rif)
    df_ci_billable = df_per_detrazione_giornate(df_ci, col_role_name)
    somme_rif = somme_giornate_dict(df_ci, col_rif, col_actual)
    somme_rif_billable = somme_giornate_dict(df_ci_billable, col_rif, col_actual)

    col_sotto_rif = COL_RIF_TABELLA_2
    somme_sotto_rif = somme_giornate_dict(df_ci, col_sotto_rif, col_actual)
    somme_sotto_rif_billable = somme_giornate_dict(df_ci_billable, col_sotto_rif, col_actual)
    log.info("Riferimenti disponibili: %s | Sotto-rif: %s",
             list(somme_rif.keys()), list(somme_sotto_rif.keys()))

    righe_codice_interno = []
    codice_interno_j_calc = []
    for used_key, codice, vals in iter_righe_codice_interno_config(config, codici_ignorati=codici_ignorati):
        ref_key = ref_key_riga_codice_interno(vals)
        valore_match = (
            lookup_somma_ref(somme_rif, ref_key) + lookup_somma_ref(somme_sotto_rif, ref_key)
        ) if ref_key else 0.0
        valore_billable = (
            lookup_somma_ref(somme_rif_billable, ref_key)
            + lookup_somma_ref(somme_sotto_rif_billable, ref_key)
        ) if ref_key else 0.0
        log.info("%s (%s): ref=%r → %.2f gg (rif=%.2f + sotto=%.2f)",
                 used_key, codice, ref_key, valore_match,
                 lookup_somma_ref(somme_rif, ref_key),
                 lookup_somma_ref(somme_sotto_rif, ref_key))
        codice_interno_j_calc.append((codice or used_key, ref_key, valore_match))
        righe_codice_interno.append((vals, valore_match, valore_billable))

    def scrivi_titolo(start_row):
        ws_e.merge_cells(f"B{start_row}:M{start_row}")
        ws_e[f'B{start_row}'] = f"{config_codice_interno_titolo(config)} {datetime.now().strftime('%d/%m/%Y')}"
        ws_e[f'B{start_row}'].fill = fill_verde
        ws_e[f'B{start_row}'].font = font_bianco_bold
        ws_e[f'B{start_row}'].alignment = center

    def scrivi_header(start_row):
        header_vals = config_codice_interno_intestazioni(config).split(',')
        for i in range(1, 14):
            cella = ws_e.cell(row=start_row, column=i)
            if i <= len(header_vals):
                cella.value = header_vals[i - 1].strip()
            cella.fill = fill_nero
            cella.font = font_bianco_bold
            cella.alignment = center

    def scrivi_dati(start_row, arrotonda=False):
        for i, (vals, valore_match, valore_billable) in enumerate(righe_codice_interno):
            r = start_row + i
            ref_key = ref_key_riga_codice_interno(vals)
            for j in range(13):
                v = vals[j] if j < len(vals) else ''
                if j == 12 and ref_key and norm_ref_key(v) == ref_key:
                    v = ''
                ws_e.cell(row=r, column=1 + j).value = v if v != '' else None
            if ref_key:
                ws_e.cell(row=r, column=14).value = ref_key
            if arrotonda:
                try:
                    i_raw = ws_e.cell(row=r, column=9).value
                    ws_e.cell(row=r, column=9).value = round(float(str(i_raw).replace(',', '.')))
                except (ValueError, TypeError):
                    pass
            ws_e.cell(row=r, column=9).alignment = right_align
            j_val = round(valore_match) if arrotonda else valore_match
            ws_e.cell(row=r, column=10).value = j_val
            try:
                i_num = float(str(ws_e.cell(row=r, column=9).value or 0).replace(',', '.'))
                k_base = valore_billable
                k_val = round(i_num - k_base) if arrotonda else round(i_num - k_base, 2)
                ws_e.cell(row=r, column=11).value = k_val
            except (ValueError, TypeError):
                ws_e.cell(row=r, column=11).value = ''
        return start_row + len(righe_codice_interno)

    fill_pastello = PatternFill(fill_type="solid", fgColor="D9E1F2")
    n_righe = len(righe_codice_interno)
    dup_start_pre = 3 + n_righe + 5

    for r in range(1, dup_start_pre):
        for c in range(1, 15):
            ws_e.cell(row=r, column=c).fill = fill_pastello

    for r in range(dup_start_pre, dup_start_pre + 2 + n_righe):
        ws_e.cell(row=r, column=1).fill = fill_pastello
        ws_e.cell(row=r, column=14).fill = fill_pastello

    scrivi_titolo(1)
    scrivi_header(2)
    riga_fine = scrivi_dati(3)

    dup_start = riga_fine + 5
    scrivi_titolo(dup_start)
    scrivi_header(dup_start + 1)
    scrivi_dati(dup_start + 2, arrotonda=True)

    return dup_start + 1 + len(righe_codice_interno), codice_interno_j_calc, {
        'somme_rif': somme_rif,
        'somme_sotto_rif': somme_sotto_rif,
        'somme_rif_raw': somme_giornate_dict(df_per_calc, col_rif, col_actual),
        'somme_escluse_rif0': somme_giornate_dict(
            df_per_calc.loc[~df_per_calc[col_rif].apply(rif_impatta_somme_codice_interno)],
            col_rif, col_actual,
        ),
    }


def _copia_export1_in_export2_righe(ws_export1, ws_export2, dup_start, n_righe_dati):
    """Copia Tabella di Export (B–H) nelle righe dati di Export 2 (C–I), entrambe le copie tabella."""
    n_cols = _EXPORT1_COL_COPIA_FINE - _EXPORT1_COL_COPIA_INIZIO + 1
    for src_row, idx in _EXPORT2_COPIA_DA_EXPORT1:
        if idx >= n_righe_dati:
            continue
        dest_rows = (3 + idx, dup_start + 2 + idx)
        for dest_row in dest_rows:
            for off in range(n_cols):
                src_c = _EXPORT1_COL_COPIA_INIZIO + off
                dst_c = _EXPORT2_COL_COPIA_INIZIO + off
                ws_export2.cell(row=dest_row, column=dst_c).value = ws_export1.cell(
                    row=src_row, column=src_c
                ).value


def formatta_tabella_export_2_struttura(ws_e, config, df_per_calc, col_actual, fill_verde, fill_nero,
                                        font_bianco_bold, center, right_align, ws_export1=None):
    """Formatta il foglio 'Tabella di Export 2' come Tabella di Export.

    Colonna A: ``RIFERIMENTO_TABELLA_3_EXPORT_2``; colonna B etichette ``RIGHE_TABELLA_EXPORT_2``;
    gg/u acquistati e consumati come Export 1 (consumati = somma Actual Hours ÷ 8 per
    ``Riferimento tabella 3`` nel tab dati, più le ore con ``Riferimento tabella 4``
    valorizzato e ≠ 0 aggregate sulla stessa chiave colonna A).
    Il tab. 2 resta solo per «Tabella di Export» (codice interno), non per Export 2.
    """
    n_righe = len(RIGHE_TABELLA_EXPORT_2)
    somme_rif_tab3 = somme_giornate_dict(df_per_calc, COL_RIF_TABELLA_3, col_actual)
    df_rif_tab4 = df_per_somme_codice_interno(df_per_calc, COL_RIF_TABELLA_4)
    somme_rif_tab4 = somme_giornate_dict(df_rif_tab4, COL_RIF_TABELLA_4, col_actual)

    def scrivi_titolo(start_row):
        ws_e.merge_cells(f"B{start_row}:M{start_row}")
        ws_e[f'B{start_row}'] = f"Tabella di Export 2 {datetime.now().strftime('%d/%m/%Y')}"
        ws_e[f'B{start_row}'].fill = fill_verde
        ws_e[f'B{start_row}'].font = font_bianco_bold
        ws_e[f'B{start_row}'].alignment = center

    def scrivi_header(start_row):
        c0 = ws_e.cell(row=start_row, column=_EXPORT2_COL)
        c0.value = EXPORT2_HDR_RIF_TAB3
        c0.fill = fill_nero
        c0.font = font_bianco_bold
        c0.alignment = center
        header_vals = config_codice_interno_intestazioni(config).split(',')
        for i in range(1, 14):
            cella = ws_e.cell(row=start_row, column=_EXPORT2_COL + i)
            if i <= len(header_vals):
                cella.value = header_vals[i - 1].strip()
            cella.fill = fill_nero
            cella.font = font_bianco_bold
            cella.alignment = center

    def scrivi_righe(start_row, arrotonda=False):
        for i, etichetta in enumerate(RIGHE_TABELLA_EXPORT_2):
            r = start_row + i
            rif3 = RIFERIMENTO_TABELLA_3_EXPORT_2[i]
            ws_e.cell(row=r, column=_EXPORT2_COL).value = rif3
            ws_e.cell(row=r, column=_EXPORT2_COL + 1).value = etichetta
            if i == _EXPORT2_PATCHING_RIGA_IDX:
                for col_off, val in _EXPORT2_PATCHING_CAMPI:
                    ws_e.cell(row=r, column=_EXPORT2_COL + col_off).value = val
            if i < len(GG_ACQUISTATI_TABELLA_EXPORT_2):
                gg = GG_ACQUISTATI_TABELLA_EXPORT_2[i]
                ws_e.cell(row=r, column=_EXPORT2_COL_GG_ACQUISTATI).value = (
                    round(gg) if arrotonda else gg
                )
                ws_e.cell(row=r, column=_EXPORT2_COL_GG_ACQUISTATI).alignment = right_align
            rif_key = norm_ref_key(rif3)
            gg_cons = (
                lookup_somma_ref(somme_rif_tab3, rif_key)
                + lookup_somma_ref(somme_rif_tab4, rif_key)
            )
            j_val = round(gg_cons) if arrotonda else round(gg_cons, 2)
            ws_e.cell(row=r, column=_EXPORT2_COL_GG_CONSUMATI).value = j_val
            ws_e.cell(row=r, column=_EXPORT2_COL_GG_CONSUMATI).alignment = right_align
            if i < len(GG_ACQUISTATI_TABELLA_EXPORT_2):
                try:
                    i_num = float(str(
                        ws_e.cell(row=r, column=_EXPORT2_COL_GG_ACQUISTATI).value or 0
                    ).replace(',', '.'))
                    k_val = round(i_num - gg_cons) if arrotonda else round(i_num - gg_cons, 2)
                    ws_e.cell(row=r, column=_EXPORT2_COL_GG_CONSUMATI + 1).value = k_val
                except (ValueError, TypeError):
                    pass

    fill_pastello = PatternFill(fill_type="solid", fgColor="D9E1F2")
    dup_start_pre = 3 + n_righe + 5

    for r in range(1, dup_start_pre):
        for c in range(1, _EXPORT2_LAST_COL + 1):
            ws_e.cell(row=r, column=c).fill = fill_pastello

    for r in range(dup_start_pre, dup_start_pre + 2 + n_righe):
        ws_e.cell(row=r, column=_EXPORT2_COL).fill = fill_pastello
        ws_e.cell(row=r, column=_EXPORT2_LAST_COL).fill = fill_pastello

    scrivi_titolo(1)
    scrivi_header(2)
    scrivi_righe(3)

    riga_fine = 3 + n_righe
    dup_start = riga_fine + 5
    scrivi_titolo(dup_start)
    scrivi_header(dup_start + 1)
    scrivi_righe(dup_start + 2, arrotonda=True)

    if ws_export1 is not None:
        _copia_export1_in_export2_righe(ws_export1, ws_e, dup_start, n_righe)
        for src_row, idx in _EXPORT2_COPIA_DA_EXPORT1:
            if idx >= n_righe:
                continue
            for dest_row in (3 + idx, dup_start + 2 + idx):
                ws_e.cell(row=dest_row, column=_EXPORT2_COL_GG_ACQUISTATI).alignment = right_align
                try:
                    gg_cons = float(str(
                        ws_e.cell(row=dest_row, column=_EXPORT2_COL_GG_CONSUMATI).value or 0
                    ).replace(',', '.'))
                    i_num = float(str(
                        ws_e.cell(row=dest_row, column=_EXPORT2_COL_GG_ACQUISTATI).value or 0
                    ).replace(',', '.'))
                    arrotonda = dest_row >= dup_start + 2
                    k_val = round(i_num - gg_cons) if arrotonda else round(i_num - gg_cons, 2)
                    ws_e.cell(row=dest_row, column=_EXPORT2_COL_GG_CONSUMATI + 1).value = k_val
                except (ValueError, TypeError):
                    pass

# --- FOGLIO VERIFICA ---

def scrivi_foglio_verifica(wb, meta):
    """Foglio diagnostico: versione script, config e calcoli codice interno."""
    if 'VERIFICA' in wb.sheetnames:
        del wb['VERIFICA']
    ws = wb.create_sheet('VERIFICA')
    bold = Font(bold=True)
    r = 1
    for label, value in meta.get('header', []):
        ws.cell(row=r, column=1, value=label).font = bold
        ws.cell(row=r, column=2, value=value)
        r += 1
    prj_ignore_filtrate = meta.get('prj_ignore_filtrate', [])
    r += 1
    ws.cell(row=r, column=1, value='.prjIgnore — righe omesse in stampa').font = bold
    r += 1
    ws.cell(row=r, column=1, value='Tab').font = bold
    ws.cell(row=r, column=2, value='Voce').font = bold
    ws.cell(row=r, column=3, value='Nota').font = bold
    r += 1
    if prj_ignore_filtrate:
        for tab, voce, nota in prj_ignore_filtrate:
            ws.cell(row=r, column=1, value=tab)
            ws.cell(row=r, column=2, value=voce)
            if nota:
                ws.cell(row=r, column=3, value=nota)
            r += 1
    else:
        ws.cell(row=r, column=1, value='(nessuna voce in .prjIgnore o nessuna corrispondenza)')
        r += 1
    somme = meta.get('somme', {})
    if somme:
        r += 1
        ws.cell(row=r, column=1, value='Chiavi rif. grezze (gg)').font = bold
        ws.cell(row=r, column=2, value=str(somme.get('somme_rif_raw', {})))
        r += 1
        ws.cell(row=r, column=1, value='Chiavi escluse rif=0 (gg)').font = bold
        ws.cell(row=r, column=2, value=str(somme.get('somme_escluse_rif0', {})))
        r += 1
        ws.cell(row=r, column=1, value='Chiavi rif. codice interno (gg)').font = bold
        ws.cell(row=r, column=2, value=str(somme.get('somme_rif', {})))
        r += 1
        ws.cell(row=r, column=1, value='Chiavi sotto-rif. (gg)').font = bold
        ws.cell(row=r, column=2, value=str(somme.get('somme_sotto_rif', {})))
    r += 1
    ws.cell(row=r, column=1, value='Codice interno').font = bold
    ws.cell(row=r, column=2, value='ref_key').font = bold
    ws.cell(row=r, column=3, value='J calc (gg)').font = bold
    ws.cell(row=r, column=4, value='J Excel').font = bold
    ws.cell(row=r, column=5, value='rif (gg)').font = bold
    ws.cell(row=r, column=6, value='sotto (gg)').font = bold
    ws.cell(row=r, column=7, value='nota').font = bold
    r += 1
    ws_tab_ci = wb['Tabella di Export'] if 'Tabella di Export' in wb.sheetnames else None
    somme_rif = somme.get('somme_rif', {})
    somme_sotto = somme.get('somme_sotto_rif', {})
    for i, (codice_interno, ref_key, j_calc) in enumerate(meta.get('codice_interno_j', [])):
        row_excel = 3 + i
        j_excel = ''
        if ws_tab_ci is not None:
            j_excel = ws_tab_ci.cell(row=row_excel, column=10).value
        ws.cell(row=r, column=1, value=codice_interno)
        ws.cell(row=r, column=2, value=ref_key)
        ws.cell(row=r, column=3, value=round(j_calc, 2) if j_calc is not None else '')
        ws.cell(row=r, column=4, value=j_excel)
        ws.cell(row=r, column=5, value=lookup_somma_ref(somme_rif, ref_key) if ref_key else '')
        ws.cell(row=r, column=6, value=lookup_somma_ref(somme_sotto, ref_key) if ref_key else '')
        if ref_key and not lookup_somma_ref(somme_rif, ref_key) and not lookup_somma_ref(somme_sotto, ref_key):
            ws.cell(row=r, column=7, value='ref assente nel sorgente')
        r += 1

    coerenza_ab = meta.get('coerenza_ab_rif1') or {}
    r += 1
    ws.cell(row=r, column=1, value='Coerenza OPA / Rif. tabella 1 / Progetto').font = bold
    r += 1
    ws.cell(row=r, column=1, value='Codici rif. 1 distinti')
    ws.cell(row=r, column=2, value=coerenza_ab.get('n_codici_distinti', 0))
    r += 1
    ws.cell(row=r, column=1, value='Codici con discrepanza')
    ws.cell(row=r, column=2, value=coerenza_ab.get('n_codici_con_discrepanza', 0))
    righe_ab = coerenza_ab.get('righe') or []
    if righe_ab:
        r += 1
        ws.cell(row=r, column=1, value='Rif. tabella 1').font = bold
        ws.cell(row=r, column=2, value='OPA').font = bold
        ws.cell(row=r, column=3, value='Progetto').font = bold
        ws.cell(row=r, column=4, value='OPA atteso').font = bold
        ws.cell(row=r, column=5, value='Progetto atteso').font = bold
        ws.cell(row=r, column=6, value='Motivo').font = bold
        ws.cell(row=r, column=7, value='Righe Excel (foglio dati)').font = bold
        r += 1
        for row in righe_ab:
            ws.cell(row=r, column=1, value=row.get('rif1', ''))
            ws.cell(row=r, column=2, value=row.get('opa', ''))
            ws.cell(row=r, column=3, value=row.get('progetto', ''))
            ws.cell(row=r, column=4, value=row.get('opa_atteso', ''))
            ws.cell(row=r, column=5, value=row.get('progetto_atteso', ''))
            ws.cell(row=r, column=6, value=row.get('motivo', ''))
            ws.cell(row=r, column=7, value=row.get('righe_excel', ''))
            r += 1
    elif coerenza_ab.get('n_codici_distinti', 0):
        r += 1
        ws.cell(row=r, column=1, value='(nessuna discrepanza OPA/rif. tabella 1/progetto)')
        r += 1

    opa_rif_progetto = meta.get('opa_rif_progetto') or []
    r += 1
    ws.cell(row=r, column=1, value='Riepilogo OPA / Rif. tabella 1 / Progetto').font = bold
    r += 1
    if opa_rif_progetto:
        ws.cell(row=r, column=1, value='OPA').font = bold
        ws.cell(row=r, column=2, value='Rif. tabella 1').font = bold
        ws.cell(row=r, column=3, value='Progetto').font = bold
        r += 1
        for row in opa_rif_progetto:
            ws.cell(row=r, column=1, value=row.get('opa', ''))
            ws.cell(row=r, column=2, value=row.get('rif1', ''))
            ws.cell(row=r, column=3, value=row.get('progetto', ''))
            r += 1
    else:
        ws.cell(row=r, column=1, value='(nessuna combinazione)')
        r += 1

    autofit_columns(ws, scan_rows=r + 2)


def aggiungi_note(ws_p, ws_e, anno_corrente, start_w, end_w, rows_progetti, riga_tabella_ci, bold):
    """Aggiunge una nota sul filtro settimane attivo in fondo ai fogli progetti e Tabella di Export.

    La nota riporta l'intervallo di settimane e le date corrispondenti.

    Args:
        ws_p:           worksheet 'progetti'.
        ws_e:           worksheet 'Tabella di Export'.
        anno_corrente:  anno usato per calcolare le date.
        start_w:        prima settimana del filtro.
        end_w:          ultima settimana del filtro.
        rows_progetti:  lista righe progetto (per calcolare la posizione).
        riga_tabella_ci: ultima riga scritta nel foglio Tabella di Export.
        bold:           Font(bold=True).
    """
    d_s, d_e = get_date_range(anno_corrente, start_w, end_w)
    nota1 = "NOTA: Limiti settimane ATTIVATI:"
    nota2 = f"    Range: {start_w} - {end_w} [{d_s} - {d_e}]"
    n = len(rows_progetti)
    lr_p = _riga_note_progetti(n)
    for ws_t, lr_t in [(ws_p, lr_p), (ws_e, riga_tabella_ci)]:
        ws_t[f'A{lr_t + 2}'] = nota1
        ws_t[f'A{lr_t + 2}'].font = Font(italic=True)
        ws_t[f'A{lr_t + 3}'] = nota2
        ws_t[f'A{lr_t + 3}'].font = bold

# --- HELPER GRAFICI (HTML) ---

def _week_vline_indices(all_weeks):
    """Ritorna (cw_idx, me_idx_list): indice settimana corrente e lista indici fine mese."""
    from datetime import datetime as _dt
    _oggi = _dt.now()
    iso_y, iso_w = _oggi.year, _oggi.isocalendar()[1]

    def _canon_periodo(w):
        m = re.search(r'(\d{4}).*W(\d+)', str(w), re.IGNORECASE)
        if not m:
            return None
        return f"CY{m.group(1)}-W{int(m.group(2)):02d}"

    _weeks_canon = [_canon_periodo(w) for w in all_weeks]
    _cw_canon = f"CY{iso_y}-W{iso_w:02d}"
    try:
        _cw_idx = _weeks_canon.index(_cw_canon)
    except ValueError:
        _cw_idx = -1
    _me_idx = []
    for _i in range(len(_weeks_canon) - 1):
        _m1 = re.search(r'(\d{4}).*W(\d+)', str(all_weeks[_i]), re.IGNORECASE)
        _m2 = re.search(r'(\d{4}).*W(\d+)', str(all_weeks[_i + 1]), re.IGNORECASE)
        if _m1 and _m2:
            try:
                from datetime import datetime as _dt2
                _d1 = _dt2.fromisocalendar(int(_m1.group(1)), int(_m1.group(2)), 1)
                _d2 = _dt2.fromisocalendar(int(_m2.group(1)), int(_m2.group(2)), 1)
                if (_d1.year, _d1.month) != (_d2.year, _d2.month):
                    _me_idx.append(_i)
            except Exception:
                pass
    return _cw_idx, _me_idx


def _finestra_verso_settimana_corrente(all_weeks, cw_idx, max_settimane=6):
    """Timeline ordinata: fino a ``max_settimane`` periodi che terminano alla settimana corrente (indietro).

    Se ``cw_idx`` non è in timeline (nessuna corrispondenza col calendario odierno), usa le ultime
    ``max_settimane`` voci presenti nei dati.

    Returns:
        tuple (start_idx, lista_week_slice): indice globale di inizio e sottolista di ``all_weeks``.
    """
    n_tot = len(all_weeks)
    if n_tot == 0:
        return 0, []
    cap = min(max_settimane, n_tot)
    if 0 <= cw_idx < n_tot:
        start = max(0, cw_idx - (cap - 1))
        return start, all_weeks[start:cw_idx + 1]
    start = max(0, n_tot - cap)
    return start, all_weeks[start:]


def _etichetta_solo_num_settimana(periodo):
    """Estrae il solo numero settimana ISO (es. CY2026-W14 → 14) per l'asse categorie."""
    m = re.search(r'W(\d+)', str(periodo), re.IGNORECASE)
    return int(m.group(1)) if m else periodo


# --- GENERAZIONE HTML ---

def genera_html(df_dati_comp, rows_progetti, pivot_actual, pivot_estimated,
                pivot_role_est, df_per_calc, config, col_rif, col_role_name, col_actual,
                col_proj, col_period, col_estimated, file_output,
                codici_ignorati=None, progetti_ignorati=None):
    """Genera un file HTML navigabile con tabelle e grafici Chart.js.

    Il file ha lo stesso nome del file Excel con estensione .html e viene
    scritto nella stessa directory. Include barra laterale con indice, grafici
    RH/Intesa (inclusa finestra di sei settimane verso la corrente) e le altre
    viste a barre/linee del report.
    """
    html_path = os.path.splitext(file_output)[0] + '.html'
    now_str   = datetime.now().strftime('%d/%m/%Y %H:%M')
    titolo    = config.get('Intestazione5', 'Report Settimanale Risorse')

    df_dati = df_dati_comp.drop(columns=['sett_calc'], errors='ignore')

    def _f(v):
        try:    return round(float(v), 2)
        except: return v or ''

    # ── DataFrame progetti (solo stampa tabella; calcoli/grafici su rows_progetti) ─
    rows_progetti_tab = escludi_righe_progetti_ignorati(rows_progetti, progetti_ignorati)
    df_proj = pd.DataFrame([{
        'Contract Name': r['A'],
        'OPA Number':    r['B'],
        'Opportunity':   r['C'],
        'End Date':      r['D'],
        'Risc. PM':      _f(r['E']),
        'Risc. Cons.':   _f(r['F']),
        'Usati PM':      _f(r['G']),
        'Usati Cons.':   _f(r['H']),
        'Rem. PM':       _f(r['E'] - r['G']),
        'Rem. Cons.':    _f(r['F'] - r['H']),
        'Riferimento':   r['K'],
    } for r in rows_progetti_tab])

    # ── DataFrame tabella codice interno ─────────────────────────────────────
    df_ci = df_per_somme_codice_interno(df_per_calc, col_rif)
    df_ci_billable = df_per_detrazione_giornate(df_ci, col_role_name)
    somme_rif = {k: round(v, 2) for k, v in somme_giornate_dict(df_ci, col_rif, col_actual).items()}
    somme_rif_billable = {
        k: round(v, 2) for k, v in somme_giornate_dict(df_ci_billable, col_rif, col_actual).items()
    }
    somme_sotto_rif_html = {
        k: round(v, 2)
        for k, v in somme_giornate_dict(df_ci, COL_RIF_TABELLA_2, col_actual).items()
    }
    somme_sotto_rif_billable_html = {
        k: round(v, 2)
        for k, v in somme_giornate_dict(
            df_ci_billable, COL_RIF_TABELLA_2, col_actual
        ).items()
    }
    hdr_exp = [h.strip() for h in config_codice_interno_intestazioni(config).split(',')]
    righe_exp = []
    for _used_key, _codice, vals in iter_righe_codice_interno_config(config, codici_ignorati=codici_ignorati):
        ref_key = ref_key_riga_codice_interno(vals)
        gg = (
            lookup_somma_ref(somme_rif, ref_key) + lookup_somma_ref(somme_sotto_rif_html, ref_key)
        ) if ref_key else 0.0
        gg_billable = (
            lookup_somma_ref(somme_rif_billable, ref_key)
            + lookup_somma_ref(somme_sotto_rif_billable_html, ref_key)
        ) if ref_key else 0.0
        try:
            i_num = float(str(vals[8] if len(vals) > 8 else '0').replace(',', '.'))
            k_val = round(i_num - gg_billable, 2)
        except (ValueError, TypeError):
            k_val = ''
        while len(vals) < 9:
            vals.append('')
        righe_exp.append(vals[:9] + [round(gg, 2)] + [k_val])

    if righe_exp:
        nc     = max(len(r) for r in righe_exp)
        df_exp = pd.DataFrame(
            [r + [''] * (nc - len(r)) for r in righe_exp],
            columns=(hdr_exp + [''] * nc)[:nc]
        )
    else:
        df_exp = pd.DataFrame()

    pv_ruoli_est = prepara_pivot_dettaglio_ruoli(
        pivot_role_est, df_per_calc, col_proj, col_role_name)
    pv_ruoli_act = prepara_pivot_dettaglio_ruoli(
        pivot_actual, df_per_calc, col_proj, col_role_name)
    pv_ruoli, mismatch_ruoli = applica_regola_est_actual_dettaglio_ruoli(
        pv_ruoli_est, pv_ruoli_act)
    pivot_actual_riep = filtra_pivot_senza_totale_zero(pivot_actual)

    _oggi_h = datetime.now()
    _cw_canon_html = f"CY{_oggi_h.year}-W{_oggi_h.isocalendar()[1]:02d}"

    def _week_highlight_col_idx(df_in):
        if df_in is None or df_in.empty:
            return None
        for j, col in enumerate(df_in.columns):
            m = re.search(r'(\d{4}).*W(\d+)', str(col), re.IGNORECASE)
            if m and f"CY{m.group(1)}-W{int(m.group(2)):02d}" == _cw_canon_html:
                return j
        return None

    hi_week_actual = _week_highlight_col_idx(pivot_actual)
    hi_week_estimated = _week_highlight_col_idx(pivot_estimated)
    hi_week_ruoli = _week_highlight_col_idx(pv_ruoli)

    # ── Dati grafici ─────────────────────────────────────────────────────────
    actual_pp    = df_per_calc.groupby(col_proj)[col_actual].sum() / 8.0
    estimated_pp = df_per_calc.groupby(col_proj)[col_estimated].sum() / 8.0
    progetti_list = list(actual_pp.index)

    def _sort_key(s):
        m = re.search(r'(\d{4}).*W(\d+)', str(s), re.IGNORECASE)
        return (int(m.group(1)), int(m.group(2))) if m else (0, 0)

    trend_actual = df_per_calc.groupby(col_period)[col_actual].sum() / 8.0
    trend_estimated = df_per_calc.groupby(col_period)[col_estimated].sum() / 8.0
    trend_weeks = sorted(
        set(trend_actual.index) | set(trend_estimated.index),
        key=_sort_key,
    )

    risorse_s = (
        df_per_calc[df_per_calc['Nome risorsa'].astype(str).str.strip().ne('') &
                    df_per_calc['Nome risorsa'].notna()]
        .groupby('Nome risorsa')[col_actual].sum() / 8.0
    ).sort_values(ascending=False).head(10)

    # ── Time-series giornate rimaste (grafici RH/Intesa HTML) ─────────────────
    all_weeks_ts = sorted(df_per_calc[col_period].dropna().unique(), key=_sort_key)
    nwt = len(all_weeks_ts)
    week_to_idx = {w: i for i, w in enumerate(all_weeks_ts)}
    _cw_idx, _me_idx_html = _week_vline_indices(all_weeks_ts)

    df_per_calc_billable = df_per_detrazione_giornate(df_per_calc, col_role_name)
    rh_pivot_ts = (
        df_per_calc_billable.groupby([col_proj, col_period])[col_actual]
        .sum().unstack(fill_value=0)
        .reindex(columns=all_weeks_ts, fill_value=0)
        / 8.0
    ).cumsum(axis=1)

    rh_series = []
    for row in rows_progetti:
        proj = row['A']
        sub = df_per_calc[df_per_calc[col_proj] == proj]
        if sub.empty:
            continue
        idxs = sorted(
            week_to_idx[w] for w in sub[col_period].dropna().unique() if w in week_to_idx)
        if not idxs:
            continue
        first_i, last_i = idxs[0], idxs[-1]
        total_red = float(row['E'] or 0) + float(row['F'] or 0)
        ser_data = []
        for wi, w in enumerate(all_weeks_ts):
            eff_last = min(last_i, _cw_idx) if 0 <= _cw_idx < nwt else last_i
            if wi < first_i or wi > eff_last:
                ser_data.append(None)
            else:
                cum = float(rh_pivot_ts.loc[proj, w]) if proj in rh_pivot_ts.index else 0.0
                ser_data.append(round(total_red - cum, 2))
        rh_series.append({'label': proj, 'data': ser_data})

    rh_week_lbl = [_etichetta_solo_num_settimana(w) for w in all_weeks_ts]

    _me_pos = []
    for _i in range(len(all_weeks_ts) - 1):
        _m1 = re.search(r'(\d{4}).*W(\d+)', str(all_weeks_ts[_i]), re.IGNORECASE)
        _m2 = re.search(r'(\d{4}).*W(\d+)', str(all_weeks_ts[_i + 1]), re.IGNORECASE)
        if _m1 and _m2:
            try:
                _d1 = datetime.fromisocalendar(int(_m1.group(1)), int(_m1.group(2)), 1)
                _d2 = datetime.fromisocalendar(int(_m2.group(1)), int(_m2.group(2)), 1)
                if (_d1.year, _d1.month) != (_d2.year, _d2.month):
                    if _cw_idx < 0 or _i < _cw_idx:
                        _me_pos.append(_i + 0.5)
            except Exception:
                pass

    col_sotto_rif_ts = COL_RIF_TABELLA_2
    col_f_ci_hdr = hdr_exp[5].strip() if len(hdr_exp) > 5 else 'Ref. ISP'
    voci_cfg_html = []
    for _used_key, _codice, _v in iter_righe_codice_interno_config(config):
        if not _v or _v[0] == '-':
            continue
        _desc = _v[2] if len(_v) > 2 and _v[2] else _v[0]
        _rk = ref_key_riga_codice_interno(_v)
        _ref_isp_col_f = _v[5] if len(_v) > 5 else ''
        try:
            _acq = float(_v[8] if len(_v) > 8 else '0')
        except (ValueError, TypeError):
            _acq = 0.0
        voci_cfg_html.append((_desc, _rk, _acq, _ref_isp_col_f))

    def _weekly_html(ref_key):
        mask = (
            (df_per_calc_billable[col_rif].astype(str).str.strip() == ref_key) |
            (df_per_calc_billable[col_sotto_rif_ts].astype(str).str.strip() == ref_key)
        )
        return df_per_calc_billable[mask].groupby(col_period)[col_actual].sum() / 8.0

    cumsum_voci_html = {}
    for _, ref_key, _, _ in voci_cfg_html:
        wc = _weekly_html(ref_key)
        cum = 0.0
        cs = {}
        for w in all_weeks_ts:
            cum += float(wc.get(w, 0.0))
            cs[w] = cum
        cumsum_voci_html[ref_key] = cs

    intesa_series = []
    for desc, ref_key, acq, ref_isp_f in voci_cfg_html:
        mask = (
            (df_per_calc[col_rif].astype(str).str.strip() == ref_key) |
            (df_per_calc[col_sotto_rif_ts].astype(str).str.strip() == ref_key)
        )
        sub = df_per_calc[mask]
        if sub.empty:
            continue
        idxs = sorted(
            week_to_idx[w] for w in sub[col_period].dropna().unique() if w in week_to_idx)
        if not idxs:
            continue
        first_i, last_i = idxs[0], idxs[-1]
        ser_data = []
        for wi, w in enumerate(all_weeks_ts):
            eff_last = min(last_i, _cw_idx) if 0 <= _cw_idx < nwt else last_i
            if wi < first_i or wi > eff_last:
                ser_data.append(None)
            else:
                rim = round(acq - cumsum_voci_html[ref_key].get(w, 0.0), 2)
                ser_data.append(rim)
        ref_isp_txt = str(ref_isp_f).strip() if ref_isp_f is not None else ''
        chart_lbl = (
            [desc, f'{col_f_ci_hdr}: {ref_isp_txt}']
            if ref_isp_txt else desc)
        intesa_series.append({'label': chart_lbl, 'data': ser_data})

    intesa_week_lbl = [_etichetta_solo_num_settimana(w) for w in all_weeks_ts]

    hist_start_idx, hist_slice_weeks = _finestra_verso_settimana_corrente(
        all_weeks_ts, _cw_idx, max_settimane=6)
    hist_n = len(hist_slice_weeks)

    rh_zoom_series = [
        {'label': s['label'], 'data': s['data'][hist_start_idx:hist_start_idx + hist_n]}
        for s in rh_series
    ]
    int_zoom_series = [
        {'label': s['label'], 'data': s['data'][hist_start_idx:hist_start_idx + hist_n]}
        for s in intesa_series
    ]
    zoom_week_lbl = [_etichetta_solo_num_settimana(w) for w in hist_slice_weeks]

    rh_zoom_cw_local = -1
    if hist_n and 0 <= _cw_idx < nwt and hist_start_idx <= _cw_idx:
        rh_zoom_cw_local = _cw_idx - hist_start_idx

    rh_zoom_month = []
    for _mi in _me_idx_html:
        if hist_start_idx <= _mi < hist_start_idx + hist_n - 1 and (_cw_idx < 0 or _mi < _cw_idx):
            rh_zoom_month.append((_mi - hist_start_idx) + 0.5)

    def _y_cap(series_list):
        m = 10.0
        for s in series_list:
            for v in s['data']:
                if v is not None:
                    m = max(m, float(v))
        return round(max(m * 1.1, 1.0), 2)

    rh_y_max = _y_cap(rh_series)
    rh_z_max = _y_cap(rh_zoom_series) if rh_zoom_series else 10.0
    in_y_max = _y_cap(intesa_series)
    in_z_max = _y_cap(int_zoom_series) if int_zoom_series else 10.0

    chart_data = {
        'ae': {
            'labels':    progetti_list,
            'actual':    [round(float(actual_pp[p]), 2) for p in progetti_list],
            'estimated': [round(float(estimated_pp.get(p, 0.0)), 2) for p in progetti_list],
        },
        'trend': {
            'labels': [str(w) for w in trend_weeks],
            'actual': [round(float(trend_actual.get(w, 0.0)), 2) for w in trend_weeks],
            'estimated': [round(float(trend_estimated.get(w, 0.0)), 2) for w in trend_weeks],
        },
        'risorse': {
            'labels': list(risorse_s.index),
            'values': [round(float(v), 2) for v in risorse_s.values],
        },
        'contratti': {
            'labels':     [r['A'] for r in rows_progetti],
            'risc_pm':    [float(r['E'] or 0) for r in rows_progetti],
            'risc_cons':  [float(r['F'] or 0) for r in rows_progetti],
            'usati_pm':   [float(r['G'] or 0) for r in rows_progetti],
            'usati_cons': [float(r['H'] or 0) for r in rows_progetti],
        },
        'rh': {
            'weeks': rh_week_lbl,
            'series': rh_series,
            'y_max': rh_y_max,
        },
        'rh_zoom': {
            'weeks': zoom_week_lbl,
            'series': rh_zoom_series,
            'y_max': rh_z_max,
            'cw_local': rh_zoom_cw_local,
            'month_lines': rh_zoom_month,
        },
        'intesa': {
            'weeks': intesa_week_lbl,
            'series': intesa_series,
            'y_max': in_y_max,
        },
        'intesa_zoom': {
            'weeks': zoom_week_lbl,
            'series': int_zoom_series,
            'y_max': in_z_max,
            'cw_local': rh_zoom_cw_local,
            'month_lines': rh_zoom_month,
        },
        'meta': {
            'current_week_idx':    _cw_idx,
            'month_end_positions': _me_pos,
        },
    }
    chart_json = json.dumps(chart_data, ensure_ascii=False)

    # ── CSS ─────────────────────────────────────────────────────────────────
    css = """
:root{--pri:#1a56db;--pri-l:#dbeafe;--pri-d:#1e40af;--sid:#0f172a;
  --bg:#f1f5f9;--srf:#fff;--brd:#e2e8f0;--txt:#1e293b;--mut:#64748b}
*,::before,::after{box-sizing:border-box;margin:0;padding:0}
html{scroll-behavior:smooth}
body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;
  background:var(--bg);color:var(--txt);display:flex;min-height:100vh;font-size:14px}
.sidebar{width:215px;min-width:215px;background:var(--sid);padding:1.25rem 1rem;
  position:sticky;top:0;height:100vh;overflow-y:auto;
  display:flex;flex-direction:column;gap:1.25rem}
.sb-title{color:#fff;font-size:.9rem;font-weight:700;padding-bottom:.875rem;
  border-bottom:1px solid rgba(255,255,255,.1)}
.sb-meta{color:#475569;font-size:.73rem;line-height:1.65}
.nav-list{list-style:none;display:flex;flex-direction:column;gap:1px}
.nav-sep{color:#374151;font-size:.65rem;font-weight:700;letter-spacing:.09em;
  text-transform:uppercase;padding:.75rem .5rem .2rem;margin-top:.25rem}
.nav-list a{color:#94a3b8;text-decoration:none;display:block;padding:.37rem .65rem;
  border-radius:4px;font-size:.83rem;transition:background .15s,color .15s}
.nav-list a:hover{background:rgba(255,255,255,.08);color:#e2e8f0}
.nav-list a.sub{padding-left:1.15rem;font-size:.79rem;color:#64748b}
.nav-list a.sub:hover{color:#94a3b8}
.nav-list a.subchart{padding-left:1.65rem;font-size:.77rem;color:#64748b}
.nav-list a.subchart:hover{color:#94a3b8}
main{flex:1;padding:1.75rem 2rem;overflow-x:hidden;min-width:0}
.pg-hdr{margin-bottom:1.75rem}
.pg-hdr h1{font-size:1.45rem;font-weight:700;color:var(--pri-d);margin-bottom:.3rem}
.pg-hdr p{color:var(--mut);font-size:.82rem}
.sec{background:var(--srf);border-radius:8px;
  box-shadow:0 1px 4px rgba(0,0,0,.09);margin-bottom:1.75rem;overflow:hidden}
.sec-hdr{background:var(--pri);color:#fff;padding:.7rem 1.2rem;
  display:flex;align-items:center;justify-content:space-between}
.sec-hdr h2{font-size:.95rem;font-weight:600;letter-spacing:.01em}
.badge{background:rgba(255,255,255,.22);border-radius:20px;
  padding:.1rem .55rem;font-size:.72rem}
.sub-sec{padding:.875rem 1.2rem;border-bottom:1px solid var(--brd)}
.sub-sec:last-child{border-bottom:none}
.sub-sec h3{font-size:.85rem;font-weight:600;color:var(--pri-d);margin-bottom:.65rem;
  display:flex;align-items:center;gap:.45rem}
.sub-sec h3::before{content:'';display:inline-block;width:3px;height:.9em;
  background:var(--pri);border-radius:2px}
.tbl-wrap{overflow:auto;max-height:520px;border-top:1px solid var(--brd)}
table{border-collapse:collapse;width:100%;font-size:.8rem}
thead th{background:var(--pri-l);color:var(--pri-d);font-weight:600;padding:.5rem .72rem;
  text-align:left;white-space:nowrap;position:sticky;top:0;
  border-bottom:2px solid var(--pri);z-index:1}
tbody tr:nth-child(even){background:#f8fafc}
tbody tr:hover{background:#eff6ff}
td{padding:.38rem .72rem;border-bottom:1px solid var(--brd);white-space:nowrap}
td.num{text-align:right;font-variant-numeric:tabular-nums;color:#1e3a8a}
.tbl-week-highlight th.week-curr,.tbl-week-highlight td.week-curr{background:#c6efce !important}
tr.sep-progetto td{height:0;padding:0 !important;line-height:0;border-top:3px solid #dc2626;
  background:linear-gradient(transparent,#fee2e2);vertical-align:middle}
tr.sep-progetto{background:transparent !important}
tr.sep-progetto:hover{background:transparent !important}
.tbl-export-style thead th{background:#000 !important;color:#fff !important;
  border-bottom:2px solid #333}
.tbl-riepilogo-title{background:#006400;color:#fff;padding:.45rem .72rem;font-size:.85rem;
  font-weight:600;border-radius:4px 4px 0 0;margin-bottom:0;display:block}
.proj-legend{margin-top:1rem;padding:.75rem 1rem;background:#f8fafc;border:1px solid var(--brd);
  border-radius:6px;font-size:.78rem;max-width:42rem}
.proj-legend h4{margin:0 0 .5rem;font-size:.82rem;color:var(--pri-d)}
.proj-legend ul{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:.35rem}
.proj-legend li{display:block}
.proj-legend .swatch{display:inline-block;padding:.25rem .55rem;border:1px solid #999;
  border-radius:2px}
.row-count{padding:.35rem 1.2rem;font-size:.72rem;color:var(--mut);
  border-top:1px solid var(--brd);background:#f8fafc}
.empty{padding:1.25rem;color:var(--mut);font-style:italic}
.charts-grid{display:grid;grid-template-columns:1fr 1fr;gap:1.25rem;padding:1.25rem}
.chart-card{background:#f8fafc;border-radius:6px;padding:1rem;border:1px solid var(--brd)}
.chart-card h3{font-size:.82rem;font-weight:600;color:var(--pri-d);margin-bottom:.75rem;
  display:flex;align-items:center;gap:.45rem}
.chart-card h3::before{content:'';display:inline-block;width:3px;height:.9em;
  background:var(--pri);border-radius:2px}
.btt{position:fixed;bottom:1.25rem;right:1.25rem;background:var(--pri);color:#fff;
  border:none;border-radius:50%;width:2.25rem;height:2.25rem;font-size:1.1rem;
  cursor:pointer;box-shadow:0 2px 8px rgba(0,0,0,.25);transition:background .15s;
  display:flex;align-items:center;justify-content:center}
.btt:hover{background:var(--pri-d)}
"""

    # ── Helper: DataFrame → tabella HTML ────────────────────────────────────
    def _cell(val, week_highlight=False, multiline=False, bg=None):
        style_attr = ''
        if bg:
            style_attr = f' style="background:#{_PROJETTI_FILL[bg]}"'
        wc = ' week-curr' if week_highlight else ''
        if pd.isna(val):
            if week_highlight:
                return f'<td class="{wc.strip()}"{style_attr}></td>'
            return f'<td{style_attr}></td>'
        if isinstance(val, float):
            cls = 'num' + wc
            return f'<td class="{cls.strip()}"{style_attr}>{val:,.2f}</td>'
        esc = str(val).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        if multiline:
            esc = esc.replace('\n', '<br>')
        if week_highlight:
            return f'<td class="week-curr"{style_attr}>{esc}</td>'
        return f'<td{style_attr}>{esc}</td>'

    def _multiline_col_indices(df):
        return {j for j, c in enumerate(df.columns) if str(c) in ('Resource: Full Name', 'Commento')}

    def _tbl(df, highlight_week_col_idx=None, export_style=False):
        if df is None or df.empty:
            return '<p class="empty">Nessun dato disponibile.</p>'
        tbl_cls_parts = []
        if highlight_week_col_idx is not None:
            tbl_cls_parts.append('tbl-week-highlight')
        if export_style:
            tbl_cls_parts.append('tbl-export-style')
        tbl_cls = ' '.join(tbl_cls_parts)
        t_open = f'<table class="{tbl_cls}">' if tbl_cls else '<table>'
        multiline_cols = _multiline_col_indices(df)
        out = [f'<div class="tbl-wrap">{t_open}<thead><tr>']
        for j, col in enumerate(df.columns):
            wh = highlight_week_col_idx is not None and j == highlight_week_col_idx
            th_cls = ' class="week-curr"' if wh else ''
            esc_h = str(col).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            out.append(f'<th{th_cls}>{esc_h}</th>')
        out.append('</tr></thead><tbody>')
        for _, row in df.iterrows():
            out.append('<tr>')
            for j, v in enumerate(row):
                out.append(_cell(v, week_highlight=(
                    highlight_week_col_idx is not None and j == highlight_week_col_idx),
                    multiline=(j in multiline_cols)))
            out.append('</tr>')
        out.append(f'</tbody></table></div>')
        out.append(f'<p class="row-count">{len(df):,} record</p>')
        return ''.join(out)

    _COLS_END_DATE = frozenset({'Contract Name', 'OPA Number', 'Opportunity', 'End Date'})

    def _tbl_progetti(df):
        if df is None or df.empty:
            return '<p class="empty">Nessun dato disponibile.</p>'
        oggi_html = datetime.now().date()
        out = ['<div class="tbl-wrap"><table><thead><tr>']
        for col in df.columns:
            esc_h = str(col).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            out.append(f'<th>{esc_h}</th>')
        out.append('</tr></thead><tbody>')
        for _, row in df.iterrows():
            end_date = _parse_end_date_progetto(row.get('End Date'))
            rem_i = row.get('Rem. PM', 0)
            rem_j = row.get('Rem. Cons.', 0)
            stato_ad, stato_i, stato_j = _applica_colori_progetto(
                end_date, rem_i, rem_j, oggi_html)
            out.append('<tr>')
            for col_name, v in row.items():
                bg = None
                if col_name in _COLS_END_DATE and stato_ad:
                    bg = stato_ad
                elif col_name == 'Rem. PM':
                    bg = stato_i
                elif col_name == 'Rem. Cons.':
                    bg = stato_j
                out.append(_cell(v, bg=bg))
            out.append('</tr>')
        out.append('</tbody></table></div>')
        out.append(f'<p class="row-count">{len(df):,} record</p>')
        return ''.join(out)

    def _legenda_progetti_html():
        return (
            '<div class="proj-legend">'
            '<h4>Legenda colori</h4>'
            '<ul>'
            '<li><span class="swatch" style="background:#e8e8e8">End Date scaduta (col. A–D)</span></li>'
            '<li><span class="swatch" style="background:#ffebee">End Date entro 1 mese (col. A–D)</span></li>'
            '<li><span class="swatch" style="background:#fffde7">End Date entro 2 mesi (col. A–D)</span></li>'
            '<li><span class="swatch" style="background:#ffebee">Rem. PM &lt; 5 / Rem. Cons. &lt; 10</span></li>'
            '<li><span class="swatch" style="background:#fffde7">Rem. PM &lt; 40 / Rem. Cons. &lt; 80</span></li>'
            '</ul></div>'
        )

    def _tbl_dettaglio_ruoli(df, highlight_week_col_idx=None, mismatch_df=None):
        if df is None or df.empty:
            return '<p class="empty">Nessun dato disponibile.</p>'
        tbl_cls = 'tbl-week-highlight' if highlight_week_col_idx is not None else ''
        t_open = f'<table class="{tbl_cls}">' if tbl_cls else '<table>'
        out = [f'<div class="tbl-wrap">{t_open}<thead><tr>']
        for j, col in enumerate(df.columns):
            wh = highlight_week_col_idx is not None and j == highlight_week_col_idx
            th_cls = ' class="week-curr"' if wh else ''
            esc_h = str(col).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            out.append(f'<th{th_cls}>{esc_h}</th>')
        out.append('</tr></thead><tbody>')
        ncols = len(df.columns)
        rows_iter = list(df.iterrows())
        multiline_cols = _multiline_col_indices(df)
        for i, (_, row) in enumerate(rows_iter):
            out.append('<tr>')
            for j, v in enumerate(row):
                bg = None
                if mismatch_df is not None and j < len(mismatch_df.columns):
                    col_name = df.columns[j]
                    if col_name in mismatch_df.columns and bool(mismatch_df.iloc[i][col_name]):
                        bg = 'light_yellow'
                out.append(_cell(v, week_highlight=(
                    highlight_week_col_idx is not None and j == highlight_week_col_idx),
                    multiline=(j in multiline_cols), bg=bg))
            out.append('</tr>')
            if i + 1 < len(rows_iter):
                cur_p = row.iloc[0]
                nxt_p = rows_iter[i + 1][1].iloc[0]
                if _norm_proj_cell(cur_p) != _norm_proj_cell(nxt_p):
                    out.append(
                        f'<tr class="sep-progetto"><td colspan="{ncols}"></td></tr>')
        out.append(f'</tbody></table></div>')
        out.append(f'<p class="row-count">{len(df):,} record</p>')
        return ''.join(out)

    def _norm_proj_cell(v):
        if pd.isna(v):
            return ''
        return str(v).strip()

    # ── Sezioni ─────────────────────────────────────────────────────────────
    sec_dati = f"""
<section class="sec" id="dati">
  <div class="sec-hdr"><h2>Dati</h2><span class="badge">{len(df_dati):,} righe</span></div>
  <div class="sub-sec">{_tbl(df_dati)}</div>
</section>"""

    sec_proj = f"""
<section class="sec" id="progetti">
  <div class="sec-hdr"><h2>Progetti</h2><span class="badge">{len(df_proj)} contratti</span></div>
  <div class="sub-sec">{_tbl_progetti(df_proj)}{_legenda_progetti_html()}</div>
</section>"""

    sec_riep = f"""
<section class="sec" id="riepilogo">
  <div class="sec-hdr"><h2>Riepilogo Settimanale</h2></div>
  <div class="sub-sec" id="actual">
    <h3 class="tbl-riepilogo-title">Actual Hours (Giornate)</h3>
    {_tbl(pivot_actual_riep, hi_week_actual, export_style=True)}
  </div>
  <div class="sub-sec" id="estimated">
    <h3 class="tbl-riepilogo-title">Estimated Hours (Giornate)</h3>
    {_tbl(pivot_estimated, hi_week_estimated, export_style=True)}
  </div>
</section>"""

    sec_ruoli = f"""
<section class="sec" id="dettaglio-ruoli">
  <div class="sec-hdr"><h2>Dettaglio Ruoli</h2></div>
  <div class="sub-sec">{_tbl_dettaglio_ruoli(pv_ruoli, hi_week_ruoli, mismatch_ruoli)}</div>
</section>"""

    exp_title = config_codice_interno_titolo(config) or 'Tabella di Export'
    sec_exp = f"""
<section class="sec" id="codice-interno">
  <div class="sec-hdr"><h2>Tabella di Export</h2></div>
  <div class="sub-sec">
    <h3>{exp_title}</h3>
    {_tbl(df_exp)}
  </div>
</section>"""

    sec_grafici = """
<section class="sec" id="grafici">
  <div class="sec-hdr"><h2>Grafici</h2></div>
  <div class="charts-grid">
    <div class="chart-card">
      <h3>Actual vs Estimated per Progetto (giornate)</h3>
      <canvas id="chart-ae"></canvas>
    </div>
    <div class="chart-card">
      <h3>Trend Settimanale Giornate Actual/Estimated</h3>
      <canvas id="chart-trend"></canvas>
    </div>
    <div class="chart-card">
      <h3>Top Risorse per Giornate Actual</h3>
      <canvas id="chart-risorse"></canvas>
    </div>
    <div class="chart-card">
      <h3>Stato Contratti: Riscattati vs Utilizzati</h3>
      <canvas id="chart-contratti"></canvas>
    </div>
  </div>
</section>"""

    sec_grafici_rh = """
<section class="sec" id="grafici-rh">
  <div class="sec-hdr"><h2>Grafici RH</h2></div>
  <div class="sub-sec charts-grid">
    <div class="chart-card">
      <h3>Giorni rimasti per contratto nel tempo</h3>
      <canvas id="chart-rh-rim"></canvas>
    </div>
    <div class="chart-card">
      <h3>Sei settimane verso la corrente</h3>
      <canvas id="chart-rh-zoom"></canvas>
    </div>
  </div>
</section>"""

    sec_grafici_intesa = """
<section class="sec" id="grafici-intesa">
  <div class="sec-hdr"><h2>Grafici Intesa</h2></div>
  <div class="sub-sec charts-grid">
    <div class="chart-card">
      <h3>Giorni rimasti per voce nel tempo</h3>
      <canvas id="chart-intesa-rim"></canvas>
    </div>
    <div class="chart-card">
      <h3>Sei settimane verso la corrente</h3>
      <canvas id="chart-intesa-zoom"></canvas>
    </div>
  </div>
</section>"""

    # ── Navigazione laterale ─────────────────────────────────────────────────
    nav = f"""<nav class="sidebar">
  <div class="sb-title">Report Risorse</div>
  <div class="sb-meta">Generato il<br>{now_str}</div>
  <ul class="nav-list">
    <li class="nav-sep">Indice</li>
    <li><a href="#dati">Dati</a></li>
    <li><a href="#progetti">Progetti</a></li>
    <li><a href="#riepilogo">Riepilogo Settimanale</a></li>
    <li><a href="#actual" class="sub">&#x2937; Actual</a></li>
    <li><a href="#estimated" class="sub">&#x2937; Estimated</a></li>
    <li><a href="#dettaglio-ruoli">Dettaglio Ruoli</a></li>
    <li><a href="#codice-interno">Codice interno</a></li>
    <li><a href="#grafici">Grafici</a></li>
    <li><a href="#grafici-rh" class="subchart">Grafici RH</a></li>
    <li><a href="#grafici-intesa" class="subchart">Grafici Intesa</a></li>
  </ul>
</nav>"""

    # ── Script Chart.js (stringa normale, non f-string, per evitare escaping) ─
    js_data = f"const D = {chart_json};"
    chart_script = (
        '<script src="https://cdn.jsdelivr.net/npm/chart.js@4/dist/chart.umd.min.js"></script>\n'
        '<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-annotation@3/dist/chartjs-plugin-annotation.min.js"></script>\n'
        '<script>\n'
        '(function(){\n'
        + js_data + '\n'
        'const PAL=["#1a56db","#f59e0b","#10b981","#ef4444","#8b5cf6","#06b6d4","#f97316"];\n'
        '\n'
        'new Chart(document.getElementById("chart-ae"),{\n'
        '  type:"bar",\n'
        '  data:{labels:D.ae.labels,datasets:[\n'
        '    {label:"Actual",    data:D.ae.actual,    backgroundColor:"#1a56db"},\n'
        '    {label:"Estimated", data:D.ae.estimated, backgroundColor:"#f59e0b"}\n'
        '  ]},\n'
        '  options:{responsive:true,plugins:{legend:{position:"top"}},\n'
        '    scales:{x:{ticks:{maxRotation:45}},y:{beginAtZero:true}}}\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-trend"),{\n'
        '  type:"line",\n'
        '  data:{labels:D.trend.labels,datasets:[\n'
        '    {label:"Giornate Actual",data:D.trend.actual,\n'
        '     borderColor:"#1a56db",backgroundColor:"rgba(26,86,219,0.12)",\n'
        '     fill:true,tension:0.3,pointRadius:3},\n'
        '    {label:"Giornate Estimated",data:D.trend.estimated,\n'
        '     borderColor:"#f59e0b",backgroundColor:"rgba(245,158,11,0.12)",\n'
        '     fill:true,tension:0.3,pointRadius:3}\n'
        '  ]},\n'
        '  options:{responsive:true,plugins:{legend:{position:"top"}},\n'
        '    scales:{x:{ticks:{maxRotation:45}},y:{beginAtZero:true}}}\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-risorse"),{\n'
        '  type:"bar",\n'
        '  data:{labels:D.risorse.labels,datasets:[{\n'
        '    label:"Giornate",data:D.risorse.values,\n'
        '    backgroundColor:D.risorse.labels.map(function(_,i){return PAL[i%PAL.length];})\n'
        '  }]},\n'
        '  options:{indexAxis:"y",responsive:true,plugins:{legend:{display:false}},\n'
        '    scales:{x:{beginAtZero:true}}}\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-contratti"),{\n'
        '  type:"bar",\n'
        '  data:{labels:D.contratti.labels,datasets:[\n'
        '    {label:"Risc. PM",    data:D.contratti.risc_pm,    backgroundColor:"#1a56db",stack:"r"},\n'
        '    {label:"Risc. Cons.", data:D.contratti.risc_cons,  backgroundColor:"#93c5fd",stack:"r"},\n'
        '    {label:"Usati PM",    data:D.contratti.usati_pm,   backgroundColor:"#f59e0b",stack:"u"},\n'
        '    {label:"Usati Cons.", data:D.contratti.usati_cons, backgroundColor:"#fcd34d",stack:"u"}\n'
        '  ]},\n'
        '  options:{responsive:true,plugins:{legend:{position:"top"}},\n'
        '    scales:{x:{ticks:{maxRotation:45}},y:{beginAtZero:true,stacked:true}}}\n'
        '});\n'
        '\n'
        'const LINE_PAL=["#1a56db","#f59e0b","#10b981","#ef4444","#8b5cf6","#06b6d4","#f97316","#84cc16","#ec4899","#78716c"];\n'
        'function makeAnnotations(){\n'
        '  var a={};\n'
        '  if(D.meta.current_week_idx>=0){\n'
        '    a.cw={type:"line",scaleID:"x",value:D.meta.current_week_idx,\n'
        '      borderColor:"rgb(220,38,38)",borderWidth:2};\n'
        '  }\n'
        '  (D.meta.month_end_positions||[]).forEach(function(p,i){\n'
        '    a["me"+i]={type:"line",scaleID:"x",value:p,\n'
        '      borderColor:"rgb(0,0,0)",borderWidth:1};\n'
        '  });\n'
        '  return a;\n'
        '}\n'
        'function makeZoomAnnotations(Z){\n'
        '  var a={};\n'
        '  if(Z&&Z.cw_local>=0){\n'
        '    a.zcw={type:"line",scaleID:"x",value:Z.cw_local,borderColor:"rgb(220,38,38)",borderWidth:2};\n'
        '  }\n'
        '  (Z&&Z.month_lines||[]).forEach(function(p,i){\n'
        '    a["zm"+i]={type:"line",scaleID:"x",value:p,borderColor:"rgb(0,0,0)",borderWidth:1};\n'
        '  });\n'
        '  return a;\n'
        '}\n'
        'function rimastiOpts(yMax, ann, legendSmall){\n'
        '  var mx=(typeof yMax==="number"&&!isNaN(yMax))?yMax:10;\n'
        '  var legendCfg={position:"top"};\n'
        '  if(legendSmall){\n'
        '    legendCfg.labels={font:{size:9,lineHeight:1.15},padding:10};\n'
        '  }\n'
        '  return {\n'
        '    responsive:true,\n'
        '    interaction:{mode:"index",intersect:false},\n'
        '    plugins:{legend:legendCfg,annotation:{annotations:ann}},\n'
        '    scales:{\n'
        '      x:{ticks:{maxRotation:0,autoSkip:true,font:{size:11}}},\n'
        '      y:{beginAtZero:true,max:mx,ticks:{precision:0,maxTicksLimit:12}}\n'
        '    },\n'
        '    elements:{line:{spanGaps:false,tension:0},point:{radius:3,hitRadius:6}}\n'
        '  };\n'
        '}\n'
        '\n'
        'new Chart(document.getElementById("chart-rh-rim"),{\n'
        '  type:"line",\n'
        '  data:{\n'
        '    labels:D.rh.weeks,\n'
        '    datasets:(D.rh.series||[]).map(function(s,i){\n'
        '      return {label:s.label,data:s.data,\n'
        '        borderColor:LINE_PAL[i%LINE_PAL.length],\n'
        '        backgroundColor:"transparent",fill:false,spanGaps:false,tension:0,pointRadius:3};\n'
        '    })\n'
        '  },\n'
        '  options:rimastiOpts(D.rh.y_max, makeAnnotations())\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-rh-zoom"),{\n'
        '  type:"line",\n'
        '  data:{\n'
        '    labels:(D.rh_zoom&&D.rh_zoom.weeks)||[],\n'
        '    datasets:(D.rh_zoom&&D.rh_zoom.series||[]).map(function(s,i){\n'
        '      return {label:s.label,data:s.data,\n'
        '        borderColor:LINE_PAL[i%LINE_PAL.length],\n'
        '        backgroundColor:"transparent",fill:false,spanGaps:false,tension:0,pointRadius:3};\n'
        '    })\n'
        '  },\n'
        '  options:rimastiOpts(D.rh_zoom&&D.rh_zoom.y_max, makeZoomAnnotations(D.rh_zoom))\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-intesa-rim"),{\n'
        '  type:"line",\n'
        '  data:{\n'
        '    labels:D.intesa.weeks,\n'
        '    datasets:(D.intesa.series||[]).map(function(s,i){\n'
        '      return {label:s.label,data:s.data,\n'
        '        borderColor:LINE_PAL[i%LINE_PAL.length],\n'
        '        backgroundColor:"transparent",fill:false,spanGaps:false,tension:0,pointRadius:3};\n'
        '    })\n'
        '  },\n'
        '  options:rimastiOpts(D.intesa.y_max, makeAnnotations(), true)\n'
        '});\n'
        '\n'
        'new Chart(document.getElementById("chart-intesa-zoom"),{\n'
        '  type:"line",\n'
        '  data:{\n'
        '    labels:(D.intesa_zoom&&D.intesa_zoom.weeks)||[],\n'
        '    datasets:(D.intesa_zoom&&D.intesa_zoom.series||[]).map(function(s,i){\n'
        '      return {label:s.label,data:s.data,\n'
        '        borderColor:LINE_PAL[i%LINE_PAL.length],\n'
        '        backgroundColor:"transparent",fill:false,spanGaps:false,tension:0,pointRadius:3};\n'
        '    })\n'
        '  },\n'
        '  options:rimastiOpts(D.intesa_zoom&&D.intesa_zoom.y_max, makeZoomAnnotations(D.intesa_zoom), true)\n'
        '});\n'
        '})();\n'
        '</script>'
    )

    # ── Assemblaggio finale ──────────────────────────────────────────────────
    html = f"""<!DOCTYPE html>
<html lang="it">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>{titolo}</title>
  <style>{css}</style>
</head>
<body>
{nav}
<main>
  <div class="pg-hdr">
    <h1>{titolo}</h1>
    <p>Generato il {now_str}</p>
  </div>
{sec_dati}
{sec_proj}
{sec_riep}
{sec_ruoli}
{sec_exp}
{sec_grafici}
{sec_grafici_rh}
{sec_grafici_intesa}
</main>
<button class="btt" onclick="window.scrollTo({{top:0,behavior:'smooth'}})" title="Torna in cima">&#8679;</button>
{chart_script}
</body>
</html>"""

    with open(html_path, 'w', encoding='utf-8') as f:
        f.write(html)
    log.info("HTML generato: %s", html_path)



# --- FUNZIONE PRINCIPALE ---

def elabora_dati(file_excel_input, file_cust_config, file_output, cliente_filter=''):
    """Orchestratore principale: legge input, calcola, scrive e formatta l'output.

    Flusso:
    1. Carica script.config (fisso) + cust.config e indice contratti
    2. Legge il file sorgente (Excel o CSV) e prepara i DataFrame
    3. (opzionale) Filtra per cliente
    4. Calcola le pivot table
    5. Prepara le righe del foglio progetti
    6. Scrive i fogli base con pandas ExcelWriter
    7. Riapre il file con openpyxl e applica formattazione
    8. Salva il file finale

    Args:
        file_excel_input: percorso del file sorgente (.xlsx/.xlsm/.xls/.csv).
        file_cust_config: config specifica del cliente (contratti, codice interno, contatti);
                          se percorso relativo, cercata accanto allo script (.py).
        file_output:      percorso del file Excel di output da generare.
        cliente_filter:   se non vuoto, filtra le righe dove la colonna "Cliente"
                          corrisponde a questo valore (confronto case-insensitive).
    """
    try:
        file_excel_input = risolvi_percorso_input(file_excel_input)
        file_output = _risolvi_output_finale_psa(risolvi_percorso_output(file_output))
        path_script_cfg = risolvi_config('script.config')
        path_cust_cfg = risolvi_config(file_cust_config)
        if not os.path.isfile(path_cust_cfg):
            log.error(
                "ERRORE: cust.config non trovato (%s).\n"
                "   Il foglio 'progetti' e la 'Tabella di Export' leggono intestazioni "
                "e righe CodiceInterno da quel file.\n"
                "   Posiziona cust.config nella stessa cartella di elabora_progetti.py "
                "oppure passa un percorso assoluto a elabora_dati(..., file_cust_config=...).",
                os.path.abspath(path_cust_cfg),
            )
            return
        config = {
            **carica_config(path_script_cfg),
            **carica_config(path_cust_cfg),
        }
        contratti_idx = indicizza_contratti(config)

        try:
            git_rev = subprocess.check_output(
                ['git', 'rev-parse', '--short', 'HEAD'],
                cwd=SCRIPT_DIR, stderr=subprocess.DEVNULL,
            ).decode().strip()
        except Exception:
            git_rev = 'n/d'

        ci_cfg_diag = diagnostica_codice_interno_config(config)
        log.info("=== DIAGNOSTICA ===")
        log.info("Script: %s", os.path.abspath(__file__))
        log.info("Git: %s", git_rev)
        log.info("script.config: %s", path_script_cfg)
        log.info("cust.config: %s", path_cust_cfg)
        log.info("Filtro rif.=0: attivo")
        for row in ci_cfg_diag[:3]:
            log.info("  %s (%s): %d campi, ref_key=%r",
                     row['chiave'], row['codice_interno'], row['campi'], row['ref_key'])

        start_w = int(config.get('StartWeek', 0))
        end_w = int(config.get('EndWeek', 99))
        weeks_limit_active = config.get('WeeksLimit', 'no').lower() == 'yes'

        oggi = datetime.now()
        anno_corrente = oggi.year
        settimana_corrente = oggi.isocalendar()[1]
        current_week_str = f"CY{anno_corrente}-W{settimana_corrente:02d}"

        if not os.path.exists(file_excel_input):
            log.error("ERRORE: %s non trovato.", file_excel_input)
            return

        log.info("1. Caricamento e preparazione dati...")
        path_error = _percorso_file_error(file_excel_input)
        _init_file_error(path_error, file_excel_input)
        df_src, df_dati_comp, col_proj, col_period, col_role_name, col_estimated, col_actual = carica_dati(file_excel_input, config)

        df_dati_comp_full = df_dati_comp.copy()
        df_dati_comp_full['sett_calc'] = df_dati_comp_full[col_period].apply(estrai_settimana)

        tabella_opa_rif_progetto = tabella_riepilogo_opa_rif_progetto(
            df_dati_comp_full, col_proj)
        tabella_rif_opa_progetto = carica_tabella_rif_tab1_opa_progetto(config)
        report_coerenza_ab_rif1 = verifica_coerenza_ab_per_riferimento_tabella_1(
            df_dati_comp_full,
            col_proj,
            tabella_effettiva=tabella_opa_rif_progetto,
            tabella_riferimento=tabella_rif_opa_progetto,
            error_path=path_error,
        )

        if cliente_filter:
            mask = df_dati_comp['Cliente'].str.strip().str.lower() == cliente_filter.strip().lower()
            df_dati_comp = df_dati_comp[mask].reset_index(drop=True)
            df_src = df_src[mask].reset_index(drop=True)
            log.info(
                "   Filtro cliente '%s': %d righe per calcoli (dati tab: tutte %d).",
                cliente_filter, len(df_dati_comp), len(df_dati_comp_full),
            )

        df_dati_comp['sett_calc'] = df_dati_comp[col_period].apply(estrai_settimana)

        df_per_calc, pivot_actual, pivot_estimated, pivot_role_est = calcola_pivot(
            df_dati_comp, col_period, col_actual, col_estimated,
            col_proj, col_role_name, weeks_limit_active, start_w, end_w
        )

        col_rif = COL_RIF_TABELLA_1
        rows_progetti = prepara_righe_progetti(
            df_src, df_dati_comp, df_per_calc, col_proj, col_role_name,
            col_actual, config, contratti_idx)

        progetti_ignorati = carica_prj_ignore()
        log_prj_ignore(progetti_ignorati, config, col_proj, df_dati_comp_full)
        rows_progetti_tab = escludi_righe_progetti_ignorati(rows_progetti, progetti_ignorati)

        prj_db = carica_prj_db()
        rows_rhproj = prepara_righe_rhproj(
            df_dati_comp_full,
            df_per_calc,
            col_proj,
            col_role_name,
            col_actual,
            prj_db,
        )
        rows_user = prepara_tabella_user(
            df_dati_comp_full, col_proj, col_actual, col_estimated, prj_db
        )
        log.info("Tab User: %d righe aggregate (Risorsa / progetto / sotto-progetto).", len(rows_user))

        log.info("2. Scrittura fogli base...")
        scrivi_fogli_base(
            file_output, df_dati_comp_full, rows_progetti_tab, rows_rhproj, rows_user
        )

        log.info("3. Applicazione formattazione e dati mancanti...")
        wb = load_workbook(file_output)

        ws_d = wb['dati']
        formatta_assegnazione_dati(ws_d, df_dati_comp_full)

        try:
            git_date = subprocess.check_output(
                ['git', 'log', '--format=%cd %h', '--date=format:%Y-%m-%d', '-1'],
                cwd=os.path.dirname(os.path.abspath(__file__)),
                stderr=subprocess.DEVNULL
            ).decode().strip()
        except Exception:
            git_date = ""
        # startrow=0 → header a riga 1, dati da riga 2 fino a riga 1+n
        ultima_riga_dati = 1 + len(df_dati_comp_full)
        versione_row = ultima_riga_dati + 2
        ws_d.cell(row=versione_row, column=1).value = f"Versione script: {git_date}"

        bold = Font(bold=True)
        center = Alignment(horizontal='center', vertical='center')
        left = Alignment(horizontal='left', vertical='center')
        right_align = Alignment(horizontal='right', vertical='center')
        red_thick = Side(style='thick', color='FF0000')
        green_fill = PatternFill(fill_type="solid", fgColor="C6EFCE")
        fill_verde = PatternFill(fill_type="solid", fgColor="006400")
        fill_nero = PatternFill(fill_type="solid", fgColor="000000")
        font_bianco_bold = Font(color="FFFFFF", bold=True)

        formatta_tab_progetti(
            wb['RHProj'],
            config,
            rows_rhproj,
            weeks_limit_active,
            bold,
            center,
            col_a_header="Project Name",
        )
        formatta_foglio_user(wb['User'], bold, left)
        formatta_tab_progetti(wb['progetti'], config, rows_progetti_tab, weeks_limit_active, bold, center)
        # Colonne K e L del sorgente contengono lo stato di schedulazione e commit/exclude
        col_status_k = df_dati_comp_full.columns[10]
        col_status_l = df_dati_comp_full.columns[11]
        per_progetti_prj_ignore, _, _ = classifica_prj_ignore(
            progetti_ignorati, config, col_proj, df_dati_comp_full)
        formatta_riepilogo(wb['Riepilogo Settimanale'], wb['Dettaglio Ruoli'],
                           pivot_actual, pivot_estimated, pivot_role_est,
                           current_week_str, bold, center, green_fill, red_thick,
                           fill_verde, fill_nero, font_bianco_bold,
                           df_dati_comp, col_proj, col_role_name, col_period, col_status_k, col_status_l,
                           df_per_calc, col_actual, col_estimated,
                           progetti_prj_ignore_stampa=set(per_progetti_prj_ignore))

        riga_tabella_ci, codice_interno_j_calc, somme_ci = formatta_tabella_codice_interno(
            wb['Tabella di Export'], config, df_per_calc, col_rif, col_role_name, col_actual,
            fill_verde, fill_nero, font_bianco_bold, center, right_align,
            codici_ignorati=progetti_ignorati,
        )
        formatta_tabella_export_2_struttura(
            wb['Tabella di Export 2'], config, df_per_calc, col_actual,
            fill_verde, fill_nero, font_bianco_bold, center, right_align,
            ws_export1=wb['Tabella di Export'],
        )

        scrivi_foglio_verifica(wb, {
            'header': [
                ('Script', os.path.abspath(__file__)),
                ('Git', git_rev),
                ('Input', file_excel_input),
                ('Righe dati tab', len(df_dati_comp_full)),
                ('Righe calcoli', len(df_per_calc)),
                ('Output', os.path.abspath(file_output)),
                ('script.config', path_script_cfg),
                ('cust.config', path_cust_cfg),
                ('WeeksLimit', config.get('WeeksLimit', 'no')),
                ('Cliente filtro', cliente_filter or '(nessuno)'),
            ],
            'prj_ignore_filtrate': elenco_righe_filtrate_prj_ignore(
                progetti_ignorati, config, col_proj, df_dati_comp_full),
            'codice_interno_j': codice_interno_j_calc,
            'somme': somme_ci,
            'coerenza_ab_rif1': report_coerenza_ab_rif1,
            'opa_rif_progetto': tabella_opa_rif_progetto,
        })

        formatta_foglio_tentative(wb['Tentative'], df_dati_comp, col_proj, col_role_name, col_period,
                                   col_estimated, col_status_k, col_status_l, bold, center)

        if weeks_limit_active:
            aggiungi_note(wb['progetti'], wb['Tabella di Export'], anno_corrente,
                          start_w, end_w, rows_progetti_tab, riga_tabella_ci, bold)

        log.info("4. Generazione file HTML...")
        genera_html(df_dati_comp, rows_progetti, pivot_actual, pivot_estimated,
                    pivot_role_est, df_per_calc, config, col_rif, col_role_name, col_actual,
                    col_proj, col_period, col_estimated, file_output,
                    codici_ignorati=progetti_ignorati, progetti_ignorati=progetti_ignorati)

        for sheet_name in ['dati', 'RHProj', 'User', 'progetti', 'Riepilogo Settimanale',
                            'Dettaglio Ruoli', 'Tabella di Export', 'Tabella di Export 2',
                            'Tentative', 'VERIFICA']:
            autofit_columns(wb[sheet_name])

        wb.save(file_output)
        rimuovi_result_psa_senza_timestamp_in_cartella(file_output)
        scrivi_riepilogo_opa_rif_progetto_su_error(path_error, tabella_opa_rif_progetto)
        log.info("SUCCESSO: File generato con tutte le intestazioni e dati codice interno.")

    except Exception as e:
        log.error("ERRORE: %s", str(e))
        traceback.print_exc()


def _argomento_e_file_input(valore):
    return valore.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv"))


def _normalizza_argomenti_posizionali(argv):
    """Se c'è un solo argomento posizionale ed è un file di input, è l'input (cliente=Intesa)."""
    positionals = [a for a in argv if not a.startswith("-")]
    if len(positionals) == 1 and _argomento_e_file_input(positionals[0]):
        return "Intesa", positionals[0], "output_elaborato.xlsx"
    return None


def crea_parser():
    epilog = """\
Esempi:
  python elabora_progetti.py
  python elabora_progetti.py export-psa.csv
  python elabora_progetti.py Intesa input.xlsx output_elaborato.xlsx
  python elabora_progetti.py "" input.csv
  python elabora_progetti.py --list-kl-combos Intesa input.xlsx

Parametri posizionali (tutti opzionali):
  cliente       Filtro colonna "Cliente" (default: Intesa; "" = tutti i clienti).
  input         Export PSA in Excel o CSV (default: input.xlsx).
  output.xlsx   File Excel generato (default: output_elaborato.xlsx).

  Con un solo argomento .xlsx/.xlsm/.xls/.csv viene usato come input; cliente=Intesa.

Opzioni:
  --list-kl-combos   Elenca coppie K×L nel sorgente, senza generare Excel.

Configurazione (cartella script): script.config, cust.config, .prjIgnore (opzionale).
"""
    parser = argparse.ArgumentParser(
        description="Report settimanale risorse consulenza Red Hat Italy",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=epilog,
    )
    parser.add_argument(
        "--list-kl-combos",
        action="store_true",
        help="elenca le coppie colonna K×L nel sorgente e termina (no output Excel)",
    )
    parser.add_argument(
        "cliente",
        nargs="?",
        default="Intesa",
        metavar="cliente",
        help='filtro colonna Cliente (default: Intesa; "" = tutti)',
    )
    parser.add_argument(
        "input_file",
        nargs="?",
        default="input.xlsx",
        metavar="input",
        help="file di input (.xlsx/.xlsm/.xls/.csv), export PSA (default: %(default)s)",
    )
    parser.add_argument(
        "output_file",
        nargs="?",
        default="output_elaborato.xlsx",
        metavar="output.xlsx",
        help="file Excel di output (default: %(default)s)",
    )
    return parser


def main(argv=None):
    argv = sys.argv[1:] if argv is None else list(argv)
    normalizzati = _normalizza_argomenti_posizionali(argv)
    if normalizzati is not None:
        cliente, input_file, output_file = normalizzati
        if "--list-kl-combos" in argv:
            list_kl_combos_su_file(input_file, cliente_filter=cliente)
        else:
            elabora_dati(input_file, "cust.config", output_file, cliente_filter=cliente)
        return

    args = crea_parser().parse_args(argv)
    if args.list_kl_combos:
        list_kl_combos_su_file(args.input_file, cliente_filter=args.cliente)
    else:
        elabora_dati(
            args.input_file,
            "cust.config",
            args.output_file,
            cliente_filter=args.cliente,
        )


if __name__ == "__main__":
    main()
