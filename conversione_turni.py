"""Conversione del foglio turni nel nuovo formato.

Nuovo formato del file Excel:
- La colonna A contiene il cognome + iniziale del nome ed è un *merge* di 3 righe.
- Ogni blocco di 3 righe rappresenta, in ordine: mattina (8-14), pomeriggio (14-20), notte (20-08).
- La riga 1 contiene il numero del giorno (1, 2, 3, ...).
- La riga 2 contiene l'iniziale del giorno della settimana (L M M G V S D),
  senza riferimenti a mese o anno.

Per ricostruire le date complete si determina mese e anno:
  1. dai valori passati dall'interfaccia (`selected_month` / `selected_year`), se presenti;
  2. dal titolo del foglio (es. "Turni Giugno 2026");
  3. dal numero di giorni e dal giorno della settimana del giorno 1 (riconoscimento automatico).

Variabili attese dal chiamante (iniettate via runpy):
  - excel_file_path: percorso del file .xlsx
  - surname: cognome (minuscolo) da cercare
  - selected_month (opzionale): mese 1-12, oppure None per il riconoscimento automatico
  - selected_year (opzionale): anno, oppure None

Produce:
  - df_final: pandas DataFrame con le colonne dello schema Google Calendar
  - detected_month, detected_year, detection_note: info sul mese/anno usati
"""

import calendar
import re
from datetime import date, datetime, timedelta

import pandas as pd
from openpyxl import load_workbook

# --- Parametri (con valori di default se non iniettati dal chiamante) -------
try:
    excel_file_path  # type: ignore[name-defined]
except NameError:
    excel_file_path = None

try:
    surname  # type: ignore[name-defined]
except NameError:
    surname = ""

try:
    selected_month  # type: ignore[name-defined]
except NameError:
    selected_month = None

try:
    selected_year  # type: ignore[name-defined]
except NameError:
    selected_year = None

surname = (surname or "").strip().lower()

# Mappa nome del mese italiano -> numero
MESI_IT = {
    "gennaio": 1, "febbraio": 2, "marzo": 3, "aprile": 4,
    "maggio": 5, "giugno": 6, "luglio": 7, "agosto": 8,
    "settembre": 9, "ottobre": 10, "novembre": 11, "dicembre": 12,
}

# Iniziale italiana del giorno -> giorno della settimana (lun=0 ... dom=6).
# 'M' è ambiguo (Martedì/Mercoledì) quindi NON è incluso: per determinare il
# giorno della settimana usiamo solo le iniziali non ambigue.
INIZIALE_GIORNO = {"L": 0, "G": 3, "V": 4, "S": 5, "D": 6}


def _detect_month_year_from_title(title: str):
    """Estrae (mese, anno) dal titolo del foglio, se presenti. Restituisce (None, None) altrimenti."""
    if not title:
        return None, None
    t = title.lower()
    mese = None
    for nome, num in MESI_IT.items():
        if nome in t:
            mese = num
            break
    anno = None
    m = re.search(r"(19|20)\d{2}", title)
    if m:
        anno = int(m.group(0))
    return mese, anno


def _weekday_of_day_one(day_cols):
    """Calcola il giorno della settimana del giorno 1 a partire dalle iniziali.

    day_cols: lista di tuple (numero_giorno, iniziale).
    Restituisce 0-6 (lun-dom) oppure None se non determinabile.
    """
    for num, iniziale in day_cols:
        if iniziale is None:
            continue
        ini = str(iniziale).strip().upper()[:1]
        if ini in INIZIALE_GIORNO:
            wd = INIZIALE_GIORNO[ini]
            # giorno della settimana del giorno 1
            return (wd - (num - 1)) % 7
    return None


def _autodetect_month(year, weekday_day1, num_days):
    """Trova i mesi dell'anno che combaciano con (giorno settimana del 1, numero giorni)."""
    matches = []
    for m in range(1, 13):
        first_wd, ndays = calendar.monthrange(year, m)
        if ndays == num_days and (weekday_day1 is None or first_wd == weekday_day1):
            matches.append(m)
    return matches


# --- Caricamento del foglio --------------------------------------------------
wb = load_workbook(excel_file_path, data_only=True)
ws = wb.active

# Colonne dei giorni: la riga 1 contiene i numeri dei giorni.
day_cols = []  # lista di (col_index, day_number, iniziale)
for col in range(1, ws.max_column + 1):
    val = ws.cell(row=1, column=col).value
    try:
        day_num = int(val)
    except (TypeError, ValueError):
        continue
    if 1 <= day_num <= 31:
        iniz = ws.cell(row=2, column=col).value
        day_cols.append((col, day_num, iniz))

if not day_cols:
    raise ValueError("Impossibile individuare le colonne dei giorni (riga 1 con i numeri 1, 2, 3, ...).")

# Numero di giorni del PRIMO mese presente nel foglio: contiamo le colonne
# iniziali finché il numero del giorno cresce. Se il numero "ricomincia" da
# un valore più basso significa che si è passati al mese successivo
# (es. i turni di dicembre che includono i primi giorni di gennaio).
first_month_days = 0
prev = 0
for _col, dn, _ini in day_cols:
    if dn <= prev:
        break
    first_month_days += 1
    prev = dn
# Numero di giorni effettivo del primo mese (es. 30, 31) per i controlli.
num_days = day_cols[first_month_days - 1][1]
weekday_day1 = _weekday_of_day_one([(d[1], d[2]) for d in day_cols[:first_month_days]])

# --- Determinazione di mese e anno ------------------------------------------
title_month, title_year = _detect_month_year_from_title(ws.title)

year = selected_year or title_year or datetime.now().year

if selected_month:
    month = int(selected_month)
    detection_note = f"Mese/anno impostati manualmente: {month:02d}/{year}."
elif title_month:
    month = title_month
    detection_note = f"Mese/anno rilevati dal titolo del foglio «{ws.title}»: {month:02d}/{year}."
else:
    candidates = _autodetect_month(year, weekday_day1, num_days)
    if not candidates:
        # Riprova senza vincolo sul giorno della settimana
        candidates = _autodetect_month(year, None, num_days)
    if not candidates:
        raise ValueError(
            f"Impossibile determinare automaticamente il mese ({num_days} giorni, "
            f"giorno 1 = {weekday_day1}). Selezionalo manualmente."
        )
    month = candidates[0]
    detection_note = (
        f"Mese rilevato automaticamente: {month:02d}/{year} "
        f"({num_days} giorni, il giorno 1 cade di "
        f"{['lunedì','martedì','mercoledì','giovedì','venerdì','sabato','domenica'][weekday_day1] if weekday_day1 is not None else '?'})."
    )

detected_month = month
detected_year = year

# Verifica di coerenza (avviso, non errore bloccante)
first_wd, ndays_month = calendar.monthrange(year, month)
if ndays_month != num_days or (weekday_day1 is not None and first_wd != weekday_day1):
    detection_note += (
        f" ⚠️ Attenzione: il mese scelto ({month:02d}/{year}) ha {ndays_month} giorni e inizia "
        f"di {['lun','mar','mer','gio','ven','sab','dom'][first_wd]}, "
        f"mentre il foglio ha {num_days} giorni"
        + (f" e inizia di {['lun','mar','mer','gio','ven','sab','dom'][weekday_day1]}" if weekday_day1 is not None else "")
        + ". Controlla la selezione."
    )

# --- Individuazione dei blocchi (3 righe per persona) -----------------------
# I cognomi sono nelle celle unite della colonna A. Costruiamo la mappa
# riga_iniziale -> cognome usando i merge della colonna A; in mancanza di merge
# (fallback) si raggruppa ogni 3 righe a partire dalla prima riga dati.
groups = {}  # riga_mattina -> nome
a_merges = [r for r in ws.merged_cells.ranges if r.min_col == 1 and r.max_col == 1]
if a_merges:
    for rng in sorted(a_merges, key=lambda r: r.min_row):
        name = ws.cell(row=rng.min_row, column=1).value
        if name is not None and str(name).strip():
            groups[rng.min_row] = str(name).strip()
else:
    # Fallback: prima riga dati = 3, poi ogni 3 righe finché c'è un nome
    row = 3
    while row <= ws.max_row:
        name = ws.cell(row=row, column=1).value
        if name is not None and str(name).strip():
            groups[row] = str(name).strip()
        row += 3

# --- Ricerca del cognome -----------------------------------------------------
found_row = None
found_name = None
for start_row, name in sorted(groups.items()):
    if surname and surname in name.lower():
        found_row = start_row
        found_name = name
        break

if found_row is None:
    raise ValueError("Cognome non trovato nel file Excel.")

morning_row = found_row
afternoon_row = found_row + 1
night_row = found_row + 2

# --- Date effettive per ogni colonna (con cambio mese/anno) -----------------
# Assegniamo le date in sequenza partendo dal primo giorno del mese rilevato.
# Quando il numero del giorno "ricomincia" (scende), passiamo al mese
# successivo (e all'anno successivo se si passa da dicembre a gennaio).
# Questo gestisce i mesi da 31 giorni e i fogli che includono i primi giorni
# del mese seguente.
dates_by_col = {}
cur_year, cur_month = year, month
prev_day = None
for col, day_num, _ini in day_cols:
    if prev_day is not None and day_num <= prev_day:
        if cur_month == 12:
            cur_month, cur_year = 1, cur_year + 1
        else:
            cur_month += 1
    try:
        dates_by_col[col] = date(cur_year, cur_month, day_num)
    except ValueError:
        dates_by_col[col] = None
    prev_day = day_num

# --- Costruzione del DataFrame finale ---------------------------------------
columns = [
    "Subject",
    "Start Date",
    "Start Time",
    "End Date",
    "End Time",
    "All Day Event",
]


def _read_shifts(row_index):
    """Restituisce lista di (date, codice_turno) per i turni non vuoti della riga."""
    out = []
    for col, day_num, _ini in day_cols:
        cell = ws.cell(row=row_index, column=col).value
        if cell is None:
            continue
        text = str(cell).strip()
        if not text:
            continue
        d = dates_by_col.get(col)
        if d is None:
            continue
        out.append((d, text))
    return out


rows_final = []

# Mattina: 8:00 -> 14:00
for d, shift in _read_shifts(morning_row):
    rows_final.append({
        "Subject": shift,
        "Start Date": d.strftime("%d-%m-%Y"),
        "Start Time": "8:00 AM",
        "End Date": d.strftime("%d-%m-%Y"),
        "End Time": "2:00 PM",
        "All Day Event": "False",
    })

# Pomeriggio: 14:00 -> 20:00
for d, shift in _read_shifts(afternoon_row):
    rows_final.append({
        "Subject": shift,
        "Start Date": d.strftime("%d-%m-%Y"),
        "Start Time": "2:00 PM",
        "End Date": d.strftime("%d-%m-%Y"),
        "End Time": "8:00 PM",
        "All Day Event": "False",
    })

# Notte: 20:00 -> 08:00 del giorno successivo
for d, shift in _read_shifts(night_row):
    end_d = d + timedelta(days=1)
    rows_final.append({
        "Subject": shift,
        "Start Date": d.strftime("%d-%m-%Y"),
        "Start Time": "8:00 PM",
        "End Date": end_d.strftime("%d-%m-%Y"),
        "End Time": "8:00 AM",
        "All Day Event": "False",
    })

df_final = pd.DataFrame(rows_final, columns=columns)
