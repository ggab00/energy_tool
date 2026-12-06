"""Tabelle per schermo ed Excel (confronto, opportunità, backtest), file di esempio e template"""

from __future__ import annotations

import io
from copy import copy
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .backtest import BT_LABELS, Backtest
from .comparison import (AVVISO_LABELS, AVVISO_RANK, ESITO_LABELS, PRIORITA_LABELS, PRIORITA_RANK,
                         Comparison)
from .compensi import STATUS_LABELS, Compensi

FONT = "Arial"
BLUE = "00338D"
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name=FONT, size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=14, color=BLUE)
BOLD = Font(name=FONT, bold=True, size=10)
NOTE_FONT = Font(name=FONT, italic=True, size=9, color="6B7382")
INPUT_FILL = PatternFill("solid", fgColor="FFFF99")
THIN = Side(style="thin", color="D1D7E0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_AMBER = PatternFill("solid", fgColor="FFEB9C")
FILL_GREEN = PatternFill("solid", fgColor="C6EFCE")
FILL_RED = PatternFill("solid", fgColor="FFC7CE")
FILL_GRAY = PatternFill("solid", fgColor="E5E9EF")
# colore della cella in base al testo: esito del confronto, priorità, esito del backtest
CELL_FILLS = {
    ESITO_LABELS["ALERT"]: FILL_AMBER, ESITO_LABELS["OK"]: FILL_GREEN, ESITO_LABELS["ND"]: FILL_GRAY,
    PRIORITA_LABELS["ALTA"]: FILL_RED, PRIORITA_LABELS["MEDIA"]: FILL_AMBER, PRIORITA_LABELS["BASSA"]: FILL_GRAY,
    BT_LABELS["PEGGIORATO"]: FILL_RED, BT_LABELS["MIGLIORATO"]: FILL_GREEN, BT_LABELS["INVARIATO"]: FILL_GRAY,
    BT_LABELS["ND"]: FILL_GRAY,
    AVVISO_LABELS["CONTATTARE"]: FILL_AMBER, AVVISO_LABELS["MONITORARE"]: FILL_GREEN, AVVISO_LABELS["ND"]: FILL_GRAY,
    STATUS_LABELS["RICEVUTO"]: FILL_GREEN, STATUS_LABELS["DA_RICEVERE"]: FILL_AMBER,
}
COLORED_COLUMNS = ("Esito", "Priorità", "Avviso", "Status compensi")

DISCLAIMER = ("Il confronto riguarda il prezzo unitario della materia prima (€/kWh per la luce, €/Smc per il gas); "
              "con l'opzione CCV attiva si confronta il costo annuo stimato (prezzo x consumo + CCV). "
              "Non include oneri di sistema, trasporto, imposte né le condizioni contrattuali; per i prezzi "
              "variabili il risultato dipende da indice e spread. Dove il file non riporta il consumo si usa "
              "un consumo ipotizzato: le cifre in euro sono stime.")

CUSTOMER_FILE_COLUMNS = ["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo", "CCV", "Fornitore attuale",
                         "Durata contratto in mesi", "Mese prima fornitura", "Erogazione bolletta", "Info",
                         "Fisso/Variabile Precedente", "Prezzo Precedente", "CCV Precedente", "Fornitore Precedente",
                         "Cliente", "Status compensi"]
SUPPLIER_FILE_COLUMNS = ["Luce/Gas", "Fornitore", "Offerta", "Fisso/Variabile", "Prezzo", "CCV",
                         "Durata contratto in mesi", "Erogazione bolletta", "Info"]


# ------------------------------------------------------------------------------
# Dati di esempio (nomi e prezzi di fantasia) nel formato dei file dell'utente
# ------------------------------------------------------------------------------

def sample_customers_raw() -> pd.DataFrame:
    T = pd.Timestamp
    rows = [
        # tipo, nome, cognome, f/v, prezzo, ccv, forn. attuale, durata, inizio, erogazione, info, prec: f/v, prezzo, ccv, forn.
        ("Luce", "Davide", "Grassi", "Fisso", 0.1351, 12, "Fornitore Omega", 24, T("2025-02-01"), "Bimensile", "Casa Milano", "Fisso", 0.1280, 10, "Fornitore Beta"),
        ("Gas", "Davide", "Grassi", "Fisso", 0.5650, 12, "Fornitore Omega", 24, T("2025-02-01"), "Bimensile", "Casa Milano", "Fisso", 0.5200, 10, "Fornitore Beta"),
        ("Luce", "Teresa", "Leonardo", "Variabile", 0.1380, 10, "Fornitore Gamma", 12, T("2026-06-01"), "Mensile", "Casa Milano", "Variabile", 0.1450, 10, "Fornitore Gamma"),
        ("Gas", "Teresa", "Leonardo", "Variabile", 0.4900, 10, "Fornitore Gamma", 12, T("2026-06-01"), "Mensile", "Casa Milano", "Variabile", 0.5300, 10, "Fornitore Gamma"),
        ("Luce", "Antonio", "Arini", "Fisso", 0.1550, 12, "Fornitore Omega", 24, T("2024-10-01"), "Bimensile", "Casa Mare", "Fisso", 0.1550, 12, "Fornitore Omega"),
        ("Luce", "Maurizio", "Gibellini", "Fisso", None, 12, "Fornitore Omega", 24, T("2026-12-01"), "Bimensile", "Casa Montagna", "Fisso", None, 12, "Fornitore Omega"),
        ("Luce", "Paolo", "Gallo", "Fisso", 0.1090, 12, "Fornitore Gamma", 12, T("2026-06-01"), "Mensile", "Ufficio", "Fisso", 0.1250, 9, "Fornitore Alfa"),
        ("Gas", "Sara", "Conti", "Fisso", 0.5900, 12, "Fornitore Omega", 24, T("2026-01-01"), "Bimensile", "Casa Roma", "Variabile", 0.5100, 12, "Fornitore Beta"),
        ("Gas", "Marco", "Ferrari", "Fisso", 0.4650, 7, "Fornitore Delta", 12, T("2026-05-01"), "Mensile", "Negozio", "Fisso", 0.4650, 7, "Fornitore Delta"),
        ("Luce", "Elena", "Russo", "Variabile", None, 10, "Fornitore Omega", 12, T("2026-02-01"), "Mensile", "Casa Lago", "Variabile", 0.1400, 10, "Fornitore Omega"),
        ("Gas", "Davide", "Romano", "Variabile", 0.4400, 8, "Fornitore Beta", 12, T("2026-08-01"), "Mensile", "Casa Lago", "Variabile", 0.4800, 8, "Fornitore Beta"),
        ("Luce", "Chiara", "Greco", "Fisso", 0.1180, 8, "Fornitore Beta", 24, T("2025-12-01"), "Bimensile", "Casa Milano", "Fisso", 0.1250, 9, "Fornitore Alfa"),
        ("Gas", "Stefano", "Marino", "Fisso", 0.4950, 12, "Fornitore Omega", 24, T("2025-04-01"), "Bimensile", "Ufficio", "Fisso", 0.4950, 12, "Fornitore Omega"),
        ("Luce", "Francesca", "Ricci", "Variabile", 0.1210, 9, "Fornitore Alfa", 12, T("2026-07-01"), "Mensile", "Casa Mare", "Variabile", 0.1390, 10, "Fornitore Gamma"),
        ("Luce", "Giulia", "Bianchi", "Variabile", 0.1480, 10, "Fornitore Omega", 12, T("2026-04-01"), "Mensile", "Casa Torino", "Variabile", 0.1320, 10, "Fornitore Gamma"),
    ]
    prospects = [
        # contratti NON sottoscritti, di cui si ha l'ultima bolletta
        ("Luce", "Roberto", "Colombo", "Fisso", 0.1090, 12, "Fornitore Gamma", 24, T("2025-01-01"), "Mensile", "Studio", "Fisso", 0.1290, 10, "Fornitore Delta"),
        ("Gas", "Laura", "Mancini", "Fisso", 0.4550, 7, "Fornitore Delta", 24, T("2026-03-01"), "Bimensile", "Casa Genova", "Fisso", 0.5200, 9, "Fornitore Alfa"),
        ("Luce", "Giorgio", "Fontana", "Variabile", 0.1210, 9, "Fornitore Alfa", 12, T("2026-09-01"), "Mensile", "Casa Bologna", "Variabile", 0.1300, 10, "Fornitore Omega"),
        ("Gas", "Silvia", "Barbieri", "Variabile", 0.5200, 10, "Fornitore Omega", 12, T("2026-10-01"), "Mensile", "Casa Firenze", "Variabile", 0.4600, 10, "Fornitore Gamma"),
    ]
    df = pd.DataFrame(rows + prospects, columns=CUSTOMER_FILE_COLUMNS[:15])
    status = ["Ricevuto", "Ricevuto", "Da ricevere", "Da ricevere", "Ricevuto", "Da ricevere", "Da ricevere", "Ricevuto",
              "Ricevuto", "Da ricevere", "Da ricevere", "Ricevuto", "Ricevuto", "Da ricevere", "Da ricevere"]
    df["Cliente"] = ["Sì"] * len(rows) + ["No"] * len(prospects)
    df["Status compensi"] = status + [None] * len(prospects)
    return df


def sample_suppliers_raw() -> pd.DataFrame:
    rows = [
        ("Luce", "Fornitore Alfa", "Casa Fissa 12", "Fisso", 0.1210, 9, 12, "Mensile", ""),
        ("Luce", "Fornitore Beta", "Luce Sicura", "Fisso", 0.1320, 8, 24, "Bimensile", ""),
        ("Luce", "Fornitore Gamma", "Smart Luce", "Fisso", 0.1090, 12, 12, "Mensile", "Bonus benvenuto"),
        ("Luce", "Fornitore Delta", "Energia Casa", "Fisso", 0.1280, 7, 24, "Bimensile", ""),
        ("Luce", "Fornitore Alfa", "Luce Flex", "Variabile", 0.1250, 9, 12, "Mensile", ""),
        ("Luce", "Fornitore Gamma", "Smart Luce Index", "Variabile", 0.1190, 12, 12, "Mensile", ""),
        ("Luce", "Fornitore Omega", "Omega Indicizzata", "Variabile", 0.1310, 10, 12, "Mensile", ""),
        ("Gas", "Fornitore Alfa", "Gas Casa 12", "Fisso", 0.5100, 9, 12, "Mensile", ""),
        ("Gas", "Fornitore Beta", "Gas Sicuro", "Fisso", 0.4800, 8, 24, "Bimensile", ""),
        ("Gas", "Fornitore Delta", "Gas Fisso Plus", "Fisso", 0.4550, 7, 24, "Bimensile", "Prezzo bloccato 24 mesi"),
        ("Gas", "Fornitore Omega", "Omega Gas", "Fisso", 0.5500, 10, 12, "Mensile", ""),
        ("Gas", "Fornitore Beta", "Gas Flex", "Variabile", 0.4700, 8, 12, "Mensile", ""),
        ("Gas", "Fornitore Gamma", "Smart Gas Index", "Variabile", 0.4600, 12, 12, "Mensile", ""),
    ]
    return pd.DataFrame(rows, columns=SUPPLIER_FILE_COLUMNS)


# ------------------------------------------------------------------------------
# Helper di formattazione Excel
# ------------------------------------------------------------------------------

def decimals_for(col: str) -> int:
    """Decimali da mostrare in base al nome della colonna: prezzi 4, percentuali 1, conteggi 0, euro 2"""
    low = col.lower()
    if col.endswith("%"):
        return 1
    if low == "riga" or any(k in low for k in ("mesi", "durata", "offerte", "clienti", "consumo")):
        return 0
    if ("prezzo" in low and "annuo" not in low) or "unitar" in low:
        return 4
    return 2


def _fmt_for(col: str) -> str:
    """Formato numerico Excel in base al nome della colonna"""
    if col.endswith("%"):
        return "0.0%"
    d = decimals_for(col)
    if d == 0:
        return "#,##0" if "consumo" in col.lower() else "0"
    return "0.0000" if d == 4 else "#,##0.00"


def _style_header(ws, row: int, n_cols: int):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32


def _put(ws, ref: str, value, font=BODY_FONT, fmt: str | None = None):
    cell = ws[ref]
    cell.value, cell.font = value, font
    if fmt:
        cell.number_format = fmt
    return cell


def _bytes(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_df(ws, df: pd.DataFrame, widths: dict | None = None):
    """Scrive un DataFrame: intestazione blu, bordi, formati per colonna, colori per esito/priorità, filtro"""
    widths = widths or {}
    for j, col in enumerate(df.columns, start=1):
        ws.cell(row=1, column=j, value=col)
    _style_header(ws, 1, len(df.columns))
    for i, row in enumerate(df.itertuples(index=False), start=2):
        for j, (col, value) in enumerate(zip(df.columns, row), start=1):
            if isinstance(value, (float, np.floating)) and np.isnan(value):
                value = None
            elif isinstance(value, np.generic):
                value = value.item()
            cell = ws.cell(row=i, column=j, value=value)
            cell.font, cell.border = BODY_FONT, BORDER
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cell.number_format = _fmt_for(col)
            if col in COLORED_COLUMNS and value in CELL_FILLS:
                cell.fill = CELL_FILLS[value]
    for j, col in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(col, max(12, min(30, len(str(col)) + 4)))
    if len(df):
        ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df) + 1}"
    ws.freeze_panes = "A2"


def _pct(df: pd.DataFrame) -> pd.DataFrame:
    """Le colonne in % vanno in Excel come frazioni (12,5 -> 0,125) col formato percentuale"""
    df = df.copy()
    for col in df.columns:
        if str(col).endswith("%"):
            df[col] = df[col] / 100
    return df


# ------------------------------------------------------------------------------
# File di esempio / template
# ------------------------------------------------------------------------------

def _data_workbook(kind: str, data: pd.DataFrame | None) -> Workbook:
    """kind = 'clienti' | 'fornitori'. Con data=None: solo intestazioni (template); altrimenti file di esempio."""
    wb = Workbook()
    ws = wb.active
    if kind == "clienti":
        ws.title, cols = "Clienti", CUSTOMER_FILE_COLUMNS
        widths = [11, 16, 16, 16, 12, 10, 20, 16, 14, 14, 18, 18, 14, 14, 20, 11, 16]
        info = {
            "Luce/Gas": "obbligatoria", "Nome": "obbligatoria", "Cognome": "obbligatoria",
            "Fisso/Variabile": "obbligatoria", "Prezzo": "euro per kWh (luce) o per Smc (gas); se vuoto il cliente risulta non confrontabile",
            "CCV": "facoltativa: costo di commercializzazione e vendita (euro al mese o all'anno, si sceglie nell'app)",
            "Fornitore attuale": "facoltativa", "Durata contratto in mesi": "facoltativa: con il mese di prima fornitura calcola la scadenza",
            "Mese prima fornitura": "facoltativa: es. 01/12/2026", "Erogazione bolletta": "facoltativa: es. Mensile, Bimensile",
            "Info": "facoltativa: es. immobile o punto di fornitura",
            "Fisso/Variabile Precedente": "facoltativa: usata dal backtesting", "Prezzo Precedente": "facoltativa: usata dal backtesting",
            "CCV Precedente": "facoltativa: usata dal backtesting", "Fornitore Precedente": "facoltativa: usata dal backtesting",
            "Cliente": "Sì se il contratto è già sottoscritto; No se non lo è e hai solo la bolletta (compare solo in Prospect). Vuoto = Sì",
            "Status compensi": "Da ricevere oppure Ricevuto: serve per la sezione Compensi. Vuoto = Da ricevere",
        }
        example = ["Luce", "Mario", "Rossi", "Fisso", 0.145, 12, "Fornitore Omega", 24, pd.Timestamp("2025-02-01"),
                   "Bimensile", "Casa Milano", "Fisso", 0.128, 10, "Fornitore Beta", "Sì", "Da ricevere"]
    else:
        ws.title, cols = "Fornitori", SUPPLIER_FILE_COLUMNS
        widths = [11, 22, 22, 16, 12, 10, 16, 16, 24]
        info = {"Luce/Gas": "obbligatoria", "Fornitore": "obbligatoria", "Offerta": "facoltativa",
                "Fisso/Variabile": "obbligatoria", "Prezzo": "obbligatoria: euro per kWh (luce) o per Smc (gas)",
                "CCV": "facoltativa", "Durata contratto in mesi": "facoltativa", "Erogazione bolletta": "facoltativa",
                "Info": "facoltativa"}
        example = ["Luce", "Fornitore Alfa", "Casa Fissa 12", "Fisso", 0.121, 9, 12, "Mensile", ""]

    for j, c in enumerate(cols, start=1):
        ws.cell(row=1, column=j, value=c)
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    _style_header(ws, 1, len(cols))
    ws.freeze_panes = "A2"

    n_rows = 0
    if data is not None:
        n_rows = len(data)
        for i, row in enumerate(data.itertuples(index=False), start=2):
            for j, v in enumerate(row, start=1):
                if isinstance(v, float) and np.isnan(v):
                    v = None
                if isinstance(v, pd.Timestamp):
                    v = v.to_pydatetime()
                cell = ws.cell(row=i, column=j, value=None if v == "" else v)
                cell.font, cell.border = BODY_FONT, BORDER
    for i in range(2, max(n_rows + 2, 502)):
        for j, c in enumerate(cols, start=1):
            cell = ws.cell(row=i, column=j)
            if "Prezzo" in c:
                cell.number_format = "0.0000"
            elif c.startswith("CCV"):
                cell.number_format = "0.00"
            elif c == "Mese prima fornitura":
                cell.number_format = "mm/yyyy"
    dv_tipo = DataValidation(type="list", formula1='"Luce,Gas"', allow_blank=True)
    dv_fv = DataValidation(type="list", formula1='"Fisso,Variabile"', allow_blank=True)
    ws.add_data_validation(dv_tipo)
    ws.add_data_validation(dv_fv)
    dv_tipo.add("A2:A1000")
    for name, formula in (("Cliente", '"Sì,No"'), ("Status compensi", '"Da ricevere,Ricevuto"')):
        if name in cols:
            letter = get_column_letter(cols.index(name) + 1)
            dv = DataValidation(type="list", formula1=formula, allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{letter}2:{letter}1000")
    for name in ("Fisso/Variabile", "Fisso/Variabile Precedente"):
        if name in cols:
            letter = get_column_letter(cols.index(name) + 1)
            dv_fv.add(f"{letter}2:{letter}1000")

    # Foglio con la legenda: l'app lo ignora in lettura
    wi = wb.create_sheet("Istruzioni")
    _put(wi, "A1", f"Come compilare il file {kind}", TITLE_FONT)
    _put(wi, "A3", f"Compila il foglio '{ws.title}' a partire dalla riga 2, una riga per ogni "
                   + ("cliente (una per ogni fornitura: luce e gas sono due righe)." if kind == "clienti" else "offerta."))
    _put(wi, "A4", "Non cambiare i nomi delle colonne. Il foglio 'Istruzioni' non viene letto.")
    _put(wi, "A6", "Colonne", BOLD)
    r = 7
    for name, desc in info.items():
        _put(wi, f"A{r}", name, BOLD)
        _put(wi, f"B{r}", desc)
        r += 1
    r += 1
    _put(wi, f"A{r}", "Valori ammessi", BOLD)
    _put(wi, f"B{r}", "Luce/Gas: Luce oppure Gas. Fisso/Variabile: Fisso oppure Variabile. Stesse unità nei due file.")
    r += 2
    _put(wi, f"A{r}", "Esempio di riga", BOLD)
    r += 1
    for j, c in enumerate(cols, start=1):
        wi.cell(row=r, column=j, value=c)
    _style_header(wi, r, len(cols))
    r += 1
    for j, v in enumerate(example, start=1):
        cell = wi.cell(row=r, column=j, value=v.to_pydatetime() if isinstance(v, pd.Timestamp) else v)
        cell.font, cell.border, cell.fill = BODY_FONT, BORDER, INPUT_FILL
        if isinstance(v, pd.Timestamp):
            cell.number_format = "mm/yyyy"
    _put(wi, f"A{r + 2}", f"Le celle gialle sono solo un esempio: scrivi i tuoi dati nel foglio '{ws.title}'.", NOTE_FONT)
    wi.column_dimensions["A"].width = 26
    wi.column_dimensions["B"].width = 22
    for col in "CDEFGHIJKLMNOPQ":
        wi.column_dimensions[col].width = 16
    return wb


def template_workbook(kind: str) -> bytes:
    return _bytes(_data_workbook(kind, None))


def sample_workbook(kind: str) -> bytes:
    return _bytes(_data_workbook(kind, sample_customers_raw() if kind == "clienti" else sample_suppliers_raw()))


# ------------------------------------------------------------------------------
# Tabelle con intestazioni leggibili (usate a schermo e nell'Excel)
# ------------------------------------------------------------------------------

def _title(series: pd.Series) -> pd.Series:
    """'LUCE' -> 'Luce'; tollera colonne vuote o numeriche"""
    return series.astype(object).map(lambda v: v.title() if isinstance(v, str) else v)


def _month(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series).map(lambda v: "" if pd.isna(v) else f"{v:%m/%Y}").astype(object)


def results_table(cmp: Comparison) -> pd.DataFrame:
    c = cmp.customers
    return pd.DataFrame({
        "Riga": c["RIGA"], "Nome": c["NOME"], "Cognome": c["COGNOME"], "Info": c["INFO"],
        "Tipo": _title(c["TIPO"]), "Tipologia prezzo": _title(c["TIPO_PREZZO"]),
        "Fornitore attuale": c["FORNITORE_ATTUALE"], "Prezzo attuale": c["PREZZO_ATTUALE"], "Unità": c["UNITA"],
        "CCV attuale": c["CCV_ATTUALE"], "Scadenza contratto": _month(c["SCADENZA"]),
        "Esito": c["ESITO"].map(ESITO_LABELS), "Priorità": c["PRIORITA"].map(PRIORITA_LABELS).fillna(""),
        "Miglior fornitore": c["MIGLIOR_FORNITORE"], "Offerta": c["MIGLIORE_OFFERTA"],
        "Tipologia offerta": _title(c["TIPO_PREZZO_OFFERTA"]), "Prezzo migliore offerta": c["PREZZO_MIGLIORE"],
        "CCV migliore offerta": c["CCV_MIGLIORE"], "Risparmio unitario": c["RISPARMIO_UNITARIO"],
        "Risparmio %": c["RISPARMIO_PCT"], "Risparmio annuo stimato (€)": c["RISPARMIO_ANNUO"],
        "Offerte più convenienti": c["N_CONVENIENTI"], "Consumo annuo usato": c["CONSUMO_EFF"],
        "Consumo ipotizzato": c["CONSUMO_STIMATO"].map({True: "Sì", False: ""}), "Note": c["NOTE"],
    })


def opportunities_table(cmp: Comparison) -> pd.DataFrame:
    """Clienti con un'offerta più conveniente, ordinati per priorità e risparmio"""
    c = cmp.customers[cmp.customers["ESITO"] == "ALERT"].copy()
    c["_rank"] = c["PRIORITA"].map(PRIORITA_RANK)
    c = c.sort_values(["_rank", "RISPARMIO_PCT"], ascending=[True, False])
    return pd.DataFrame({
        "Riga": c["RIGA"], "Priorità": c["PRIORITA"].map(PRIORITA_LABELS), "Nome": c["NOME"], "Cognome": c["COGNOME"],
        "Info": c["INFO"], "Tipo": _title(c["TIPO"]), "Tipologia prezzo": _title(c["TIPO_PREZZO"]),
        "Fornitore attuale": c["FORNITORE_ATTUALE"], "Prezzo attuale": c["PREZZO_ATTUALE"], "Unità": c["UNITA"],
        "Miglior fornitore": c["MIGLIOR_FORNITORE"], "Offerta": c["MIGLIORE_OFFERTA"],
        "Prezzo migliore offerta": c["PREZZO_MIGLIORE"], "Risparmio %": c["RISPARMIO_PCT"],
        "Risparmio annuo stimato (€)": c["RISPARMIO_ANNUO"], "Scadenza contratto": _month(c["SCADENZA"]),
        "Mesi alla scadenza": c["MESI_A_SCADENZA"], "Motivo": c["MOTIVO"],
    }).reset_index(drop=True)


def alternatives_table(cmp: Comparison) -> pd.DataFrame:
    a = cmp.alternatives
    names = cmp.customers.set_index("RIGA")["CLIENTE"]
    return pd.DataFrame({
        "Riga cliente": a["RIGA_CLIENTE"], "Cliente": a["RIGA_CLIENTE"].map(names), "Tipo": _title(a["TIPO"]),
        "Prezzo attuale": a["PREZZO_ATTUALE"], "Fornitore": a["FORNITORE"], "Offerta": a["OFFERTA"],
        "Tipologia offerta": _title(a["TIPO_PREZZO_OFFERTA"]), "Prezzo offerta": a["PREZZO_OFFERTA"],
        "Unità": a["UNITA"], "CCV offerta": a["CCV_OFFERTA"], "Durata offerta (mesi)": a["DURATA_OFFERTA"],
        "Erogazione": a["EROGAZIONE_OFFERTA"], "Info offerta": a["INFO_OFFERTA"],
        "Risparmio unitario": a["RISPARMIO_UNITARIO"], "Risparmio %": a["RISPARMIO_PCT"],
        "Risparmio annuo stimato (€)": a["RISPARMIO_ANNUO"],
    })


def offers_table(cmp: Comparison) -> pd.DataFrame:
    o = cmp.offers
    return pd.DataFrame({
        "Fornitore": o["FORNITORE"], "Offerta": o["OFFERTA"], "Tipo": _title(o["TIPO"]),
        "Tipologia prezzo": _title(o["TIPO_PREZZO"]), "Prezzo": o["PREZZO"], "Unità": o["UNITA"], "CCV": o["CCV"],
        "Durata (mesi)": o["DURATA"], "Erogazione": o["EROGAZIONE"], "Info": o["INFO"],
        "Clienti per cui conviene": o["N_CLIENTI_CONVENIENTI"], "Clienti confrontabili": o["N_CLIENTI_CONFRONTABILI"],
    })


def backtest_table(bt: Backtest) -> pd.DataFrame:
    t = bt.table
    return pd.DataFrame({
        "Riga": t["RIGA"], "Nome": t["NOME"], "Cognome": t["COGNOME"], "Info": t["INFO"], "Tipo": _title(t["TIPO"]),
        "Fornitore precedente": t["FORNITORE_PREC"], "Fornitore attuale": t["FORNITORE_ATTUALE"],
        "Tipologia precedente": _title(t["TIPO_PREZZO_PREC"]), "Tipologia attuale": _title(t["TIPO_PREZZO"]),
        "Prezzo precedente": t["PREZZO_PREC"], "Prezzo attuale": t["PREZZO_ATTUALE"], "Unità": t["UNITA"],
        "Variazione prezzo": t["VAR_PREZZO"], "Variazione prezzo %": t["VAR_PREZZO_PCT"],
        "CCV precedente": t["CCV_PREC"], "CCV attuale": t["CCV_ATTUALE"],
        "Costo annuo precedente (€)": t["COSTO_PREC"], "Costo annuo attuale (€)": t["COSTO_ATTUALE"],
        "Variazione costo annuo (€)": t["VAR_COSTO"], "Variazione costo %": t["VAR_COSTO_PCT"],
        "Prezzo migliore offerta": t["PREZZO_MIGLIORE"], "Costo annuo con migliore offerta (€)": t["COSTO_MIGLIORE"],
        "Esito": t["ESITO_BT"].map(BT_LABELS),
    })


def prospects_table(cmp: Comparison) -> pd.DataFrame:
    """Prospect (Cliente = No): prima quelli da contattare, poi per scadenza più vicina"""
    p = cmp.prospects.copy()
    if p.empty:
        return pd.DataFrame(columns=["Riga", "Avviso"])
    p["_rank"] = p["AVVISO"].map(AVVISO_RANK)
    p = p.sort_values(["_rank", "MESI_A_SCADENZA", "RISPARMIO_PCT"], ascending=[True, True, False], na_position="last")
    return pd.DataFrame({
        "Riga": p["RIGA"], "Avviso": p["AVVISO"].map(AVVISO_LABELS), "Nome": p["NOME"], "Cognome": p["COGNOME"],
        "Info": p["INFO"], "Motivo": p["MOTIVO"], "Tipo": _title(p["TIPO"]), "Tipologia prezzo": _title(p["TIPO_PREZZO"]),
        "Fornitore attuale": p["FORNITORE_ATTUALE"], "Prezzo attuale": p["PREZZO_ATTUALE"], "Unità": p["UNITA"],
        "Esito": p["ESITO"].map(ESITO_LABELS), "Miglior fornitore": p["MIGLIOR_FORNITORE"],
        "Offerta": p["MIGLIORE_OFFERTA"], "Prezzo migliore offerta": p["PREZZO_MIGLIORE"],
        "Risparmio %": p["RISPARMIO_PCT"], "Scadenza contratto": _month(p["SCADENZA"]),
        "Mesi alla scadenza": p["MESI_A_SCADENZA"],
    }).reset_index(drop=True)


def compensi_table(comp: Compensi) -> pd.DataFrame:
    t = comp.table
    return pd.DataFrame({
        "Riga": t["RIGA"], "Nome": t["NOME"], "Cognome": t["COGNOME"], "Info": t["INFO"], "Tipo": _title(t["TIPO"]),
        "Tipologia prezzo": _title(t["TIPO_PREZZO"]), "Fornitore": t["FORNITORE"],
        "Mese prima fornitura": _month(t["MESE_INIZIO"]), "Status compensi": t["STATUS"].map(STATUS_LABELS),
        "Compenso lordo (€)": t["LORDO"], "Tasse (€)": t["TASSE"], "Compenso netto (€)": t["NETTO"],
    })


# ------------------------------------------------------------------------------
# Scrittura dello status compensi nel file clienti
# ------------------------------------------------------------------------------

def _customers_file_frame(res, overrides: dict) -> pd.DataFrame:
    """Tabella nel formato del file clienti, ricostruita dai dati letti (usata quando non c'è un .xlsx da aggiornare)"""
    d = res.data
    status = [STATUS_LABELS[overrides.get(int(r), s)] if a else None
              for r, s, a in zip(d["RIGA"], d["STATUS_COMPENSI"], d["CLIENTE_ATTIVO"])]
    return pd.DataFrame({
        "Luce/Gas": _title(d["TIPO"]), "Nome": d["NOME"], "Cognome": d["COGNOME"],
        "Fisso/Variabile": _title(d["TIPO_PREZZO"]), "Prezzo": d["PREZZO"], "CCV": d["CCV"],
        "Fornitore attuale": d["FORNITORE"], "Durata contratto in mesi": d["DURATA"],
        "Mese prima fornitura": d["MESE_INIZIO"], "Erogazione bolletta": d["EROGAZIONE"], "Info": d["INFO"],
        "Fisso/Variabile Precedente": _title(d["TIPO_PREZZO_PREC"]), "Prezzo Precedente": d["PREZZO_PREC"],
        "CCV Precedente": d["CCV_PREC"], "Fornitore Precedente": d["FORNITORE_PREC"],
        "Cliente": d["CLIENTE_ATTIVO"].map({True: "Sì", False: "No"}), "Status compensi": status,
    })


def updated_customers_workbook(res, overrides: dict | None = None) -> bytes:
    """Excel clienti con la colonna "Status compensi" aggiornata. Se il file caricato è un .xlsx lo modifica in
    place (formati e menu a tendina restano); altrimenti (CSV, dati di esempio) ne crea uno nuovo."""
    from .loader import CUSTOMER_ALIASES, norm_header

    overrides = overrides or {}
    path = Path(res.path) if res.path else None
    if path is None or path.suffix.lower() != ".xlsx" or not path.exists():
        return _bytes(_data_workbook("clienti", _customers_file_frame(res, overrides)))

    wb = load_workbook(path)
    ws = wb[res.sheet] if res.sheet in wb.sheetnames else wb.active
    headers = {norm_header(c.value): c.column for c in ws[1] if c.value is not None}
    col = next((headers[a] for a in CUSTOMER_ALIASES["STATUS_COMPENSI"] if a in headers), None)
    if col is None:                                              # la colonna non c'è ancora: la aggiungo
        col = ws.max_column + 1
        head, left = ws.cell(row=1, column=col, value="Status compensi"), ws.cell(row=1, column=col - 1)
        for attr in ("font", "fill", "border", "alignment"):
            setattr(head, attr, copy(getattr(left, attr)))
        ws.column_dimensions[get_column_letter(col)].width = 18
    for riga, status, active in zip(res.data["RIGA"], res.data["STATUS_COMPENSI"], res.data["CLIENTE_ATTIVO"]):
        if not active:
            continue                                             # i prospect non hanno compensi
        cell = ws.cell(row=int(riga), column=col)
        cell.value = STATUS_LABELS[overrides.get(int(riga), status)]
        if col > 1:
            neighbour = ws.cell(row=int(riga), column=col - 1)
            for attr in ("font", "border", "alignment"):
                setattr(cell, attr, copy(getattr(neighbour, attr)))
    letter = get_column_letter(col)
    already = any(d.formula1 == '"Da ricevere,Ricevuto"' and f"{letter}2" in d.sqref
                  for d in ws.data_validations.dataValidation)
    if not already:                                             # il menu a tendina c'è già se la colonna esisteva
        dv = DataValidation(type="list", formula1='"Da ricevere,Ricevuto"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{letter}2:{letter}1000")
    return _bytes(wb)


# ------------------------------------------------------------------------------
# Excel dei risultati
# ------------------------------------------------------------------------------

def results_workbook(cmp: Comparison | None, issues: pd.DataFrame | None = None,
                     bt: Backtest | None = None, compensi: Compensi | None = None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Riepilogo"
    _put(ws, "A1", "Confronto forniture energia", TITLE_FONT)
    _put(ws, "A2", f"Generato il {datetime.now():%d/%m/%Y alle %H:%M}", NOTE_FONT)
    if cmp is None:
        _put(ws, "A4", "Nessun dato: carica i file dei clienti e dei fornitori.")
        return _bytes(wb)

    s = cmp.summary
    nan = lambda v: None if v is None or (isinstance(v, float) and np.isnan(v)) else v  # noqa: E731
    _put(ws, "A4", "Parametri", BOLD)
    params = [
        ("Confronto per tipologia di prezzo", "Solo stessa tipologia (fisso con fisso, variabile con variabile)"
         if cmp.same_price_type else "Qualsiasi tipologia", None),
        ("Soglia minima di risparmio", cmp.min_saving_pct / 100, "0.0%"),
        ("Criterio di confronto", "Costo annuo stimato (prezzo x consumo + CCV)" if cmp.include_ccv
         else "Prezzo unitario", None),
        ("CCV espressa in", "euro al mese" if cmp.ccv_factor == 12 else "euro all'anno", None),
        ("Consumo ipotizzato luce (kWh/anno)", cmp.default_consumption.get("LUCE") or None, "#,##0"),
        ("Consumo ipotizzato gas (Smc/anno)", cmp.default_consumption.get("GAS") or None, "#,##0"),
        ("Priorità alta se risparmio almeno", cmp.priority_high_pct / 100, "0.0%"),
        ("... oppure contratto in scadenza entro (mesi)", cmp.expiry_months, "0"),
    ]
    r = 5
    for label, value, fmt in params:
        _put(ws, f"A{r}", label)
        _put(ws, f"B{r}", value, fmt=fmt)
        r += 1
    r += 1
    _put(ws, f"A{r}", "Confronto con i fornitori", BOLD)
    r += 1
    kpis = [
        ("Clienti analizzati", s["n"], "0"),
        ("Con un'offerta più conveniente (alert)", s["n_alert"], "0"),
        ("   di cui priorità alta / media / bassa", f"{s['n_alta']} / {s['n_media']} / {s['n_bassa']}", None),
        ("Già convenienti", s["n_ok"], "0"),
        ("Non confrontabili", s["n_nd"], "0"),
        ("Risparmio medio sui clienti con alert", nan(s["risparmio_medio_pct"]) and s["risparmio_medio_pct"] / 100, "0.0%"),
        ("Risparmio annuo stimato (€)", nan(s["risparmio_annuo"]), "#,##0.00"),
        ("   di cui su consumo ipotizzato (n. clienti)", s["n_alert_consumo_ipotizzato"], "0"),
    ]
    for label, value, fmt in kpis:
        _put(ws, f"A{r}", label)
        _put(ws, f"B{r}", value, fmt=fmt)
        r += 1
    if bt is not None:
        b = bt.summary
        r += 1
        _put(ws, f"A{r}", "Backtesting (prima → ora)", BOLD)
        r += 1
        for label, value, fmt in [
            ("Clienti con dati precedenti", b["n_con_dati"], "0"),
            ("Pagano di più di prima", b["n_peggiorati"], "0"),
            ("Pagano meno di prima", b["n_migliorati"], "0"),
            ("Invariati", b["n_invariati"], "0"),
            ("Variazione media", nan(b["var_media_pct"]) and b["var_media_pct"] / 100, "0.0%"),
            ("Impatto annuo stimato (€, + = più caro di prima)", nan(b["impatto_annuo"]), "#,##0.00"),
            ("Clienti che hanno cambiato fornitore", b["n_cambi_fornitore"], "0"),
        ]:
            _put(ws, f"A{r}", label)
            _put(ws, f"B{r}", value, fmt=fmt)
            r += 1
    if compensi is not None:
        c = compensi.summary
        r += 1
        _put(ws, f"A{r}", f"Compensi ({c['lordo_contratto']:.2f} € lordi a contratto, tasse {c['tax_rate'] * 100:g}%)".replace(".", ","), BOLD)
        r += 1
        for label, value, fmt in [
            ("Contratti", c["n"], "0"),
            ("Già maturato: lordo (€)", c["lordo_ricevuto"], "#,##0.00"),
            ("Già maturato: netto (€)", c["netto_ricevuto"], "#,##0.00"),
            ("Da maturare: lordo (€)", c["lordo_da_ricevere"], "#,##0.00"),
            ("Da maturare: netto (€)", c["netto_da_ricevere"], "#,##0.00"),
            ("Totale: lordo (€)", c["lordo_totale"], "#,##0.00"),
            ("Totale: netto (€)", c["netto_totale"], "#,##0.00"),
        ]:
            _put(ws, f"A{r}", label)
            _put(ws, f"B{r}", value, fmt=fmt)
            r += 1
    if cmp.prospect_summary.get("n"):
        ps = cmp.prospect_summary
        r += 1
        _put(ws, f"A{r}", "Prospect (contratti non ancora sottoscritti)", BOLD)
        r += 1
        for label, value in [("Prospect", ps["n"]), ("Da contattare", ps["n_contattare"]),
                             (f"   di cui contratto in scadenza entro {cmp.prospect_expiry_months:g} mesi", ps["n_scadenza"]),
                             (f"   di cui risparmio almeno {cmp.prospect_min_saving_pct:g}%", ps["n_risparmio"]),
                             ("Da monitorare", ps["n_monitorare"]), ("Non valutabili", ps["n_nd"])]:
            _put(ws, f"A{r}", label)
            _put(ws, f"B{r}", value, fmt="0")
            r += 1
    r += 1
    _put(ws, f"A{r}", "Nota", BOLD)
    _put(ws, f"A{r + 1}", DISCLAIMER, NOTE_FONT).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(f"A{r + 1}:D{r + 6}")
    for row in ws.iter_rows(min_row=5, max_row=r):
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 52

    res = _pct(results_table(cmp))
    for col in ("Info", "Fornitore attuale", "CCV attuale", "Scadenza contratto"):
        if res[col].isna().all() or not res[col].astype(bool).any():
            res = res.drop(columns=[col])
    _write_df(wb.create_sheet("Confronto"), res,
              widths={"Esito": 24, "Note": 38, "Miglior fornitore": 20, "Offerta": 20, "Cognome": 16, "Nome": 14,
                      "Fornitore attuale": 20, "Info": 18})
    _write_df(wb.create_sheet("Opportunità"), _pct(opportunities_table(cmp)),
              widths={"Motivo": 60, "Miglior fornitore": 20, "Offerta": 20, "Fornitore attuale": 20, "Info": 18})
    if bt is not None:
        _write_df(wb.create_sheet("Backtesting"), _pct(backtest_table(bt)),
                  widths={"Esito": 24, "Fornitore precedente": 20, "Fornitore attuale": 20, "Info": 18,
                          "Costo annuo con migliore offerta (€)": 20})
    if len(cmp.prospects):
        _write_df(wb.create_sheet("Prospect"), _pct(prospects_table(cmp)),
                  widths={"Motivo": 70, "Miglior fornitore": 20, "Offerta": 20, "Fornitore attuale": 20, "Info": 18,
                          "Avviso": 16, "Esito": 24})
    if compensi is not None:
        _write_df(wb.create_sheet("Compensi"), compensi_table(compensi),
                  widths={"Status compensi": 16, "Fornitore": 20, "Info": 18})
    _write_df(wb.create_sheet("Alternative"), _pct(alternatives_table(cmp)),
              widths={"Cliente": 22, "Fornitore": 20, "Offerta": 20, "Info offerta": 24})
    _write_df(wb.create_sheet("Offerte fornitori"), offers_table(cmp), widths={"Fornitore": 22, "Offerta": 22, "Info": 24})
    if issues is not None and len(issues):
        _write_df(wb.create_sheet("Righe scartate"), issues, widths={"Problema": 80})
    return _bytes(wb)
