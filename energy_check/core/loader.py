"""
Lettura e pulizia dei file Excel/CSV di clienti e fornitori.

Le intestazioni sono riconosciute in modo flessibile (maiuscole, accenti, sinonimi) e i valori
(Luce/Gas, Fisso/Variabile, prezzi con virgola o simbolo €) vengono normalizzati. Le righe che non
si possono usare non bloccano il caricamento: finiscono nella tabella dei "controlli" con il motivo.
"""

from __future__ import annotations

import re
import unicodedata
import warnings
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

COMMODITIES = ("LUCE", "GAS")
PRICE_TYPES = ("FISSO", "VARIABILE")
UNITS = {"LUCE": "€/kWh", "GAS": "€/Smc"}

COLUMN_LABELS = {
    "TIPO": "Luce/Gas", "NOME": "Nome", "COGNOME": "Cognome", "TIPO_PREZZO": "Fisso/Variabile",
    "PREZZO": "Prezzo", "FORNITORE": "Fornitore", "CONSUMO": "Consumo annuo", "OFFERTA": "Offerta",
    "CCV": "CCV", "DURATA": "Durata contratto in mesi", "MESE_INIZIO": "Mese prima fornitura",
    "EROGAZIONE": "Erogazione bolletta", "INFO": "Info", "TIPO_PREZZO_PREC": "Fisso/Variabile Precedente",
    "PREZZO_PREC": "Prezzo Precedente", "CCV_PREC": "CCV Precedente", "FORNITORE_PREC": "Fornitore Precedente",
    "CLIENTE_FLAG": "Cliente", "STATUS_COMPENSI": "Status compensi",
}

_TIPO = {"tipo", "tipo_fornitura", "fornitura", "commodity", "servizio", "luce_gas", "luce_o_gas",
         "energia", "tipo_energia", "utenza", "tipo_utenza"}
_TIPO_PREZZO = {"tipo_prezzo", "tipologia_prezzo", "prezzo_fisso_variabile", "fisso_variabile",
                "fisso_o_variabile", "tipo_tariffa", "tipologia_tariffa", "tipologia", "tariffa",
                "fisso_var", "prezzo_tipo", "tipo_offerta"}
_PREZZO = {"prezzo", "prezzo_fisso", "prezzo_attuale", "prezzo_unitario", "prezzo_kwh", "prezzo_smc",
           "costo", "costo_unitario", "prezzo_materia_prima", "importo", "prezzo_eur", "prezzo_euro",
           "prezzo_fisso_euro", "prezzo_fisso_eur"}

_CCV = {"ccv", "costo_commercializzazione_vendita", "corrispettivo_commercializzazione_vendita"}
_DURATA = {"durata_contratto_in_mesi", "durata_contratto", "durata_mesi", "durata", "mesi_contratto"}
_EROGAZIONE = {"erogazione_bolletta", "erogazione", "fatturazione", "periodicita_bolletta"}
_INFO = {"info", "note", "note_cliente", "informazioni"}

CUSTOMER_ALIASES = {
    "TIPO": _TIPO,
    "NOME": {"nome", "nome_cliente"},
    "COGNOME": {"cognome", "cognome_cliente"},
    "TIPO_PREZZO": _TIPO_PREZZO,
    "PREZZO": _PREZZO,
    "FORNITORE": {"fornitore", "fornitore_attuale", "gestore", "gestore_attuale"},
    "CONSUMO": {"consumo", "consumo_annuo", "consumo_annuale", "consumo_annuo_stimato", "consumi",
                "consumo_stimato"},
    "CCV": _CCV,
    "DURATA": _DURATA,
    "MESE_INIZIO": {"mese_prima_fornitura", "data_prima_fornitura", "inizio_fornitura", "data_inizio",
                    "mese_inizio_fornitura"},
    "EROGAZIONE": _EROGAZIONE,
    "INFO": _INFO,
    "TIPO_PREZZO_PREC": {"fisso_variabile_precedente", "tipo_prezzo_precedente", "tipologia_precedente",
                         "tipo_prezzo_prec"},
    "PREZZO_PREC": {"prezzo_precedente", "prezzo_prec"},
    "CCV_PREC": {"ccv_precedente", "ccv_prec"},
    "FORNITORE_PREC": {"fornitore_precedente", "fornitore_prec", "gestore_precedente"},
    "CLIENTE_FLAG": {"cliente", "e_cliente", "gia_cliente", "cliente_si_no", "contratto_sottoscritto", "sottoscritto"},
    "STATUS_COMPENSI": {"status_compensi", "stato_compensi", "status_compenso", "stato_compenso", "compensi"},
}
CUSTOMER_REQUIRED = ["TIPO", "NOME", "COGNOME", "TIPO_PREZZO", "PREZZO"]

SUPPLIER_ALIASES = {
    "TIPO": _TIPO,
    "FORNITORE": {"fornitore", "nome_fornitore", "gestore", "societa", "azienda", "venditore"},
    "OFFERTA": {"offerta", "nome_offerta", "prodotto", "piano"},
    "TIPO_PREZZO": _TIPO_PREZZO,
    "PREZZO": _PREZZO,
    "CCV": _CCV,
    "DURATA": _DURATA,
    "EROGAZIONE": _EROGAZIONE,
    "INFO": _INFO,
}
SUPPLIER_REQUIRED = ["TIPO", "FORNITORE", "TIPO_PREZZO", "PREZZO"]

_IGNORED_SHEETS = {"istruzioni", "legenda", "readme", "info", "note"}

ISSUE_COLUMNS = ["File", "Riga", "Problema"]


@dataclass
class LoadResult:
    """Dati puliti + righe scartate + corrispondenza tra colonne del file e colonne attese"""
    data: pd.DataFrame
    issues: pd.DataFrame
    n_rows: int                 # righe con dati nel file (prima degli scarti)
    columns: dict               # colonna canonica -> intestazione trovata nel file
    sheet: str | None
    filename: str
    path: str | None = None     # file originale caricato (serve per scrivere lo status dei compensi)


# ------------------------------------------------------------------------------
# Normalizzazione di intestazioni e valori
# ------------------------------------------------------------------------------

def _ascii_lower(text) -> str:
    return unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode().lower()


def norm_header(text) -> str:
    """'Prezzo Fisso/Variabile ' -> 'prezzo_fisso_variabile'"""
    return re.sub(r"[^a-z0-9]+", "_", _ascii_lower(text)).strip("_")


def _key(value) -> str:
    return re.sub(r"[^a-z0-9]+", " ", _ascii_lower(value)).strip()


def is_blank(value) -> bool:
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return isinstance(value, str) and not value.strip()


def parse_commodity(value) -> str | None:
    """Luce / Gas (anche 'energia elettrica', 'EE', 'metano'...) -> 'LUCE' | 'GAS' | None"""
    k = _key(value)
    if not k:
        return None
    if k in {"luce", "ee", "power", "electricity"} or "elettric" in k or k.startswith("luce"):
        return "LUCE"
    if k in {"gas", "metano"} or "metano" in k or k.startswith("gas"):
        return "GAS"
    return None


def parse_price_type(value) -> str | None:
    """Fisso / Variabile (anche 'fix', 'indicizzato'...) -> 'FISSO' | 'VARIABILE' | None"""
    k = _key(value)
    if not k:
        return None
    if k in {"f", "fix", "fixed"} or k.startswith("fiss"):
        return "FISSO"
    if k in {"v", "var", "variable"} or k.startswith("variab") or k.startswith("indicizz"):
        return "VARIABILE"
    return None


def parse_number(value) -> float:
    """'0,1250' | '€ 0,125/kWh' | '1.234,56' | 0.125 -> float (NaN se vuoto o illeggibile)"""
    if is_blank(value):
        return np.nan
    if isinstance(value, (int, float, np.number)) and not isinstance(value, bool):
        return float(value)
    s = re.sub(r"[^0-9,.\-]", "", str(value))
    if not s or s in {"-", ".", ","}:
        return np.nan
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return np.nan


def parse_yes_no(value, default: bool = True) -> bool | None:
    """Sì/No (anche 'si', 's', 'yes', 'x'...) -> True/False; vuoto -> default; altro -> None"""
    if is_blank(value):
        return default
    k = _key(value)
    if not k:
        return default
    if k in {"si", "s", "yes", "y", "true", "vero", "1", "x", "ok"}:
        return True
    if k in {"no", "n", "false", "falso", "0"}:
        return False
    return None


def parse_status(value) -> str | None:
    """Status compensi: 'Ricevuto' -> RICEVUTO; 'Da ricevere' o vuoto -> DA_RICEVERE; altro -> None"""
    if is_blank(value):
        return "DA_RICEVERE"
    k = _key(value)
    if not k or k in {"da ricevere", "da incassare", "da pagare", "in attesa", "da ricevuto", "non ricevuto"}:
        return "DA_RICEVERE"
    if k in {"ricevuto", "ricevuti", "incassato", "pagato", "ricevuta"}:
        return "RICEVUTO"
    return None


def parse_month(value):
    """Data o mese ('01/12/2026', '12/2026', cella data di Excel) -> Timestamp, NaT se vuoto o illeggibile"""
    if is_blank(value):
        return pd.NaT
    if isinstance(value, (int, float, np.number)) and not isinstance(value, bool):
        ts = pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(value))  # numero seriale di Excel
    else:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            ts = pd.to_datetime(value, errors="coerce", dayfirst=True)
    if pd.isna(ts) or not 1990 <= ts.year <= 2100:
        return pd.NaT
    return pd.Timestamp(ts)


def _positive(value) -> float:
    """Numero > 0, altrimenti NaN"""
    n = parse_number(value)
    return n if not np.isnan(n) and n > 0 else np.nan


def _non_negative(value) -> float:
    n = parse_number(value)
    return n if not np.isnan(n) and n >= 0 else np.nan


def _text(value) -> str:
    return "" if is_blank(value) else re.sub(r"\s+", " ", str(value)).strip()


# ------------------------------------------------------------------------------
# Lettura grezza del file
# ------------------------------------------------------------------------------

def read_raw(path, preferred: tuple[str, ...] = ()) -> tuple[pd.DataFrame, str | None]:
    """Legge Excel (.xlsx/.xlsm) o CSV. Con più fogli sceglie quello indicato o il primo con dati,
    saltando 'Istruzioni'. Ritorna (tabella grezza, nome del foglio)."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext in {".csv", ".txt"}:
        last_err = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(p, sep=None, engine="python", dtype=object, encoding=enc)
                return _drop_empty(df), None
            except UnicodeDecodeError as e:
                last_err = e
        raise ValueError(f"Impossibile leggere il CSV: {last_err}")
    if ext in {".xlsx", ".xlsm"}:
        sheets = pd.read_excel(p, sheet_name=None, dtype=object)
        candidates = {name: _drop_empty(df) for name, df in sheets.items()
                      if norm_header(name) not in _IGNORED_SHEETS}
        if not candidates:
            raise ValueError("Il file non contiene fogli con dati")
        for name in candidates:
            if norm_header(name) in preferred and len(candidates[name].columns):
                return candidates[name], name
        for name, df in candidates.items():
            if len(df.columns):
                return df, name
        name, df = next(iter(candidates.items()))
        return df, name
    raise ValueError("Formato non supportato: usa un file .xlsx (Excel) o .csv")


def _drop_empty(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    keep = [not c.lower().startswith("unnamed") or df[c].notna().any() for c in df.columns]
    df = df.loc[:, keep]
    return df.dropna(how="all")


def map_columns(raw: pd.DataFrame, aliases: dict, required: list[str], label: str) -> dict:
    """Associa le colonne attese alle intestazioni del file (ognuna usata una sola volta)"""
    headers = {col: norm_header(col) for col in raw.columns}
    found, used = {}, set()
    for canon, names in aliases.items():
        for col, n in headers.items():
            if col not in used and n in names:
                found[canon] = col
                used.add(col)
                break
    missing = [COLUMN_LABELS[c] for c in required if c not in found]
    if missing:
        raise ValueError(
            f"Nel file {label} mancano le colonne: {', '.join(missing)}. "
            f"Colonne trovate: {', '.join(map(str, raw.columns)) or 'nessuna'}."
        )
    return found


# ------------------------------------------------------------------------------
# Pulizia: clienti
# ------------------------------------------------------------------------------

CUSTOMER_OUT_COLUMNS = ["RIGA", "TIPO", "NOME", "COGNOME", "TIPO_PREZZO", "PREZZO", "CCV", "FORNITORE", "CONSUMO",
                        "DURATA", "MESE_INIZIO", "SCADENZA", "EROGAZIONE", "INFO", "TIPO_PREZZO_PREC", "PREZZO_PREC",
                        "CCV_PREC", "FORNITORE_PREC", "CLIENTE_ATTIVO", "STATUS_COMPENSI"]
SUPPLIER_OUT_COLUMNS = ["RIGA", "TIPO", "FORNITORE", "OFFERTA", "TIPO_PREZZO", "PREZZO", "CCV", "DURATA",
                        "EROGAZIONE", "INFO"]


def prepare_customers(raw: pd.DataFrame, filename: str = "Clienti", sheet: str | None = None) -> LoadResult:
    """Un cliente senza prezzo NON viene scartato: resta in elenco come 'non confrontabile'.
    Si scartano solo righe con valori sbagliati (tipo sconosciuto, prezzo illeggibile o negativo...)."""
    cols = map_columns(raw, CUSTOMER_ALIASES, CUSTOMER_REQUIRED, "clienti")
    rows, issues = [], []
    for idx, r in raw.iterrows():
        riga = int(idx) + 2  # riga di Excel: la 1 è l'intestazione

        def get(k):
            return r[cols[k]] if k in cols else None

        nome, cognome = _text(get("NOME")), _text(get("COGNOME"))
        tipo = parse_commodity(get("TIPO"))
        tipo_prezzo = parse_price_type(get("TIPO_PREZZO"))
        prezzo = parse_number(get("PREZZO"))
        problems = []
        if not nome and not cognome:
            problems.append("nome e cognome mancanti")
        if tipo is None:
            problems.append(f"Luce/Gas non riconosciuto ('{_text(get('TIPO'))}')")
        if tipo_prezzo is None:
            problems.append(f"Fisso/Variabile non riconosciuto ('{_text(get('TIPO_PREZZO'))}')")
        if not is_blank(get("PREZZO")):
            if np.isnan(prezzo):
                problems.append(f"prezzo non leggibile ('{_text(get('PREZZO'))}')")
            elif prezzo <= 0:
                problems.append("prezzo zero o negativo")
        # senza la colonna "Cliente" (o con la cella vuota) la riga è un cliente, come prima
        is_client = parse_yes_no(get("CLIENTE_FLAG"), default=True)
        if is_client is None:
            problems.append(f"Cliente non riconosciuto ('{_text(get('CLIENTE_FLAG'))}'): usa Sì o No")
        status = parse_status(get("STATUS_COMPENSI"))
        if status is None:
            problems.append(f"Status compensi non riconosciuto ('{_text(get('STATUS_COMPENSI'))}'): usa Da ricevere o Ricevuto")
        if problems:
            issues.append({"File": "Clienti", "Riga": riga, "Problema": "; ".join(problems)})
            continue

        durata = _positive(get("DURATA"))
        inizio = parse_month(get("MESE_INIZIO"))
        scadenza = (inizio + pd.DateOffset(months=int(round(durata)))
                    if not pd.isna(inizio) and not np.isnan(durata) else pd.NaT)
        rows.append({
            "RIGA": riga, "TIPO": tipo, "NOME": nome, "COGNOME": cognome, "TIPO_PREZZO": tipo_prezzo,
            "PREZZO": prezzo, "CCV": _non_negative(get("CCV")),
            "FORNITORE": _text(get("FORNITORE")), "CONSUMO": _positive(get("CONSUMO")),
            "DURATA": durata, "MESE_INIZIO": inizio, "SCADENZA": scadenza,
            "EROGAZIONE": _text(get("EROGAZIONE")), "INFO": _text(get("INFO")),
            "TIPO_PREZZO_PREC": parse_price_type(get("TIPO_PREZZO_PREC")) or "",
            "PREZZO_PREC": _positive(get("PREZZO_PREC")), "CCV_PREC": _non_negative(get("CCV_PREC")),
            "FORNITORE_PREC": _text(get("FORNITORE_PREC")),
            "CLIENTE_ATTIVO": bool(is_client), "STATUS_COMPENSI": status,
        })
    data = pd.DataFrame(rows, columns=CUSTOMER_OUT_COLUMNS)
    for col in ("PREZZO", "CCV", "CONSUMO", "DURATA", "PREZZO_PREC", "CCV_PREC"):
        data[col] = data[col].astype(float)
    for col in ("MESE_INIZIO", "SCADENZA"):
        data[col] = pd.to_datetime(data[col])
    data["CLIENTE_ATTIVO"] = data["CLIENTE_ATTIVO"].astype(bool)
    data["CLIENTE"] = (data["NOME"] + " " + data["COGNOME"]).str.strip()
    return LoadResult(data, pd.DataFrame(issues, columns=ISSUE_COLUMNS), len(raw), cols, sheet, filename)


# ------------------------------------------------------------------------------
# Pulizia: fornitori
# ------------------------------------------------------------------------------

def prepare_suppliers(raw: pd.DataFrame, filename: str = "Fornitori", sheet: str | None = None) -> LoadResult:
    cols = map_columns(raw, SUPPLIER_ALIASES, SUPPLIER_REQUIRED, "fornitori")
    rows, issues = [], []
    for idx, r in raw.iterrows():
        riga = int(idx) + 2

        def get(k):
            return r[cols[k]] if k in cols else None

        fornitore = _text(get("FORNITORE"))
        tipo = parse_commodity(get("TIPO"))
        tipo_prezzo = parse_price_type(get("TIPO_PREZZO"))
        prezzo = parse_number(get("PREZZO"))
        problems = []
        if not fornitore:
            problems.append("nome fornitore mancante")
        if tipo is None:
            problems.append(f"Luce/Gas non riconosciuto ('{_text(get('TIPO'))}')")
        if tipo_prezzo is None:
            problems.append(f"Fisso/Variabile non riconosciuto ('{_text(get('TIPO_PREZZO'))}')")
        if is_blank(get("PREZZO")):
            problems.append("prezzo mancante")
        elif np.isnan(prezzo):
            problems.append(f"prezzo non leggibile ('{_text(get('PREZZO'))}')")
        elif prezzo <= 0:
            problems.append("prezzo zero o negativo")
        if problems:
            issues.append({"File": "Fornitori", "Riga": riga, "Problema": "; ".join(problems)})
            continue
        rows.append({
            "RIGA": riga, "TIPO": tipo, "FORNITORE": fornitore, "OFFERTA": _text(get("OFFERTA")),
            "TIPO_PREZZO": tipo_prezzo, "PREZZO": prezzo, "CCV": _non_negative(get("CCV")),
            "DURATA": _positive(get("DURATA")), "EROGAZIONE": _text(get("EROGAZIONE")), "INFO": _text(get("INFO")),
        })
    data = pd.DataFrame(rows, columns=SUPPLIER_OUT_COLUMNS)
    for col in ("PREZZO", "CCV", "DURATA"):
        data[col] = data[col].astype(float)
    return LoadResult(data, pd.DataFrame(issues, columns=ISSUE_COLUMNS), len(raw), cols, sheet, filename)


# ------------------------------------------------------------------------------
# Punti di ingresso da file
# ------------------------------------------------------------------------------

def load_customers(path, filename: str | None = None) -> LoadResult:
    raw, sheet = read_raw(path, preferred=("clienti",))
    res = prepare_customers(raw, filename or Path(path).name, sheet)
    res.path = str(path)
    return res


def load_suppliers(path, filename: str | None = None) -> LoadResult:
    raw, sheet = read_raw(path, preferred=("fornitori",))
    return prepare_suppliers(raw, filename or Path(path).name, sheet)
