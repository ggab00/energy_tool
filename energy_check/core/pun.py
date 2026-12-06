"""
PUN Index GME (Prezzo Unico Nazionale dell'energia elettrica).

Fonte: Gestore dei Mercati Energetici (GME), Mercato del Giorno Prima. Il sito GME offre il download dei prezzi
senza credenziali: un file ZIP con un XML per ogni giorno, con i valori orari (`<Prezzi>`, tag `Ora`) e da 15 minuti
(`<Prezzi15>`, tag `Periodo`), in euro/MWh con la virgola decimale. Non è un'interfaccia documentata e può cambiare:
per questo il modulo non si blocca mai.

  1. scarica solo i giorni che mancano e li salva in una cache su disco (i giorni passati non cambiano)
  2. se il sito non risponde (rete aziendale, proxy) usa la cache
  3. se non c'è nulla usa un dato di riferimento incluso nell'app, dichiarato come tale

Il PUN di un giorno è la media aritmetica dei prezzi orari; il PUN mensile è la media dei giorni del mese.
"""

from __future__ import annotations

import io
import json
import os
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.etree import ElementTree

import pandas as pd

GME_URL = ("https://gme.mercatoelettrico.org/DesktopModules/GmeDownload/API/ExcelDownload/downloadzipfile"
           "?DataInizio={start}&DataFine={end}&Date={end}&Mercato=MGP&Settore=Prezzi&FiltroDate=InizioFine")
GME_HEADERS = {
    "moduleid": "12103",
    "referer": "https://gme.mercatoelettrico.org/en-us/Home/Results/Electricity/MGP/Download?valore=Prezzi",
    "tabid": "1749",
    "userid": "-1",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36",
    "Accept": "*/*",
}
SOURCE_NAME = "Gestore dei Mercati Energetici S.p.A. (GME)"
WINDOW_DAYS = 45          # quanti giorni indietro tenere aggiornati
RETRY_MINUTES = 30        # ogni quanto riprovare se mancano giorni e il sito non risponde
CHUNK_DAYS = 31           # giorni per ogni richiesta

# --- Dato di riferimento incluso nell'app (aggiornato al 04/12/2026) ----------------------------------------
# Medie giornaliere e mensili del PUN in €/MWh, come riportate da siti di settore su dati GME.
SEED_DATE = date(2026, 12, 4)
SEED_DAILY = {  # €/kWh x 1000
    "2026-11-05": 277.637, "2026-11-06": 281.777, "2026-11-07": 259.378, "2026-11-08": 243.306,
    "2026-11-09": 313.512, "2026-11-10": 293.860, "2026-11-11": 270.911, "2026-11-12": 242.335,
    "2026-11-13": 229.275, "2026-11-14": 239.447, "2026-11-15": 233.074, "2026-11-16": 241.242,
    "2026-11-17": 234.850, "2026-11-18": 208.660, "2026-11-19": 218.844, "2026-11-20": 198.372,
    "2026-11-21": 196.260, "2026-11-22": 215.126, "2026-11-23": 225.829, "2026-11-24": 249.717,
    "2026-11-25": 258.158, "2026-11-26": 277.411, "2026-11-27": 287.644, "2026-11-28": 220.637,
    "2026-11-29": 203.273, "2026-11-30": 241.525, "2026-12-01": 244.392, "2026-12-02": 261.154,
    "2026-12-03": 319.888, "2026-12-04": 312.519,
}
SEED_MONTHLY = {
    "2025-12": 115.49, "2026-01": 132.66, "2026-02": 114.41, "2026-03": 143.40, "2026-04": 119.47,
    "2026-05": 119.35, "2026-06": 132.50, "2026-07": 157.04, "2026-08": 180.00, "2026-09": 207.54,
    "2026-10": 230.82, "2026-11": 248.85,
}

MONTHS_IT = ["gen", "feb", "mar", "apr", "mag", "giu", "lug", "ago", "set", "ott", "nov", "dic"]


class PunError(Exception):
    """Il PUN non si è potuto scaricare o leggere"""


@dataclass
class PunData:
    source: str                      # "live" (GME aggiornato) | "seed" (riferimento incluso nell'app)
    day: date | None                 # giorno dell'ultimo valore disponibile (oggi, o l'ultimo prima di oggi)
    day_mwh: float | None
    prev_day_mwh: float | None
    tomorrow_mwh: float | None       # PUN di domani, se GME l'ha già pubblicato
    month_avg_mwh: float | None      # media del mese in corso fino a `day`
    month_days: int
    month_label: str
    prev_month_mwh: float | None
    prev_month_label: str
    daily: pd.DataFrame              # DATA, MWH: ultimi 30 giorni
    monthly: pd.DataFrame            # MESE (primo del mese), ETICHETTA, MWH, PARZIALE
    updated_at: datetime | None      # ultimo download riuscito
    error: str | None = None
    note: str = ""

    @property
    def day_kwh(self) -> float | None:
        return None if self.day_mwh is None else self.day_mwh / 1000

    @property
    def month_avg_kwh(self) -> float | None:
        return None if self.month_avg_mwh is None else self.month_avg_mwh / 1000

    @property
    def day_change_pct(self) -> float | None:
        if self.day_mwh is None or not self.prev_day_mwh:
            return None
        return (self.day_mwh / self.prev_day_mwh - 1) * 100

    @property
    def month_change_pct(self) -> float | None:
        if self.month_avg_mwh is None or not self.prev_month_mwh:
            return None
        return (self.month_avg_mwh / self.prev_month_mwh - 1) * 100


# ------------------------------------------------------------------------------
# Lettura del file GME
# ------------------------------------------------------------------------------

def _number(text) -> float | None:
    """'123,45' | '1.234,56' | '123.45' -> float (None se vuoto o illeggibile)"""
    if text is None:
        return None
    s = str(text).strip()
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_gme_zip(data: bytes) -> dict[date, float]:
    """ZIP del sito GME -> {giorno: PUN medio in €/MWh}. Usa i valori orari; se mancano, quelli da 15 minuti."""
    try:
        archive = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as err:
        raise PunError("GME non ha restituito un file valido (il sito potrebbe essere cambiato)") from err
    hourly: dict[date, list[float]] = {}
    quarters: dict[date, list[float]] = {}
    with archive:
        for name in sorted(archive.namelist()):
            if not name.lower().endswith(".xml"):
                continue
            try:
                root = ElementTree.parse(archive.open(name)).getroot()
            except ElementTree.ParseError as err:
                raise PunError(f"File GME illeggibile: {name}") from err
            for row in root:
                if row.tag not in ("Prezzi", "Prezzi15"):
                    continue
                try:
                    day = datetime.strptime((row.findtext("Data") or "").strip(), "%Y%m%d").date()
                except ValueError:
                    continue
                price = _number(row.findtext("PUN"))
                if price is None:
                    continue
                (hourly if row.tag == "Prezzi" else quarters).setdefault(day, []).append(price)
    out = {}
    for day in set(hourly) | set(quarters):
        values = hourly.get(day) or quarters.get(day)
        out[day] = sum(values) / len(values)
    if not out:
        raise PunError("Il file GME non contiene prezzi nel formato atteso")
    return out


def fetch_gme_zip(start: date, end: date, timeout: float = 20) -> bytes:
    """Scarica lo ZIP dei prezzi MGP da `start` a `end` (inclusi). Usa il proxy di sistema, se configurato."""
    url = GME_URL.format(start=start.strftime("%Y%m%d"), end=end.strftime("%Y%m%d"))
    request = urllib.request.Request(url, headers=GME_HEADERS)
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            return response.read()
    except urllib.error.HTTPError as err:
        raise PunError(f"Il sito GME ha risposto con errore {err.code}") from err
    except (urllib.error.URLError, TimeoutError, OSError) as err:
        raise PunError("Impossibile raggiungere il sito GME (connessione assente o bloccata dalla rete aziendale)") from err


# ------------------------------------------------------------------------------
# Cache su disco
# ------------------------------------------------------------------------------

def default_cache_path() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) / "EnergyCheck" if base else Path.home() / ".energycheck"
    return root / "pun_cache.json"


def _read_cache(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _write_cache(path: Path, cache: dict) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass  # la cache è solo un'ottimizzazione


def _iso(value) -> datetime | None:
    try:
        return datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return None


def _chunks(start: date, end: date, size: int):
    while start <= end:
        stop = min(end, start + timedelta(days=size - 1))
        yield start, stop
        start = stop + timedelta(days=1)


# ------------------------------------------------------------------------------
# Caricamento
# ------------------------------------------------------------------------------

def load_pun(today: date | None = None, *, force: bool = False, now: datetime | None = None,
             cache_path: Path | str | None = None, fetch=fetch_gme_zip, window_days: int = WINDOW_DAYS) -> PunData:
    """PUN aggiornato: scarica i giorni mancanti (se serve), poi costruisce il riepilogo. Non solleva eccezioni."""
    now = now or datetime.now()
    today = today or now.date()
    path = Path(cache_path) if cache_path else default_cache_path()
    cache = _read_cache(path)
    live_days: dict[date, float] = {}
    for key, value in (cache.get("days") or {}).items():
        try:
            live_days[date.fromisoformat(key)] = float(value)
        except (TypeError, ValueError):
            continue

    tomorrow = today + timedelta(days=1)
    wanted = [today - timedelta(days=k) for k in range(window_days, -1, -1)]
    known = set(live_days) | {date.fromisoformat(k) for k in SEED_DAILY}
    missing = [d for d in wanted if d not in known]
    live_recent = any(d >= today - timedelta(days=1) for d in live_days)       # ho oggi o ieri da GME?
    tomorrow_due = tomorrow not in live_days and now.hour >= 13                # il prezzo di domani esce verso le 13
    need = bool(missing) or tomorrow_due or not live_recent

    last_attempt = _iso(cache.get("last_attempt"))
    throttled = last_attempt is not None and now - last_attempt < timedelta(minutes=RETRY_MINUTES)
    error = None
    if need and (force or not throttled):
        cache["last_attempt"] = now.isoformat(timespec="seconds")
        start = min(missing + [today - timedelta(days=2)])
        end = tomorrow if tomorrow_due else today
        try:
            for a, b in _chunks(start, end, CHUNK_DAYS):
                live_days.update(parse_gme_zip(fetch(a, b)))
            cache["last_success"] = now.isoformat(timespec="seconds")
            cache.pop("last_error", None)
        except PunError as err:
            error = str(err)
            cache["last_error"] = error
        cache["days"] = {d.isoformat(): round(v, 6) for d, v in sorted(live_days.items())}
        _write_cache(path, cache)
    elif need:
        error = cache.get("last_error")       # ho già provato da poco: mostro l'esito di allora
    return build_pun(live_days, today, updated_at=_iso(cache.get("last_success")), error=error)


def cached_pun(today: date | None = None, cache_path: Path | str | None = None) -> PunData:
    """Riepilogo dal solo disco (nessuna rete): serve a mostrare subito il PUN mentre si scarica l'aggiornamento"""
    path = Path(cache_path) if cache_path else default_cache_path()
    cache = _read_cache(path)
    days: dict[date, float] = {}
    for key, value in (cache.get("days") or {}).items():
        try:
            days[date.fromisoformat(key)] = float(value)
        except (TypeError, ValueError):
            continue
    return build_pun(days, today or date.today(), updated_at=_iso(cache.get("last_success")),
                     error=cache.get("last_error"))


def month_label(day: date | pd.Timestamp) -> str:
    return f"{MONTHS_IT[day.month - 1]} {str(day.year)[2:]}"


def build_pun(live_days: dict[date, float], today: date, updated_at: datetime | None = None,
              error: str | None = None) -> PunData:
    """Riepilogo del PUN a partire dai giorni scaricati (con il dato di riferimento a coprire i buchi)."""
    days = {date.fromisoformat(k): v for k, v in SEED_DAILY.items()}
    days.update(live_days)                                  # il dato GME scaricato prevale sul riferimento
    published = sorted(d for d in days if d <= today)
    tomorrow = today + timedelta(days=1)
    live = any(d >= today - timedelta(days=1) for d in live_days)

    day = published[-1] if published else None
    day_mwh = days.get(day) if day else None
    prev_mwh = days.get(day - timedelta(days=1)) if day else None

    # media mensile: giorni del mese in corso fino a `day`
    month_days = [d for d in published if day and (d.year, d.month) == (day.year, day.month)]
    month_avg = sum(days[d] for d in month_days) / len(month_days) if month_days else None

    # serie mensile: riferimento + mesi completi calcolati dai giorni + mese in corso (parziale)
    monthly = dict(SEED_MONTHLY)
    by_month: dict[str, list[float]] = {}
    for d in published:
        by_month.setdefault(f"{d.year}-{d.month:02d}", []).append(days[d])
    current_key = f"{day.year}-{day.month:02d}" if day else None
    partial = set()
    for key, values in by_month.items():
        year, month = int(key[:4]), int(key[5:])
        n_days = (date(year + (month == 12), month % 12 + 1, 1) - date(year, month, 1)).days
        if len(values) >= n_days:
            monthly[key] = sum(values) / len(values)
        elif key == current_key:
            monthly[key] = sum(values) / len(values)
            partial.add(key)
    monthly_df = pd.DataFrame({
        "MESE": [pd.Timestamp(f"{k}-01") for k in sorted(monthly)],
        "MWH": [monthly[k] for k in sorted(monthly)],
        "PARZIALE": [k in partial for k in sorted(monthly)],
    })
    monthly_df["ETICHETTA"] = monthly_df["MESE"].map(month_label)
    monthly_df = monthly_df.tail(13).reset_index(drop=True)

    prev_key = None
    if day:
        prev_first = (date(day.year, day.month, 1) - timedelta(days=1)).replace(day=1)
        prev_key = f"{prev_first.year}-{prev_first.month:02d}"
    prev_month = monthly.get(prev_key) if prev_key else None
    prev_label = month_label(date.fromisoformat(prev_key + "-01")) if prev_key else ""

    last30 = [d for d in published][-30:]
    daily_df = pd.DataFrame({"DATA": [pd.Timestamp(d) for d in last30], "MWH": [days[d] for d in last30]})

    note = ""
    if not live:
        note = (f"Valori di riferimento inclusi nell'app, fermi al {SEED_DATE:%d/%m/%Y}: non sono aggiornati. "
                "Con la connessione al sito GME il dato si aggiorna da solo.")
    return PunData(
        source="live" if live else "seed", day=day, day_mwh=day_mwh, prev_day_mwh=prev_mwh,
        tomorrow_mwh=days.get(tomorrow) if tomorrow in live_days else None,
        month_avg_mwh=month_avg, month_days=len(month_days), month_label=month_label(day) if day else "",
        prev_month_mwh=prev_month, prev_month_label=prev_label, daily=daily_df, monthly=monthly_df,
        updated_at=updated_at, error=error, note=note)
