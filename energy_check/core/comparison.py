"""
Confronto tra il prezzo di ogni cliente e le offerte dei fornitori caricati.

Regola base: un'offerta è "più conveniente" quando il suo prezzo unitario è strettamente inferiore a
quello attuale del cliente (a parità di prezzo non scatta l'alert). Si confrontano solo offerte della
stessa commodity (Luce con Luce, Gas con Gas) e, di default, della stessa tipologia di prezzo
(Fisso con Fisso, Variabile con Variabile).

Opzione "includi CCV": il confronto passa dal prezzo unitario al costo annuo stimato
    costo annuo = prezzo x consumo annuo + CCV x 12 (o x 1 se la CCV è già annua)
Il consumo è quello del cliente, se presente nel file, altrimenti un consumo ipotizzato per tipo di fornitura.

Esiti per cliente:
  ALERT  almeno un fornitore è più conveniente (e il risparmio supera la soglia impostata)
  OK     nessun fornitore caricato è più economico
  ND     non confrontabile: prezzo non indicato o nessuna offerta comparabile

Prospect (righe con "Cliente = No": contratti non ancora sottoscritti, di cui si ha l'ultima bolletta):
  non entrano in nessun'altra sezione. Si confrontano come i clienti e ricevono un AVVISO:
  CONTATTARE   il contratto scade (o è scaduto) entro N mesi, oppure esiste un'offerta con risparmio >= soglia
  MONITORARE   nessuna delle due: oggi la loro offerta è ancora buona
  ND           non valutabile (prezzo non indicato o nessuna offerta comparabile)

Priorità delle opportunità (solo clienti ALERT):
  ALTA   risparmio >= soglia alta, oppure contratto scaduto / in scadenza entro N mesi
  MEDIA  risparmio >= 3%
  BASSA  tutti gli altri
"""

from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from .loader import UNITS

ESITO_LABELS = {"ALERT": "Offerta più conveniente", "OK": "Già conveniente", "ND": "Non confrontabile"}
PRIORITA_LABELS = {"ALTA": "Alta", "MEDIA": "Media", "BASSA": "Bassa"}
PRIORITA_RANK = {"ALTA": 0, "MEDIA": 1, "BASSA": 2}

PRIORITY_MEDIUM_PCT = 3.0
DEFAULT_CONSUMPTION = {"LUCE": 2700.0, "GAS": 1400.0}  # cliente tipo domestico (kWh/anno, Smc/anno)

_EPS = 1e-6  # differenze sotto il milionesimo sono arrotondamenti, non risparmio


@dataclass
class Comparison:
    customers: pd.DataFrame     # una riga per cliente con esito, priorità e migliore offerta
    alternatives: pd.DataFrame  # una riga per coppia cliente-offerta più conveniente
    offers: pd.DataFrame        # una riga per offerta dei fornitori, con n. clienti per cui conviene
    same_price_type: bool
    min_saving_pct: float
    summary: dict
    include_ccv: bool = False
    ccv_factor: float = 12.0
    default_consumption: dict = field(default_factory=dict)
    priority_high_pct: float = 10.0
    expiry_months: float = 3.0
    prospects: pd.DataFrame = field(default_factory=pd.DataFrame)      # righe "Cliente = No", con AVVISO
    prospect_summary: dict = field(default_factory=dict)
    prospect_expiry_months: float = 3.0
    prospect_min_saving_pct: float = 10.0


AVVISO_LABELS = {"CONTATTARE": "Da contattare", "MONITORARE": "Da monitorare", "ND": "Non valutabile"}
AVVISO_RANK = {"CONTATTARE": 0, "MONITORARE": 1, "ND": 2}


def compare(customers: pd.DataFrame, suppliers: pd.DataFrame, same_price_type: bool = True,
            min_saving_pct: float = 0.0, include_ccv: bool = False, ccv_per_month: bool = True,
            default_consumption: dict | None = None, priority_high_pct: float = 10.0,
            expiry_months: float = 3.0, prospect_expiry_months: float = 3.0,
            prospect_min_saving_pct: float = 10.0, today=None) -> Comparison:
    all_cust = customers.reset_index(drop=True).copy()
    if "CLIENTE_ATTIVO" not in all_cust:
        all_cust["CLIENTE_ATTIVO"] = True
    is_client = all_cust["CLIENTE_ATTIVO"].astype(bool)
    sup = suppliers.reset_index(drop=True).copy()
    min_saving_pct = max(0.0, float(min_saving_pct or 0.0))
    priority_high_pct = float(10.0 if priority_high_pct is None else priority_high_pct)
    expiry_months = float(3.0 if expiry_months is None else expiry_months)
    prospect_expiry_months = float(3.0 if prospect_expiry_months is None else prospect_expiry_months)
    prospect_min_saving_pct = float(10.0 if prospect_min_saving_pct is None else prospect_min_saving_pct)
    ccv_factor = 12.0 if ccv_per_month else 1.0
    today = pd.Timestamp.today().normalize() if today is None else pd.Timestamp(today).normalize()
    dflt = {k: float(v or 0) for k, v in (default_consumption or {}).items()}
    ctx = dict(same_price_type=same_price_type, min_saving_pct=min_saving_pct, include_ccv=include_ccv,
               ccv_factor=ccv_factor, dflt=dflt, today=today)

    # clienti: confronto completo con priorità
    out, alt, offers = _analyze(all_cust[is_client], sup, **ctx)
    alert = out["ESITO"] == "ALERT"
    expiring = out["MESI_A_SCADENZA"].notna() & (out["MESI_A_SCADENZA"] <= expiry_months)
    high = alert & ((out["RISPARMIO_PCT"] >= priority_high_pct) | expiring)
    medium = alert & ~high & (out["RISPARMIO_PCT"] >= PRIORITY_MEDIUM_PCT)
    out["PRIORITA"] = np.select([high, medium, alert], ["ALTA", "MEDIA", "BASSA"], default="")
    out["MOTIVO"] = [_motivo(r, priority_high_pct, expiry_months) for r in out.itertuples()]

    # prospect: stesso confronto, ma con l'avviso "da contattare" (scadenza o risparmio)
    pro, _, _ = _analyze(all_cust[~is_client], sup, **ctx)
    p_expiring = pro["MESI_A_SCADENZA"].notna() & (pro["MESI_A_SCADENZA"] <= prospect_expiry_months)
    p_saving = (pro["ESITO"] == "ALERT") & (pro["RISPARMIO_PCT"] >= prospect_min_saving_pct)
    pro["SCADE_PRESTO"], pro["RISPARMIO_ALTO"] = p_expiring, p_saving
    pro["AVVISO"] = np.select([p_expiring | p_saving, pro["ESITO"] == "ND"], ["CONTATTARE", "ND"], default="MONITORARE")
    pro["MOTIVO"] = [_motivo_prospect(r, prospect_expiry_months, prospect_min_saving_pct) for r in pro.itertuples()]

    return Comparison(out, alt, offers, same_price_type, min_saving_pct, _summary(out), include_ccv, ccv_factor,
                      dflt, priority_high_pct, expiry_months, pro, _prospect_summary(pro),
                      prospect_expiry_months, prospect_min_saving_pct)


def _analyze(customers: pd.DataFrame, suppliers: pd.DataFrame, same_price_type: bool, min_saving_pct: float,
             include_ccv: bool, ccv_factor: float, dflt: dict, today: pd.Timestamp):
    """Confronto di un gruppo di righe (clienti o prospect) con le offerte. Ritorna (esiti, alternative, offerte)."""
    cust = customers.reset_index(drop=True).copy()
    sup = suppliers.reset_index(drop=True).copy()
    if "STATUS_COMPENSI" not in cust:
        cust["STATUS_COMPENSI"] = "DA_RICEVERE"
    if "CLIENTE_ATTIVO" not in cust:
        cust["CLIENTE_ATTIVO"] = True

    # con tabelle vuote le colonne numeriche possono arrivare come object: forzo i tipi
    for col in ("PREZZO", "CONSUMO", "CCV", "PREZZO_PREC", "CCV_PREC"):
        cust[col] = cust[col].astype(float)
    for col in ("PREZZO", "CCV", "DURATA"):
        sup[col] = sup[col].astype(float)
    cust["SCADENZA"] = pd.to_datetime(cust["SCADENZA"])

    # consumo usato per le stime: quello del file, altrimenti l'ipotesi per tipo di fornitura
    default = cust["TIPO"].map(dflt).astype(float)
    default = default.where(default > 0)
    cust["CONSUMO_EFF"] = cust["CONSUMO"].fillna(default)
    cust["CONSUMO_STIMATO"] = cust["CONSUMO"].isna() & cust["CONSUMO_EFF"].notna()
    cust["CCV_ANNUO"] = cust["CCV"] * ccv_factor

    cp = cust[["RIGA", "TIPO", "TIPO_PREZZO", "PREZZO", "CONSUMO_EFF", "CCV_ANNUO"]].rename(columns={
        "RIGA": "RIGA_CLIENTE", "TIPO_PREZZO": "TIPO_PREZZO_CLIENTE", "PREZZO": "PREZZO_ATTUALE"})
    cp = cp[cp["PREZZO_ATTUALE"].notna()]
    if include_ccv:  # senza consumo non si può stimare il costo annuo
        cp = cp[cp["CONSUMO_EFF"].notna()]
    sp = sup[["RIGA", "FORNITORE", "OFFERTA", "TIPO", "TIPO_PREZZO", "PREZZO", "CCV", "DURATA", "EROGAZIONE",
              "INFO"]].rename(columns={
        "RIGA": "RIGA_OFFERTA", "TIPO_PREZZO": "TIPO_PREZZO_OFFERTA", "PREZZO": "PREZZO_OFFERTA",
        "CCV": "CCV_OFFERTA", "DURATA": "DURATA_OFFERTA", "EROGAZIONE": "EROGAZIONE_OFFERTA", "INFO": "INFO_OFFERTA"})

    if same_price_type:
        pairs = cp.merge(sp, left_on=["TIPO", "TIPO_PREZZO_CLIENTE"],
                         right_on=["TIPO", "TIPO_PREZZO_OFFERTA"], how="inner")
    else:
        pairs = cp.merge(sp, on="TIPO", how="inner")

    pairs["RISPARMIO_UNITARIO"] = (pairs["PREZZO_ATTUALE"] - pairs["PREZZO_OFFERTA"]).round(6)
    if include_ccv:
        cost_now = pairs["PREZZO_ATTUALE"] * pairs["CONSUMO_EFF"] + pairs["CCV_ANNUO"].fillna(0)
        cost_off = pairs["PREZZO_OFFERTA"] * pairs["CONSUMO_EFF"] + pairs["CCV_OFFERTA"].fillna(0) * ccv_factor
        pairs["RISPARMIO_ANNUO"] = (cost_now - cost_off).round(6)
        pairs["RISPARMIO_PCT"] = pairs["RISPARMIO_ANNUO"] / cost_now * 100
        saving, sort_cols, ascending = "RISPARMIO_ANNUO", ["RIGA_CLIENTE", "RISPARMIO_ANNUO"], [True, False]
    else:
        pairs["RISPARMIO_ANNUO"] = pairs["RISPARMIO_UNITARIO"] * pairs["CONSUMO_EFF"]
        pairs["RISPARMIO_PCT"] = pairs["RISPARMIO_UNITARIO"] / pairs["PREZZO_ATTUALE"] * 100
        saving, sort_cols, ascending = "RISPARMIO_UNITARIO", ["RIGA_CLIENTE", "PREZZO_OFFERTA"], [True, True]

    alt = pairs[(pairs[saving] > _EPS) & (pairs["RISPARMIO_PCT"] >= min_saving_pct - 1e-9)]
    alt = alt.sort_values(sort_cols + ["FORNITORE", "OFFERTA"], ascending=ascending + [True, True])
    alt = alt.reset_index(drop=True)
    alt["UNITA"] = alt["TIPO"].map(UNITS)

    n_comparable = pairs.groupby("RIGA_CLIENTE").size()
    n_cheaper = alt.groupby("RIGA_CLIENTE").size()
    min_price = pairs.groupby("RIGA_CLIENTE")["PREZZO_OFFERTA"].min()
    best = alt.drop_duplicates("RIGA_CLIENTE", keep="first").set_index("RIGA_CLIENTE")

    out = cust.rename(columns={"PREZZO": "PREZZO_ATTUALE", "FORNITORE": "FORNITORE_ATTUALE", "CCV": "CCV_ATTUALE"})
    out["UNITA"] = out["TIPO"].map(UNITS)
    out["N_CONFRONTABILI"] = out["RIGA"].map(n_comparable).fillna(0).astype(int)
    out["N_CONVENIENTI"] = out["RIGA"].map(n_cheaper).fillna(0).astype(int)
    out["PREZZO_MIN_CONFRONTABILE"] = out["RIGA"].map(min_price).astype(float)
    out["ESITO"] = np.select(
        [out["PREZZO_ATTUALE"].isna() | (out["N_CONFRONTABILI"] == 0), out["N_CONVENIENTI"] > 0],
        ["ND", "ALERT"], default="OK")

    for dst, src in [("MIGLIOR_FORNITORE", "FORNITORE"), ("MIGLIORE_OFFERTA", "OFFERTA"),
                     ("TIPO_PREZZO_OFFERTA", "TIPO_PREZZO_OFFERTA"), ("PREZZO_MIGLIORE", "PREZZO_OFFERTA"),
                     ("CCV_MIGLIORE", "CCV_OFFERTA"), ("DURATA_MIGLIORE", "DURATA_OFFERTA"),
                     ("EROGAZIONE_MIGLIORE", "EROGAZIONE_OFFERTA"), ("RISPARMIO_UNITARIO", "RISPARMIO_UNITARIO"),
                     ("RISPARMIO_PCT", "RISPARMIO_PCT"), ("RISPARMIO_ANNUO", "RISPARMIO_ANNUO")]:
        out[dst] = out["RIGA"].map(best[src]) if len(best) else np.nan
    for col in ("MIGLIOR_FORNITORE", "MIGLIORE_OFFERTA", "TIPO_PREZZO_OFFERTA", "EROGAZIONE_MIGLIORE"):
        out[col] = out[col].astype(object).where(out[col].notna(), "")

    # mesi alla scadenza del contratto (negativo = già scaduto)
    sc = out["SCADENZA"]
    out["MESI_A_SCADENZA"] = ((sc.dt.year - today.year) * 12 + (sc.dt.month - today.month)).astype(float)

    out["NOTE"] = [_note(r, same_price_type, include_ccv) for r in out.itertuples()]

    cols = ["RIGA", "CLIENTE", "NOME", "COGNOME", "INFO", "TIPO", "TIPO_PREZZO", "FORNITORE_ATTUALE",
            "PREZZO_ATTUALE", "UNITA", "CCV_ATTUALE", "CONSUMO", "CONSUMO_EFF", "CONSUMO_STIMATO", "DURATA",
            "SCADENZA", "MESI_A_SCADENZA", "EROGAZIONE", "TIPO_PREZZO_PREC", "PREZZO_PREC", "CCV_PREC",
            "FORNITORE_PREC", "CLIENTE_ATTIVO", "STATUS_COMPENSI", "ESITO", "MIGLIOR_FORNITORE", "MIGLIORE_OFFERTA",
            "TIPO_PREZZO_OFFERTA", "PREZZO_MIGLIORE", "CCV_MIGLIORE", "DURATA_MIGLIORE", "EROGAZIONE_MIGLIORE",
            "PREZZO_MIN_CONFRONTABILE", "RISPARMIO_UNITARIO", "RISPARMIO_PCT", "RISPARMIO_ANNUO", "N_CONVENIENTI",
            "N_CONFRONTABILI", "NOTE"]
    out = out[cols]

    offers = sup.copy()
    offers["UNITA"] = offers["TIPO"].map(UNITS)
    offers["N_CLIENTI_CONVENIENTI"] = offers["RIGA"].map(alt.groupby("RIGA_OFFERTA").size()).fillna(0).astype(int)
    offers["N_CLIENTI_CONFRONTABILI"] = offers["RIGA"].map(pairs.groupby("RIGA_OFFERTA").size()).fillna(0).astype(int)
    return out, alt, offers


def _motivo(r, high_pct: float, expiry_months: float) -> str:
    """Perché questo cliente merita attenzione (solo per i clienti in alert)"""
    if r.ESITO != "ALERT":
        return ""
    reasons = []
    if r.RISPARMIO_PCT >= high_pct:
        reasons.append(f"risparmio di almeno {high_pct:g}%".replace(".", ","))
    if not pd.isna(r.MESI_A_SCADENZA) and r.MESI_A_SCADENZA <= expiry_months:
        reasons.append("contratto scaduto" if r.MESI_A_SCADENZA < 0 else "contratto in scadenza")
    if not pd.isna(r.PREZZO_PREC) and r.PREZZO_ATTUALE > r.PREZZO_PREC + _EPS:
        up = (r.PREZZO_ATTUALE / r.PREZZO_PREC - 1) * 100
        reasons.append(f"prezzo in aumento (+{up:.1f}%) rispetto al precedente".replace(".", ","))
    text = "; ".join(reasons)
    return text[:1].upper() + text[1:]


def _motivo_prospect(r, expiry_months: float, min_saving_pct: float) -> str:
    """Perché un prospect va ricontattato (o cosa manca per valutarlo)"""
    if r.AVVISO == "ND":
        return r.NOTE
    reasons = []
    if r.SCADE_PRESTO:
        m = int(r.MESI_A_SCADENZA)
        reasons.append("contratto scaduto" if m < 0 else
                       "contratto in scadenza questo mese" if m == 0 else
                       f"contratto in scadenza tra {m} mes{'e' if m == 1 else 'i'}")
    if r.RISPARMIO_ALTO:
        offer = r.MIGLIOR_FORNITORE + (f" ({r.MIGLIORE_OFFERTA})" if r.MIGLIORE_OFFERTA else "")
        reasons.append(f"offerta più conveniente: -{r.RISPARMIO_PCT:.1f}% con {offer}".replace(".", ","))
    if not reasons:
        extra = ""
        if r.ESITO == "ALERT":
            extra = f" (esiste un'offerta con -{r.RISPARMIO_PCT:.1f}%, sotto la soglia del {min_saving_pct:g}%)".replace(".", ",")
        return "Offerta attuale ancora buona" + extra
    text = "; ".join(reasons)
    return text[:1].upper() + text[1:]


def _prospect_summary(pro: pd.DataFrame) -> dict:
    return {
        "n": len(pro),
        "n_contattare": int((pro["AVVISO"] == "CONTATTARE").sum()),
        "n_scadenza": int(pro["SCADE_PRESTO"].sum()) if len(pro) else 0,
        "n_risparmio": int(pro["RISPARMIO_ALTO"].sum()) if len(pro) else 0,
        "n_monitorare": int((pro["AVVISO"] == "MONITORARE").sum()),
        "n_nd": int((pro["AVVISO"] == "ND").sum()),
    }


def _note(r, same_price_type: bool, include_ccv: bool) -> str:
    if r.ESITO == "ND":
        if pd.isna(r.PREZZO_ATTUALE):
            return "Prezzo non indicato: impossibile confrontare"
        if include_ccv and pd.isna(r.CONSUMO_EFF):
            return "Consumo non disponibile: serve per includere la CCV (imposta un consumo ipotizzato)"
        what = f"{r.TIPO.lower()} a prezzo {r.TIPO_PREZZO.lower()}" if same_price_type else r.TIPO.lower()
        return f"Nessuna offerta {what} tra i fornitori caricati"
    if r.ESITO == "ALERT":
        return "1 offerta più conveniente" if r.N_CONVENIENTI == 1 else f"{r.N_CONVENIENTI} offerte più convenienti"
    return "Nessuna offerta più economica tra i fornitori caricati"


def _summary(out: pd.DataFrame) -> dict:
    alert = out[out["ESITO"] == "ALERT"]
    top = alert.sort_values("RISPARMIO_PCT", ascending=False).iloc[0] if len(alert) else None
    return {
        "n": len(out),
        "n_alert": int((out["ESITO"] == "ALERT").sum()),
        "n_ok": int((out["ESITO"] == "OK").sum()),
        "n_nd": int((out["ESITO"] == "ND").sum()),
        "n_alta": int((out["PRIORITA"] == "ALTA").sum()),
        "n_media": int((out["PRIORITA"] == "MEDIA").sum()),
        "n_bassa": int((out["PRIORITA"] == "BASSA").sum()),
        "risparmio_medio_pct": float(alert["RISPARMIO_PCT"].mean()) if len(alert) else np.nan,
        "risparmio_annuo": float(alert["RISPARMIO_ANNUO"].sum(min_count=1)) if len(alert) else np.nan,
        "n_alert_con_stima": int(alert["RISPARMIO_ANNUO"].notna().sum()),
        "n_alert_consumo_ipotizzato": int((alert["CONSUMO_STIMATO"] & alert["RISPARMIO_ANNUO"].notna()).sum()),
        "top": None if top is None else top.to_dict(),
    }
