"""
Compensi: un compenso lordo per ogni contratto sottoscritto (ogni riga cliente con "Cliente = Sì"; luce e gas
sono due contratti). Il netto si ottiene applicando l'aliquota (di default il 20%).

Ogni contratto ha lo "Status compensi":
  RICEVUTO     compenso già incassato  -> conta come "già maturato"
  DA_RICEVERE  compenso non ancora incassato -> conta come "da maturare"

I prospect (Cliente = No) non hanno compensi.
"""

from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

GROSS_PER_CONTRACT = 41.0
TAX_RATE = 0.20
STATUS_LABELS = {"RICEVUTO": "Ricevuto", "DA_RICEVERE": "Da ricevere"}
STATUS_FROM_LABEL = {v: k for k, v in STATUS_LABELS.items()}


@dataclass
class Compensi:
    table: pd.DataFrame     # una riga per contratto
    summary: dict
    gross: float
    tax_rate: float


def compute_compensi(customers: pd.DataFrame, gross: float = GROSS_PER_CONTRACT, tax_rate: float = TAX_RATE,
                     overrides: dict | None = None) -> Compensi:
    """`customers`: tabella pulita del file clienti. `overrides`: {riga: 'RICEVUTO'|'DA_RICEVERE'} modificati nell'app."""
    gross = max(0.0, float(GROSS_PER_CONTRACT if gross is None else gross))
    tax_rate = min(1.0, max(0.0, float(TAX_RATE if tax_rate is None else tax_rate)))
    c = customers.copy()
    if "CLIENTE_ATTIVO" in c:
        c = c[c["CLIENTE_ATTIVO"].astype(bool)]
    c = c.reset_index(drop=True)
    status = c["STATUS_COMPENSI"] if "STATUS_COMPENSI" in c else pd.Series("DA_RICEVERE", index=c.index)
    if overrides:
        status = pd.Series([overrides.get(int(r), s) for r, s in zip(c["RIGA"], status)], index=c.index)
    status = status.where(status.isin(STATUS_LABELS), "DA_RICEVERE")

    net = gross * (1 - tax_rate)
    table = pd.DataFrame({
        "RIGA": c["RIGA"], "CLIENTE": c["CLIENTE"], "NOME": c["NOME"], "COGNOME": c["COGNOME"], "INFO": c["INFO"],
        "TIPO": c["TIPO"], "TIPO_PREZZO": c["TIPO_PREZZO"], "FORNITORE": c["FORNITORE"],
        "MESE_INIZIO": pd.to_datetime(c["MESE_INIZIO"]) if "MESE_INIZIO" in c else pd.NaT,
        "STATUS": status.astype(object), "LORDO": gross, "TASSE": gross - net, "NETTO": net,
    })
    n_rec = int((status == "RICEVUTO").sum())
    n_due = int((status == "DA_RICEVERE").sum())
    n = n_rec + n_due
    summary = {
        "n": n, "n_ricevuti": n_rec, "n_da_ricevere": n_due,
        "lordo_contratto": gross, "netto_contratto": net, "tasse_contratto": gross - net,
        "lordo_ricevuto": n_rec * gross, "netto_ricevuto": n_rec * net,
        "lordo_da_ricevere": n_due * gross, "netto_da_ricevere": n_due * net,
        "lordo_totale": n * gross, "netto_totale": n * net, "tasse_totali": n * (gross - net),
        "pct_ricevuto": (n_rec / n * 100) if n else np.nan,
        "tax_rate": tax_rate,
    }
    return Compensi(table.reset_index(drop=True), summary, gross, tax_rate)


def by_month(comp: Compensi) -> pd.DataFrame:
    """Netto per mese di prima fornitura e status (contratti senza data: riga 'n.d.')"""
    t = comp.table.copy()
    t["MESE"] = t["MESE_INIZIO"].dt.to_period("M").dt.to_timestamp()
    g = t.groupby(["MESE", "STATUS"], dropna=False).agg(NETTO=("NETTO", "sum"), LORDO=("LORDO", "sum"),
                                                        N=("RIGA", "size")).reset_index()
    return g.sort_values("MESE", na_position="last").reset_index(drop=True)
