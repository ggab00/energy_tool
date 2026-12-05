"""
Backtesting sui clienti: quanto pagavano prima (colonne "Precedente" del file clienti) e quanto pagano ora.

Per ogni cliente si confronta:
  - il prezzo unitario precedente e attuale (e la variazione in %)
  - il costo annuo stimato precedente e attuale = prezzo x consumo + CCV x 12 (CCV mancante = 0)
  - il costo annuo che avrebbe oggi con la migliore offerta trovata

L'esito (paga di più / di meno / invariato) si basa sul costo annuo stimato; se il consumo non è
disponibile ci si basa sul solo prezzo unitario.
"""

from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

from .comparison import Comparison

BT_LABELS = {"PEGGIORATO": "Paga di più di prima", "MIGLIORATO": "Paga meno di prima",
             "INVARIATO": "Invariato", "ND": "Dati precedenti mancanti"}

_TOLERANCE_PCT = 0.05  # variazioni sotto lo 0,05% sono considerate "invariato"


@dataclass
class Backtest:
    table: pd.DataFrame
    summary: dict


def backtest(cmp: Comparison) -> Backtest:
    c = cmp.customers
    f = cmp.ccv_factor
    cons = c["CONSUMO_EFF"]

    has_prices = c["PREZZO_ATTUALE"].notna() & c["PREZZO_PREC"].notna()
    var_price = c["PREZZO_ATTUALE"] - c["PREZZO_PREC"]
    var_price_pct = var_price / c["PREZZO_PREC"] * 100

    cost_now = c["PREZZO_ATTUALE"] * cons + c["CCV_ATTUALE"].fillna(0) * f
    cost_prev = c["PREZZO_PREC"] * cons + c["CCV_PREC"].fillna(0) * f
    var_cost = cost_now - cost_prev
    var_cost_pct = var_cost / cost_prev * 100
    cost_best = c["PREZZO_MIGLIORE"] * cons + c["CCV_MIGLIORE"].fillna(0) * f

    # variazione di riferimento: costo annuo se calcolabile, altrimenti prezzo unitario
    ref_pct = var_cost_pct.where(var_cost_pct.notna(), var_price_pct).where(has_prices)
    esito = np.select([~has_prices, ref_pct > _TOLERANCE_PCT, ref_pct < -_TOLERANCE_PCT],
                      ["ND", "PEGGIORATO", "MIGLIORATO"], default="INVARIATO")

    changed_supplier = (c["FORNITORE_PREC"] != "") & (c["FORNITORE_ATTUALE"] != "") & \
                       (c["FORNITORE_PREC"].str.lower() != c["FORNITORE_ATTUALE"].str.lower())
    changed_type = (c["TIPO_PREZZO_PREC"] != "") & (c["TIPO_PREZZO_PREC"] != c["TIPO_PREZZO"])

    t = pd.DataFrame({
        "RIGA": c["RIGA"], "CLIENTE": c["CLIENTE"], "NOME": c["NOME"], "COGNOME": c["COGNOME"], "INFO": c["INFO"],
        "TIPO": c["TIPO"], "UNITA": c["UNITA"],
        "FORNITORE_PREC": c["FORNITORE_PREC"], "FORNITORE_ATTUALE": c["FORNITORE_ATTUALE"],
        "TIPO_PREZZO_PREC": c["TIPO_PREZZO_PREC"], "TIPO_PREZZO": c["TIPO_PREZZO"],
        "PREZZO_PREC": c["PREZZO_PREC"], "PREZZO_ATTUALE": c["PREZZO_ATTUALE"],
        "VAR_PREZZO": var_price.where(has_prices), "VAR_PREZZO_PCT": var_price_pct.where(has_prices),
        "CCV_PREC": c["CCV_PREC"], "CCV_ATTUALE": c["CCV_ATTUALE"],
        "COSTO_PREC": cost_prev.where(has_prices), "COSTO_ATTUALE": cost_now.where(has_prices),
        "VAR_COSTO": var_cost.where(has_prices), "VAR_COSTO_PCT": var_cost_pct.where(has_prices),
        "VAR_RIF_PCT": ref_pct,
        "PREZZO_MIGLIORE": c["PREZZO_MIGLIORE"], "COSTO_MIGLIORE": cost_best,
        "ESITO_BT": esito, "CAMBIO_FORNITORE": changed_supplier, "CAMBIO_TIPOLOGIA": changed_type,
        "CONSUMO_EFF": cons, "CONSUMO_STIMATO": c["CONSUMO_STIMATO"],
    })

    ok = t[t["ESITO_BT"] != "ND"]
    summary = {
        "n": len(t),
        "n_con_dati": len(ok),
        "n_peggiorati": int((t["ESITO_BT"] == "PEGGIORATO").sum()),
        "n_migliorati": int((t["ESITO_BT"] == "MIGLIORATO").sum()),
        "n_invariati": int((t["ESITO_BT"] == "INVARIATO").sum()),
        "n_nd": int((t["ESITO_BT"] == "ND").sum()),
        "var_media_pct": float(ok["VAR_RIF_PCT"].mean()) if len(ok) else np.nan,
        "impatto_annuo": float(ok["VAR_COSTO"].sum(min_count=1)) if len(ok) else np.nan,
        "n_cambi_fornitore": int(t["CAMBIO_FORNITORE"].sum()),
        "n_cambi_tipologia": int(t["CAMBIO_TIPOLOGIA"].sum()),
        "n_consumo_ipotizzato": int(ok["CONSUMO_STIMATO"].sum()) if len(ok) else 0,
    }
    return Backtest(t.reset_index(drop=True), summary)
