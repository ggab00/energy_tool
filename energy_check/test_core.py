"""Test della logica di confronto: `pytest test_core.py`"""

import numpy as np
import pandas as pd
import pytest

from core import (DEFAULT_CONSUMPTION, backtest, backtest_table, by_month, compare, compensi_table, compute_compensi,
                  fmt_it, load_customers, load_suppliers, opportunities_table, parse_commodity, parse_number,
                  parse_price_type, prepare_customers, prepare_suppliers, prospects_table, results_table,
                  results_workbook, sample_customers_raw, sample_suppliers_raw, sample_workbook, template_workbook,
                  updated_customers_workbook)
from core.loader import parse_month, parse_status, parse_yes_no

TODAY = "2026-12-04"


def cust(rows, **extra):
    """rows: (tipo, nome, cognome, fisso/var, prezzo, consumo); extra: colonne opzionali per riga, es. CCV=[..]"""
    raw = pd.DataFrame(rows, columns=["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo", "Consumo annuo"])
    for k, v in extra.items():
        raw[k] = v
    return prepare_customers(raw).data


def sup(rows, **extra):
    raw = pd.DataFrame(rows, columns=["Luce/Gas", "Fornitore", "Fisso/Variabile", "Prezzo"])
    for k, v in extra.items():
        raw[k] = v
    return prepare_suppliers(raw).data


def run(c, s, **kw):
    kw.setdefault("today", TODAY)
    return compare(c, s, **kw)


# ---------------------------- normalizzazione -------------------------------

@pytest.mark.parametrize("raw,expected", [
    (0.125, 0.125), ("0,125", 0.125), ("€ 0,125/kWh", 0.125), ("1.234,56", 1234.56),
    ("1,234.56", 1234.56), ("0.5", 0.5), (" 0,59 ", 0.59), ("", np.nan), (None, np.nan), ("abc", np.nan),
])
def test_parse_number(raw, expected):
    got = parse_number(raw)
    assert (np.isnan(got) and np.isnan(expected)) or got == pytest.approx(expected)


def test_parse_types():
    assert [parse_commodity(x) for x in ["Luce", "LUCE ", "Energia Elettrica", "EE", "gas", "Gas naturale", "Metano", "x", None]] \
        == ["LUCE", "LUCE", "LUCE", "LUCE", "GAS", "GAS", "GAS", None, None]
    assert [parse_price_type(x) for x in ["Fisso", "FISSA", "fix", "Variabile", "indicizzato", "var", "boh", ""]] \
        == ["FISSO", "FISSO", "FISSO", "VARIABILE", "VARIABILE", "VARIABILE", None, None]


def test_parse_month():
    assert parse_month(pd.Timestamp("2026-12-01")) == pd.Timestamp("2026-12-01")
    assert parse_month("01/12/2026") == pd.Timestamp("2026-12-01")
    assert parse_month("12/2026") == pd.Timestamp("2026-12-01")
    assert parse_month(46357) == pd.Timestamp("2026-12-01")        # numero seriale di Excel
    assert pd.isna(parse_month("")) and pd.isna(parse_month(None)) and pd.isna(parse_month("boh"))


def test_headers_flexible():
    raw = pd.DataFrame([["Luce", "Mario", "Rossi", "Fisso", "0,14"]],
                       columns=[" LUCE / GAS ", "nome", "COGNOME", "Prezzo fisso/variabile", "Prezzo Fisso"])
    res = prepare_customers(raw)
    assert len(res.data) == 1 and res.data.iloc[0]["PREZZO"] == pytest.approx(0.14)
    assert res.columns["TIPO_PREZZO"] == "Prezzo fisso/variabile" and res.columns["PREZZO"] == "Prezzo Fisso"


def test_user_template_columns_are_all_recognized():
    c = prepare_customers(sample_customers_raw())
    assert set(c.columns) == {"TIPO", "NOME", "COGNOME", "TIPO_PREZZO", "PREZZO", "CCV", "FORNITORE", "DURATA",
                              "MESE_INIZIO", "EROGAZIONE", "INFO", "TIPO_PREZZO_PREC", "PREZZO_PREC", "CCV_PREC",
                              "FORNITORE_PREC", "CLIENTE_FLAG", "STATUS_COMPENSI"}
    s = prepare_suppliers(sample_suppliers_raw())
    assert set(s.columns) == {"TIPO", "FORNITORE", "OFFERTA", "TIPO_PREZZO", "PREZZO", "CCV", "DURATA", "EROGAZIONE", "INFO"}


def test_missing_columns_message():
    with pytest.raises(ValueError, match="mancano le colonne: Cognome"):
        prepare_customers(pd.DataFrame(columns=["Luce/Gas", "Nome", "Fisso/Variabile", "Prezzo"]))


def test_bad_rows_are_reported_not_fatal():
    raw = pd.DataFrame([
        ["Luce", "Mario", "Rossi", "Fisso", 0.14],
        ["Petrolio", "A", "B", "Fisso", 0.1],            # tipo sconosciuto: scartata
        ["Gas", "C", "D", "Fisso", None],                # prezzo vuoto: tenuta, risulterà non confrontabile
        ["Gas", "E", "F", "Variabile", None],            # idem
        ["Gas", "G", "H", "Fisso", "n.d."],              # prezzo illeggibile: scartata
        ["Luce", "I", "L", "Fisso", -1],                 # prezzo negativo: scartata
    ], columns=["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo"])
    res = prepare_customers(raw)
    assert list(res.data["RIGA"]) == [2, 4, 5]
    assert list(res.issues["Riga"]) == [3, 6, 7]
    assert res.n_rows == 6


def test_contract_expiry_from_start_month_and_duration():
    c = cust([("Luce", "A", "B", "Fisso", 0.1, None)], **{"Mese prima fornitura": [pd.Timestamp("2025-02-01")],
                                                         "Durata contratto in mesi": [24]})
    assert c.iloc[0]["SCADENZA"] == pd.Timestamp("2027-02-01")
    c2 = cust([("Luce", "A", "B", "Fisso", 0.1, None)], **{"Durata contratto in mesi": [24]})
    assert pd.isna(c2.iloc[0]["SCADENZA"])                          # senza data di inizio non si calcola


# ------------------------------- confronto ----------------------------------

def test_cheaper_supplier_triggers_alert():
    c = cust([("Luce", "Mario", "Rossi", "Fisso", 0.15, 2000)])
    s = sup([("Luce", "Alfa", "Fisso", 0.12), ("Luce", "Beta", "Fisso", 0.14), ("Luce", "Gamma", "Fisso", 0.16)])
    r = run(c, s)
    row = r.customers.iloc[0]
    assert row.ESITO == "ALERT" and row.MIGLIOR_FORNITORE == "Alfa"
    assert row.N_CONVENIENTI == 2
    assert row.RISPARMIO_UNITARIO == pytest.approx(0.03)
    assert row.RISPARMIO_PCT == pytest.approx(20.0)
    assert row.RISPARMIO_ANNUO == pytest.approx(60.0)
    assert len(r.alternatives) == 2 and r.summary["n_alert"] == 1


def test_equal_price_is_not_an_alert():
    r = run(cust([("Gas", "A", "B", "Fisso", 0.50, None)]), sup([("Gas", "Alfa", "Fisso", 0.50)]))
    assert r.customers.iloc[0].ESITO == "OK"


def test_cheapest_already_ok():
    r = run(cust([("Luce", "A", "B", "Fisso", 0.10, None)]), sup([("Luce", "Alfa", "Fisso", 0.12)]))
    assert r.customers.iloc[0].ESITO == "OK" and r.summary["n_alert"] == 0
    assert r.customers.iloc[0].PREZZO_MIN_CONFRONTABILE == pytest.approx(0.12)


def test_commodity_and_price_type_must_match():
    c = cust([("Luce", "A", "B", "Fisso", 0.15, None)])
    s = sup([("Gas", "Alfa", "Fisso", 0.01), ("Luce", "Beta", "Variabile", 0.01)])
    assert run(c, s).customers.iloc[0].ESITO == "ND"                    # nessuna offerta luce fisso
    r2 = run(c, s, same_price_type=False)
    assert r2.customers.iloc[0].ESITO == "ALERT"                        # senza vincolo vale la luce variabile
    assert r2.customers.iloc[0].MIGLIOR_FORNITORE == "Beta"             # ma mai il gas


def test_missing_price_is_not_comparable():
    c = cust([("Luce", "A", "B", "Variabile", None, None), ("Luce", "C", "D", "Fisso", None, None)])
    r = run(c, sup([("Luce", "Alfa", "Variabile", 0.1), ("Luce", "Alfa", "Fisso", 0.1)]))
    assert list(r.customers["ESITO"]) == ["ND", "ND"] and "non indicato" in r.customers.iloc[0].NOTE


def test_threshold():
    c = cust([("Luce", "A", "B", "Fisso", 0.100, None)])
    s = sup([("Luce", "Alfa", "Fisso", 0.098)])  # -2%
    assert run(c, s, min_saving_pct=0).customers.iloc[0].ESITO == "ALERT"
    assert run(c, s, min_saving_pct=2).customers.iloc[0].ESITO == "ALERT"   # esattamente 2%
    assert run(c, s, min_saving_pct=5).customers.iloc[0].ESITO == "OK"


def test_annual_saving_needs_a_consumption():
    c = cust([("Luce", "A", "B", "Fisso", 0.15, None)])
    s = sup([("Luce", "Alfa", "Fisso", 0.10)])
    r = run(c, s)                                                       # nessuna ipotesi: niente stima in euro
    assert np.isnan(r.customers.iloc[0].RISPARMIO_ANNUO) and np.isnan(r.summary["risparmio_annuo"])
    r = run(c, s, default_consumption={"LUCE": 3000, "GAS": 0})         # con ipotesi: 0,05 x 3000
    row = r.customers.iloc[0]
    assert row.RISPARMIO_ANNUO == pytest.approx(150) and bool(row.CONSUMO_STIMATO)
    assert r.summary["n_alert_consumo_ipotizzato"] == 1


def test_customer_consumption_beats_hypothesis():
    c = cust([("Luce", "A", "B", "Fisso", 0.15, 1000)])
    r = run(c, sup([("Luce", "Alfa", "Fisso", 0.10)]), default_consumption={"LUCE": 3000})
    row = r.customers.iloc[0]
    assert row.RISPARMIO_ANNUO == pytest.approx(50) and not bool(row.CONSUMO_STIMATO)


def test_offers_count_customers():
    c = cust([("Luce", "A", "B", "Fisso", 0.15, None), ("Luce", "C", "D", "Fisso", 0.11, None),
              ("Luce", "E", "F", "Fisso", 0.09, None)])
    r = run(c, sup([("Luce", "Alfa", "Fisso", 0.10)]))
    assert r.offers.iloc[0].N_CLIENTI_CONVENIENTI == 2 and r.offers.iloc[0].N_CLIENTI_CONFRONTABILI == 3
    assert list(r.customers["ESITO"]) == ["ALERT", "ALERT", "OK"]


def test_empty_inputs_do_not_crash():
    c = prepare_customers(pd.DataFrame(columns=["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo"])).data
    s = prepare_suppliers(pd.DataFrame(columns=["Luce/Gas", "Fornitore", "Fisso/Variabile", "Prezzo"])).data
    r = run(c, s)
    assert r.summary["n"] == 0
    results_workbook(r, bt=backtest(r))
    r = run(cust([("Luce", "A", "B", "Fisso", 0.1, None)]), s)
    assert r.customers.iloc[0].ESITO == "ND"


# ---------------------------------- CCV -------------------------------------

def test_ccv_can_cancel_a_lower_price():
    """Prezzo più basso ma CCV molto più alta: con la CCV nel confronto non conviene più"""
    c = cust([("Luce", "A", "B", "Fisso", 0.150, 2000)], CCV=[5])
    s = sup([("Luce", "Alfa", "Fisso", 0.140)], CCV=[30])
    assert run(c, s).customers.iloc[0].ESITO == "ALERT"                          # sul solo prezzo: -0,01
    r = run(c, s, include_ccv=True)                                              # costo: 300+60 vs 280+360
    assert r.customers.iloc[0].ESITO == "OK"


def test_ccv_included_computes_annual_cost_difference():
    c = cust([("Luce", "A", "B", "Fisso", 0.150, 2000)], CCV=[12])
    s = sup([("Luce", "Alfa", "Fisso", 0.130)], CCV=[10])
    r = run(c, s, include_ccv=True)          # (300 + 144) - (260 + 120) = 64
    row = r.customers.iloc[0]
    assert row.ESITO == "ALERT" and row.RISPARMIO_ANNUO == pytest.approx(64) and row.RISPARMIO_PCT == pytest.approx(64 / 444 * 100)


def test_ccv_unit_per_year():
    c = cust([("Luce", "A", "B", "Fisso", 0.150, 2000)], CCV=[120])
    s = sup([("Luce", "Alfa", "Fisso", 0.130)], CCV=[100])
    assert run(c, s, include_ccv=True, ccv_per_month=False).customers.iloc[0].RISPARMIO_ANNUO == pytest.approx(60)


def test_ccv_mode_without_consumption_is_not_comparable():
    r = run(cust([("Luce", "A", "B", "Fisso", 0.15, None)]), sup([("Luce", "Alfa", "Fisso", 0.10)]), include_ccv=True)
    assert r.customers.iloc[0].ESITO == "ND" and "Consumo non disponibile" in r.customers.iloc[0].NOTE


# ------------------------- priorità e opportunità ----------------------------

def test_priority_levels():
    c = cust([("Luce", "A", "B", "Fisso", 0.120, None),     # -16,7%  -> alta (risparmio)
              ("Luce", "C", "D", "Fisso", 0.107, None),     # -6,5%   -> media
              ("Luce", "E", "F", "Fisso", 0.103, None),     # -2,9%   -> bassa
              ("Luce", "G", "H", "Fisso", 0.103, None),     # -2,9% ma contratto in scadenza -> alta
              ("Luce", "I", "L", "Fisso", 0.100, None)],    # già al minimo -> nessuna priorità
             **{"Mese prima fornitura": [None, None, None, pd.Timestamp("2026-02-01"), None],
                "Durata contratto in mesi": [None, None, None, 12, None]})
    r = run(c, sup([("Luce", "Alfa", "Fisso", 0.100)]))
    assert list(r.customers["PRIORITA"]) == ["ALTA", "MEDIA", "BASSA", "ALTA", ""]
    assert "in scadenza" in r.customers.iloc[3].MOTIVO and "risparmio" in r.customers.iloc[0].MOTIVO.lower()
    assert (r.summary["n_alta"], r.summary["n_media"], r.summary["n_bassa"]) == (2, 1, 1)


def test_expired_contract_and_price_increase_are_reasons():
    c = cust([("Luce", "A", "B", "Fisso", 0.103, None)],
             **{"Mese prima fornitura": [pd.Timestamp("2024-10-01")], "Durata contratto in mesi": [24],
                "Prezzo Precedente": [0.090]})
    r = run(c, sup([("Luce", "Alfa", "Fisso", 0.100)]))
    row = r.customers.iloc[0]
    assert row.MESI_A_SCADENZA == -2 and row.PRIORITA == "ALTA"
    assert "scaduto" in row.MOTIVO and "in aumento" in row.MOTIVO


def test_priority_thresholds_are_parameters():
    c = cust([("Luce", "A", "B", "Fisso", 0.107, None)])
    s = sup([("Luce", "Alfa", "Fisso", 0.100)])      # -6,5%
    assert run(c, s, priority_high_pct=5).customers.iloc[0].PRIORITA == "ALTA"
    assert run(c, s, priority_high_pct=10).customers.iloc[0].PRIORITA == "MEDIA"


def test_opportunities_sorted_by_priority_then_saving():
    c = cust([("Luce", "A", "B", "Fisso", 0.103, None), ("Luce", "C", "D", "Fisso", 0.130, None),
              ("Luce", "E", "F", "Fisso", 0.120, None), ("Luce", "G", "H", "Fisso", 0.100, None)])
    r = run(c, sup([("Luce", "Alfa", "Fisso", 0.100)]))
    o = opportunities_table(r)
    assert list(o["Nome"]) == ["C", "E", "A"] and list(o["Priorità"]) == ["Alta", "Alta", "Bassa"]


# -------------------------------- backtesting --------------------------------

def test_backtest_outcomes_and_costs():
    c = cust([("Luce", "Su", "X", "Fisso", 0.150, 1000), ("Luce", "Giu", "X", "Fisso", 0.120, 1000),
              ("Luce", "Uguale", "X", "Fisso", 0.130, 1000), ("Luce", "Senza", "X", "Fisso", 0.130, 1000)],
             **{"Prezzo Precedente": [0.130, 0.140, 0.130, None], "CCV": [10, 10, 10, 10],
                "CCV Precedente": [10, 10, 10, 10], "Fornitore attuale": ["B", "B", "B", "B"],
                "Fornitore Precedente": ["A", "A", "B", ""]})
    b = backtest(run(c, sup([("Luce", "Alfa", "Fisso", 0.100)], CCV=[10])))
    t = b.table.set_index("NOME")
    assert list(t["ESITO_BT"]) == ["PEGGIORATO", "MIGLIORATO", "INVARIATO", "ND"]
    assert t.loc["Su", "COSTO_PREC"] == pytest.approx(130 + 120) and t.loc["Su", "COSTO_ATTUALE"] == pytest.approx(150 + 120)
    assert t.loc["Su", "VAR_COSTO"] == pytest.approx(20) and t.loc["Giu", "VAR_COSTO"] == pytest.approx(-20)
    assert t.loc["Su", "VAR_PREZZO_PCT"] == pytest.approx(15.3846, rel=1e-3)
    assert t.loc["Su", "COSTO_MIGLIORE"] == pytest.approx(100 + 120)          # con la migliore offerta di oggi
    assert list(t["CAMBIO_FORNITORE"]) == [True, True, False, False]
    s = b.summary
    assert (s["n_peggiorati"], s["n_migliorati"], s["n_invariati"], s["n_nd"], s["n_cambi_fornitore"]) == (1, 1, 1, 1, 2)
    assert s["impatto_annuo"] == pytest.approx(0)


def test_backtest_without_consumption_falls_back_to_price():
    c = cust([("Luce", "A", "B", "Fisso", 0.150, None)], **{"Prezzo Precedente": [0.130]})
    t = backtest(run(c, sup([("Luce", "Alfa", "Fisso", 0.2)]))).table.iloc[0]
    assert t.ESITO_BT == "PEGGIORATO" and np.isnan(t.VAR_COSTO) and t.VAR_PREZZO_PCT == pytest.approx(15.3846, rel=1e-3)


def test_backtest_ccv_change_alone_counts():
    c = cust([("Luce", "A", "B", "Fisso", 0.130, 1000)], CCV=[20], **{"Prezzo Precedente": [0.130], "CCV Precedente": [10]})
    t = backtest(run(c, sup([("Luce", "Alfa", "Fisso", 0.2)]))).table.iloc[0]
    assert t.ESITO_BT == "PEGGIORATO" and t.VAR_COSTO == pytest.approx(120)


def test_backtest_changed_price_type():
    c = cust([("Luce", "A", "B", "Fisso", 0.130, None)], **{"Fisso/Variabile Precedente": ["Variabile"],
                                                            "Prezzo Precedente": [0.12]})
    assert bool(backtest(run(c, sup([("Luce", "Alfa", "Fisso", 0.2)]))).table.iloc[0].CAMBIO_TIPOLOGIA)


# ------------------------------- file ---------------------------------------

def test_sample_data_covers_all_outcomes():
    c = prepare_customers(sample_customers_raw()).data
    s = prepare_suppliers(sample_suppliers_raw()).data
    r = run(c, s, default_consumption=DEFAULT_CONSUMPTION)
    assert r.summary["n"] == 15 and r.summary["n_alert"] == 11 and r.summary["n_ok"] == 2 and r.summary["n_nd"] == 2
    assert (r.summary["n_alta"], r.summary["n_media"], r.summary["n_bassa"]) == (6, 3, 2)
    b = backtest(r).summary
    assert (b["n_peggiorati"], b["n_migliorati"], b["n_invariati"], b["n_nd"]) == (4, 6, 3, 2)


def test_excel_roundtrip(tmp_path):
    (tmp_path / "c.xlsx").write_bytes(sample_workbook("clienti"))
    (tmp_path / "f.xlsx").write_bytes(sample_workbook("fornitori"))
    c, s = load_customers(tmp_path / "c.xlsx"), load_suppliers(tmp_path / "f.xlsx")
    assert len(c.data) == 19 and len(s.data) == 13 and c.sheet == "Clienti" and s.sheet == "Fornitori"
    assert c.issues.empty and s.issues.empty
    assert c.data["SCADENZA"].notna().sum() == 19 and run(c.data, s.data).summary["n_alert"] == 11


def test_template_is_empty_and_instructions_sheet_ignored(tmp_path):
    (tmp_path / "t.xlsx").write_bytes(template_workbook("clienti"))
    res = load_customers(tmp_path / "t.xlsx")
    assert res.data.empty and res.sheet == "Clienti"


def test_csv_with_semicolons_and_comma_decimals(tmp_path):
    p = tmp_path / "c.csv"
    p.write_text("Luce/Gas;Nome;Cognome;Fisso/Variabile;Prezzo\nLuce;Mario;Rossi;Fisso;0,145\n", encoding="utf-8")
    assert load_customers(p).data.iloc[0]["PREZZO"] == pytest.approx(0.145)


def test_results_workbook_has_expected_sheets(tmp_path):
    from openpyxl import load_workbook
    c = prepare_customers(sample_customers_raw())
    s = prepare_suppliers(sample_suppliers_raw())
    r = run(c.data, s.data, default_consumption=DEFAULT_CONSUMPTION)
    p = tmp_path / "r.xlsx"
    p.write_bytes(results_workbook(r, pd.concat([c.issues, s.issues]), backtest(r), compute_compensi(c.data)))
    wb = load_workbook(p)
    assert wb.sheetnames == ["Riepilogo", "Confronto", "Opportunità", "Backtesting", "Prospect", "Compensi",
                             "Alternative", "Offerte fornitori"]
    assert wb["Prospect"].max_row == 5 and wb["Compensi"].max_row == 16
    assert wb["Confronto"].max_row == 16 and wb["Confronto"]["A1"].value == "Riga"
    assert wb["Opportunità"].max_row == 12 and wb["Backtesting"].max_row == 16
    assert len(backtest_table(backtest(r))) == 15 and len(results_table(r)) == 15


def test_fmt_it():
    assert fmt_it(1234567.891, 2) == "1.234.567,89" and fmt_it(np.nan) == "-" and fmt_it(-0.001, 2) == "0,00"


# ------------------------- cliente sì/no e prospect --------------------------

def test_yes_no_and_status_parsing():
    assert [parse_yes_no(x) for x in ["Sì", "si", "NO", "", None, "boh"]] == [True, True, False, True, True, None]
    assert [parse_status(x) for x in ["Ricevuto", "Da ricevere", "", None, "boh"]] == \
        ["RICEVUTO", "DA_RICEVERE", "DA_RICEVERE", "DA_RICEVERE", None]


def test_missing_cliente_column_means_everyone_is_a_customer():
    r = run(cust([("Luce", "A", "B", "Fisso", 0.15, None)]), sup([("Luce", "Alfa", "Fisso", 0.10)]))
    assert r.summary["n"] == 1 and r.prospects.empty


def test_unrecognized_cliente_or_status_discards_the_row_with_a_reason():
    raw = pd.DataFrame([["Luce", "A", "B", "Fisso", 0.1, "forse", None], ["Luce", "C", "D", "Fisso", 0.1, "Sì", "boh"]],
                       columns=["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo", "Cliente", "Status compensi"])
    res = prepare_customers(raw)
    assert res.data.empty and len(res.issues) == 2
    assert "Cliente non riconosciuto" in res.issues.iloc[0]["Problema"] and "Status compensi" in res.issues.iloc[1]["Problema"]


def prospect_case():
    c = cust([("Luce", "Cli", "Ente", "Fisso", 0.150, None),            # cliente vero
              ("Luce", "Pro", "Scade", "Fisso", 0.100, None),           # già al minimo, contratto in scadenza
              ("Gas", "Pro", "Risp", "Variabile", 0.520, None),         # risparmio 11,5%
              ("Luce", "Pro", "Basso", "Variabile", 0.121, None),       # risparmio 1,7%
              ("Luce", "Pro", "Nd", "Fisso", None, None)],
             Cliente=["Sì", "No", "No", "No", "No"],
             **{"Mese prima fornitura": [None, pd.Timestamp("2025-01-01"), None, None, None],
                "Durata contratto in mesi": [None, 24, None, None, None]})
    s = sup([("Luce", "Alfa", "Fisso", 0.100), ("Gas", "Beta", "Variabile", 0.460), ("Luce", "Gamma", "Variabile", 0.119)])
    return run(c, s)


def test_prospects_are_excluded_from_every_customer_section():
    r = prospect_case()
    assert list(r.customers["CLIENTE"]) == ["Cli Ente"] and r.summary["n"] == 1
    assert len(r.prospects) == 4 and set(r.alternatives["RIGA_CLIENTE"]) == {2}      # solo alternative del cliente
    assert backtest(r).table["CLIENTE"].tolist() == ["Cli Ente"]
    assert (r.offers["N_CLIENTI_CONFRONTABILI"] <= 1).all()                          # le offerte contano solo i clienti
    assert compute_compensi(prepare_customers(sample_customers_raw()).data).summary["n"] == 15


def test_prospect_alerts_by_expiry_and_saving():
    r = prospect_case()
    p = r.prospects.set_index("COGNOME")
    assert p.loc["Scade", "AVVISO"] == "CONTATTARE" and "in scadenza" in p.loc["Scade", "MOTIVO"]
    assert p.loc["Risp", "AVVISO"] == "CONTATTARE" and "-11,5%" in p.loc["Risp", "MOTIVO"]
    assert p.loc["Basso", "AVVISO"] == "MONITORARE" and "sotto la soglia" in p.loc["Basso", "MOTIVO"]
    assert p.loc["Nd", "AVVISO"] == "ND"
    assert r.prospect_summary == {"n": 4, "n_contattare": 2, "n_scadenza": 1, "n_risparmio": 1, "n_monitorare": 1, "n_nd": 1}


def test_prospect_thresholds_are_parameters():
    c = cust([("Gas", "Pro", "Risp", "Variabile", 0.520, None)], Cliente=["No"])
    s = sup([("Gas", "Beta", "Variabile", 0.460)])
    assert run(c, s, prospect_min_saving_pct=10).prospects.iloc[0].AVVISO == "CONTATTARE"
    assert run(c, s, prospect_min_saving_pct=15).prospects.iloc[0].AVVISO == "MONITORARE"
    c2 = cust([("Gas", "Pro", "Scad", "Fisso", 0.400, None)], Cliente=["No"],
              **{"Mese prima fornitura": [pd.Timestamp("2026-03-01")], "Durata contratto in mesi": [12]})   # scade 03/2027
    s2 = sup([("Gas", "Beta", "Fisso", 0.450)])                       # nessun risparmio: conta solo la scadenza
    # oggi 04/12/2026, il contratto scade a 03/2027: mancano 3 mesi ("entro 3 mesi" include il limite)
    assert run(c2, s2, prospect_expiry_months=3).prospects.iloc[0].AVVISO == "CONTATTARE"
    assert run(c2, s2, prospect_expiry_months=2).prospects.iloc[0].AVVISO == "MONITORARE"


def test_expired_prospect_contract_is_flagged():
    c = cust([("Gas", "Pro", "Scad", "Fisso", 0.400, None)], Cliente=["No"],
             **{"Mese prima fornitura": [pd.Timestamp("2024-10-01")], "Durata contratto in mesi": [24]})
    row = run(c, sup([("Gas", "Beta", "Fisso", 0.45)])).prospects.iloc[0]
    assert row.MESI_A_SCADENZA == -2 and row.AVVISO == "CONTATTARE" and "scaduto" in row.MOTIVO


# ----------------------------------- compensi ---------------------------------

def compensi_case():
    return prepare_customers(pd.DataFrame(
        [["Luce", "A", "B", "Fisso", 0.1, "Sì", "Ricevuto"], ["Gas", "A", "B", "Fisso", 0.4, "Sì", "Da ricevere"],
         ["Gas", "C", "D", "Fisso", 0.4, "No", "Ricevuto"], ["Luce", "E", "F", "Fisso", 0.4, "Sì", None]],
        columns=["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo", "Cliente", "Status compensi"])).data


def test_compensi_41_euro_gross_20_percent_tax():
    s = compute_compensi(compensi_case()).summary
    assert (s["n"], s["n_ricevuti"], s["n_da_ricevere"]) == (3, 1, 2)          # il prospect non conta
    assert s["netto_contratto"] == pytest.approx(32.80) and s["tasse_contratto"] == pytest.approx(8.20)
    assert (s["lordo_ricevuto"], s["netto_ricevuto"]) == (pytest.approx(41), pytest.approx(32.8))
    assert (s["lordo_da_ricevere"], s["netto_da_ricevere"]) == (pytest.approx(82), pytest.approx(65.6))
    assert (s["lordo_totale"], s["netto_totale"]) == (pytest.approx(123), pytest.approx(98.4))
    assert s["lordo_ricevuto"] + s["lordo_da_ricevere"] == pytest.approx(s["lordo_totale"])
    assert s["netto_ricevuto"] + s["netto_da_ricevere"] == pytest.approx(s["netto_totale"])


def test_compensi_parameters_and_overrides():
    c = compensi_case()
    s = compute_compensi(c, gross=50, tax_rate=0.30).summary
    assert s["netto_contratto"] == pytest.approx(35) and s["lordo_totale"] == pytest.approx(150)
    s2 = compute_compensi(c, overrides={3: "RICEVUTO"}).summary                # riga 3 = secondo contratto
    assert (s2["n_ricevuti"], s2["n_da_ricevere"]) == (2, 1) and s2["lordo_ricevuto"] == pytest.approx(82)
    assert compute_compensi(c, tax_rate=0).summary["netto_totale"] == pytest.approx(123)


def test_compensi_empty_and_by_month():
    empty = compute_compensi(compensi_case().iloc[0:0])
    assert empty.summary["n"] == 0 and empty.summary["lordo_totale"] == 0
    comp = compute_compensi(prepare_customers(sample_customers_raw()).data)
    m = by_month(comp)
    assert m["N"].sum() == 15 and set(m["STATUS"]) == {"RICEVUTO", "DA_RICEVERE"}
    t = compensi_table(comp)
    assert list(t["Status compensi"].unique()) == ["Ricevuto", "Da ricevere"] and t["Compenso netto (€)"].iloc[0] == pytest.approx(32.8)


def test_updated_customers_workbook_adds_and_updates_status_column(tmp_path):
    from openpyxl import Workbook, load_workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Clienti"
    ws.append(["Luce/Gas", "Nome", "Cognome", "Fisso/Variabile", "Prezzo"])
    ws.append(["Luce", "Mario", "Rossi", "Fisso", 0.14])
    ws.append(["Gas", "Anna", "Verdi", "Fisso", 0.5])
    p = tmp_path / "c.xlsx"
    wb.save(p)
    res = load_customers(p)
    out = tmp_path / "out.xlsx"
    out.write_bytes(updated_customers_workbook(res, {3: "RICEVUTO"}))
    w = load_workbook(out)["Clienti"]
    assert [c.value for c in w[1]][-1] == "Status compensi"                        # colonna aggiunta
    assert [w.cell(row=r, column=6).value for r in (2, 3)] == ["Da ricevere", "Ricevuto"]
    assert w["B2"].value == "Mario"                                                  # i dati originali restano
    # richiamandolo sul file già aggiornato non crea una seconda colonna
    res2 = load_customers(out)
    again = tmp_path / "again.xlsx"
    again.write_bytes(updated_customers_workbook(res2, {2: "RICEVUTO"}))
    w2 = load_workbook(again)["Clienti"]
    assert w2.max_column == 6 and [w2.cell(row=r, column=6).value for r in (2, 3)] == ["Ricevuto", "Ricevuto"]


def test_updated_customers_workbook_without_a_file_builds_one(tmp_path):
    res = prepare_customers(sample_customers_raw())          # dati di esempio: nessun file originale
    out = tmp_path / "x.xlsx"
    out.write_bytes(updated_customers_workbook(res, {2: "RICEVUTO"}))
    back = load_customers(out)
    assert len(back.data) == 19 and int(back.data["CLIENTE_ATTIVO"].sum()) == 15
    assert back.data.set_index("RIGA").loc[3, "STATUS_COMPENSI"] == "RICEVUTO"       # modifica conservata
