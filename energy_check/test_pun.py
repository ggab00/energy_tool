"""Test del modulo PUN (nessuna chiamata di rete: il download è simulato)"""

import io
import zipfile
from datetime import date, datetime, timedelta

import pytest

from core.pun import (SEED_DATE, SEED_MONTHLY, PunError, build_pun, load_pun, month_label, parse_gme_zip)


def make_zip(days, hours=24, base=200.0, quarters=False, comma=True):
    """ZIP nel formato del sito GME: un XML orario (e uno da 15 minuti) per giorno"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for day, level in days.items():
            tag = day.strftime("%Y%m%d")
            fmt = (lambda v: f"{v:.6f}".replace(".", ",")) if comma else (lambda v: f"{v:.6f}")
            rows = "".join(f"<Prezzi><Data>{tag}</Data><Mercato>MGP</Mercato><Ora>{h}</Ora><PUN>{fmt(level + h)}</PUN></Prezzi>"
                           for h in range(1, hours + 1))
            z.writestr(f"{tag}MGPPrezzi.xml", f"<NewDataSet>{rows}</NewDataSet>")
            if quarters:
                q = "".join(f"<Prezzi15><Data>{tag}</Data><Mercato>MGP</Mercato><PUN>{fmt(9999)}</PUN><Periodo>{p}</Periodo></Prezzi15>"
                            for p in range(1, hours * 4 + 1))
                z.writestr(f"{tag}MGPPrezzi15.xml", f"<NewDataSet>{q}</NewDataSet>")
    return buf.getvalue()


def fake_fetch(levels, calls):
    """fetch simulato: restituisce i giorni richiesti presenti in `levels` e registra le chiamate"""
    def fetch(start, end, timeout=0):
        calls.append((start, end))
        wanted = {d: l for d, l in levels.items() if start <= d <= end}
        if not wanted:
            raise PunError("nessun giorno")
        return make_zip(wanted)
    return fetch


# ------------------------------- lettura ZIP --------------------------------

def test_parse_daily_average_from_hourly_values_with_comma_decimals():
    day = date(2026, 12, 4)
    out = parse_gme_zip(make_zip({day: 200.0}))
    assert out[day] == pytest.approx(200 + 12.5)          # media di 201..224


def test_hourly_values_win_over_quarter_hours():
    day = date(2026, 12, 4)
    assert parse_gme_zip(make_zip({day: 100.0}, quarters=True))[day] == pytest.approx(112.5)   # non 9999


def test_dst_day_with_25_hours_and_dot_decimals():
    day = date(2026, 10, 25)
    out = parse_gme_zip(make_zip({day: 100.0}, hours=25, comma=False))
    assert out[day] == pytest.approx(100 + 13)            # media di 101..125


def test_several_days_in_one_zip():
    out = parse_gme_zip(make_zip({date(2026, 12, 3): 100.0, date(2026, 12, 4): 300.0}))
    assert set(out) == {date(2026, 12, 3), date(2026, 12, 4)} and out[date(2026, 12, 4)] > out[date(2026, 12, 3)]


def test_bad_zip_and_empty_zip_raise_clear_errors():
    with pytest.raises(PunError, match="file valido"):
        parse_gme_zip(b"<html>pagina di errore</html>")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("x.xml", "<NewDataSet></NewDataSet>")
    with pytest.raises(PunError, match="formato atteso"):
        parse_gme_zip(buf.getvalue())


# ------------------------------- riepilogo ----------------------------------

def test_seed_only_is_flagged_as_not_updated():
    p = build_pun({}, SEED_DATE)
    assert p.source == "seed" and p.day == SEED_DATE and p.day_mwh == pytest.approx(312.519)
    assert "non sono aggiornati" in p.note and p.prev_day_mwh == pytest.approx(319.888)
    assert p.day_change_pct == pytest.approx((312.519 / 319.888 - 1) * 100)
    assert p.month_label == "dic 26" and p.month_days == 4
    assert p.month_avg_mwh == pytest.approx((244.392 + 261.154 + 319.888 + 312.519) / 4)
    assert p.prev_month_label == "nov 26" and p.prev_month_mwh == pytest.approx(SEED_MONTHLY["2026-11"])
    assert p.month_change_pct == pytest.approx((p.month_avg_mwh / 248.85 - 1) * 100)


def test_live_days_override_seed_and_flag_live():
    today = date(2026, 12, 5)
    p = build_pun({today: 250.0, today - timedelta(days=1): 300.0, today + timedelta(days=1): 270.0}, today)
    assert p.source == "live" and p.note == "" and p.day == today and p.day_mwh == 250.0
    assert p.prev_day_mwh == 300.0 and p.tomorrow_mwh == 270.0
    assert p.month_days == 5                                   # 1-5 dicembre


def test_monthly_series_has_twelve_closed_months_plus_current_partial():
    p = build_pun({}, SEED_DATE)
    assert len(p.monthly) == 13
    last = p.monthly.iloc[-1]
    assert last["ETICHETTA"] == "dic 26" and bool(last["PARZIALE"]) and not p.monthly.iloc[:-1]["PARZIALE"].any()
    assert p.monthly.iloc[-2]["MWH"] == pytest.approx(248.85)


def test_complete_month_from_days_replaces_reference_value():
    days = {date(2026, 10, d): 100.0 for d in range(1, 32)}
    p = build_pun(days, date(2026, 12, 5))
    oct_row = p.monthly[p.monthly["ETICHETTA"] == "ott 26"].iloc[0]
    assert oct_row["MWH"] == pytest.approx(100.0)              # prevale sul 230,82 di riferimento


def test_month_label():
    assert month_label(date(2026, 3, 9)) == "mar 26" and month_label(date(2026, 12, 1)) == "dic 26"


# ----------------------------- download e cache -----------------------------

def test_first_load_downloads_missing_days_then_uses_cache(tmp_path):
    today = date(2026, 12, 5)
    levels = {today - timedelta(days=k): 200.0 + k for k in range(-1, 46)}
    calls = []
    cache = tmp_path / "pun.json"
    now = datetime(2026, 12, 5, 9, 0)
    p1 = load_pun(today, now=now, cache_path=cache, fetch=fake_fetch(levels, calls))
    assert calls and p1.source == "live" and p1.error is None and p1.updated_at == now
    assert p1.day_mwh == pytest.approx(200.0 + 12.5)           # oggi: livello 200 + media oraria 12,5
    n_first = len(calls)
    # seconda apertura subito dopo: tutto in cache, nessuna nuova richiesta
    p2 = load_pun(today, now=now + timedelta(minutes=5), cache_path=cache, fetch=fake_fetch(levels, calls))
    assert len(calls) == n_first and p2.source == "live" and p2.day_mwh == p1.day_mwh


def test_tomorrow_prices_are_requested_only_after_13(tmp_path):
    today = date(2026, 12, 5)
    levels = {today - timedelta(days=k): 200.0 for k in range(-1, 46)}
    calls, cache = [], tmp_path / "pun.json"
    load_pun(today, now=datetime(2026, 12, 5, 9, 0), cache_path=cache, fetch=fake_fetch(levels, calls))
    assert all(end <= today for _, end in calls)               # di mattina non chiedo domani
    calls.clear()
    p = load_pun(today, now=datetime(2026, 12, 5, 14, 0), cache_path=cache, fetch=fake_fetch(levels, calls))
    assert calls and calls[-1][1] == today + timedelta(days=1) and p.tomorrow_mwh is not None


def test_network_error_falls_back_to_reference_and_reports_it(tmp_path):
    def broken(start, end, timeout=0):
        raise PunError("Impossibile raggiungere il sito GME (connessione assente o bloccata dalla rete aziendale)")
    p = load_pun(date(2026, 12, 5), now=datetime(2026, 12, 5, 9, 0), cache_path=tmp_path / "pun.json", fetch=broken)
    assert p.source == "seed" and "Impossibile raggiungere" in p.error and "non sono aggiornati" in p.note
    assert p.day_mwh == pytest.approx(312.519)                  # ultimo valore di riferimento


def test_failed_attempt_is_not_repeated_within_30_minutes_unless_forced(tmp_path):
    calls = []

    def broken(start, end, timeout=0):
        calls.append(1)
        raise PunError("rete bloccata")
    cache, now = tmp_path / "pun.json", datetime(2026, 12, 5, 9, 0)
    load_pun(date(2026, 12, 5), now=now, cache_path=cache, fetch=broken)
    n = len(calls)
    p = load_pun(date(2026, 12, 5), now=now + timedelta(minutes=10), cache_path=cache, fetch=broken)
    assert len(calls) == n and p.error == "rete bloccata"       # niente nuovo tentativo, ma l'errore resta visibile
    load_pun(date(2026, 12, 5), now=now + timedelta(minutes=10), cache_path=cache, fetch=broken, force=True)
    assert len(calls) > n                                       # "Aggiorna" forza il tentativo
    load_pun(date(2026, 12, 5), now=now + timedelta(minutes=45), cache_path=cache, fetch=broken)
    assert len(calls) > n + 0


def test_cache_survives_a_later_network_failure(tmp_path):
    today = date(2026, 12, 5)
    levels = {today - timedelta(days=k): 200.0 for k in range(-1, 46)}
    cache = tmp_path / "pun.json"
    load_pun(today, now=datetime(2026, 12, 5, 9, 0), cache_path=cache, fetch=fake_fetch(levels, []))

    def broken(start, end, timeout=0):
        raise PunError("rete bloccata")
    p = load_pun(today, now=datetime(2026, 12, 5, 15, 0), cache_path=cache, fetch=broken)
    assert p.source == "live" and p.day_mwh == pytest.approx(212.5)   # dato scaricato al mattino, ancora valido


def test_corrupted_cache_is_ignored(tmp_path):
    cache = tmp_path / "pun.json"
    cache.write_text("{non è json", encoding="utf-8")
    p = load_pun(date(2026, 12, 5), now=datetime(2026, 12, 5, 9, 0), cache_path=cache,
                 fetch=lambda *a, **k: (_ for _ in ()).throw(PunError("rete bloccata")))
    assert p.source == "seed"
