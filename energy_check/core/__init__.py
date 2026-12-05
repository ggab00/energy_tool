"""Logica di business: lettura file, confronto prezzi, backtesting, export"""

from .backtest import BT_LABELS, Backtest, backtest
from .comparison import (DEFAULT_CONSUMPTION, ESITO_LABELS, PRIORITA_LABELS, PRIORITA_RANK, Comparison, compare)
from .export import (alternatives_table, backtest_table, decimals_for, offers_table, opportunities_table, results_table,
                     results_workbook, sample_customers_raw, sample_suppliers_raw, sample_workbook,
                     template_workbook)
from .loader import (COMMODITIES, PRICE_TYPES, UNITS, LoadResult, load_customers, load_suppliers, parse_commodity,
                     parse_number, parse_price_type, prepare_customers, prepare_suppliers)
from .utils import fmt_it

__all__ = [
    "BT_LABELS", "Backtest", "backtest", "DEFAULT_CONSUMPTION", "ESITO_LABELS", "PRIORITA_LABELS", "PRIORITA_RANK",
    "Comparison", "compare", "alternatives_table", "backtest_table", "offers_table", "opportunities_table",
    "results_table", "decimals_for", "results_workbook", "sample_customers_raw", "sample_suppliers_raw", "sample_workbook",
    "template_workbook", "COMMODITIES", "PRICE_TYPES", "UNITS", "LoadResult", "load_customers", "load_suppliers",
    "parse_commodity", "parse_number", "parse_price_type", "prepare_customers", "prepare_suppliers", "fmt_it",
]
