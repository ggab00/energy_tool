"""Logica di business: lettura file, confronto prezzi, backtesting, compensi, PUN, export"""

from .backtest import BT_LABELS, Backtest, backtest
from .comparison import (AVVISO_LABELS, AVVISO_RANK, DEFAULT_CONSUMPTION, ESITO_LABELS, PRIORITA_LABELS,
                         PRIORITA_RANK, Comparison, compare)
from .compensi import (GROSS_PER_CONTRACT, STATUS_FROM_LABEL, STATUS_LABELS, TAX_RATE, Compensi, by_month,
                       compute_compensi)
from .export import (alternatives_table, backtest_table, compensi_table, decimals_for, offers_table,
                     opportunities_table, prospects_table, results_table, results_workbook, sample_customers_raw,
                     sample_suppliers_raw, sample_workbook, template_workbook, updated_customers_workbook)
from .loader import (COMMODITIES, PRICE_TYPES, UNITS, LoadResult, load_customers, load_suppliers, parse_commodity,
                     parse_number, parse_price_type, prepare_customers, prepare_suppliers)
from .pun import PunData, PunError, cached_pun, load_pun
from .utils import fmt_it
