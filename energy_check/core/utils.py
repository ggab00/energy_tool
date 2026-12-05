"""Piccole utilità condivise"""

import pandas as pd


def fmt_it(value, decimals: int = 0) -> str:
    """Formato numerico italiano: 1.234.567,89"""
    if value is None or pd.isna(value):
        return "-"
    value = round(float(value), decimals) + 0.0  # + 0.0 evita "-0,00"
    return f"{value:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".")
