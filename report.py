"""
crypto-price-report
--------------------
Script di automazione: interroga l'API pubblica di CoinGecko, prende i prezzi
delle criptovalute scelte e genera un report Excel formattato (tabella con
variazioni colorate + grafico), pronto da consultare o inviare via email.

Uso:
    pip install -r requirements.txt
    python report.py
    python report.py --coins bitcoin ethereum --currency usd --output btc_eth.xlsx
"""

from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

API_URL = "https://api.coingecko.com/api/v3/coins/markets"
DEFAULT_COINS = ["bitcoin", "ethereum", "solana", "cardano", "dogecoin"]
CURRENCY_SYMBOLS = {"eur": "€", "usd": "$", "gbp": "£", "chf": "CHF"}

HEADER_FILL = PatternFill("solid", fgColor="1E2A38")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")
POS_FONT = Font(name="Calibri", color="1B8A3A")
NEG_FONT = Font(name="Calibri", color="C0392B")


class FetchError(RuntimeError):
    """Errore nel recupero dei dati dall'API."""


def make_session() -> requests.Session:
    """Sessione HTTP con retry automatico su errori temporanei e rate limit (429)."""
    session = requests.Session()
    retry = Retry(
        total=3,
        backoff_factor=1.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    session.mount("https://", HTTPAdapter(max_retries=retry))
    return session


def fetch_market_data(coins: list[str], currency: str, session: requests.Session | None = None) -> list[dict]:
    """Chiama l'API pubblica CoinGecko e restituisce i dati di mercato."""
    session = session or make_session()
    params = {
        "vs_currency": currency,
        "ids": ",".join(coins),
        "order": "market_cap_desc",
    }
    try:
        resp = session.get(API_URL, params=params, timeout=15)
        resp.raise_for_status()
    except requests.RequestException as exc:
        raise FetchError(f"Errore nel recupero dati da CoinGecko: {exc}") from exc

    data = resp.json()
    if not isinstance(data, list):
        raise FetchError(f"Risposta inattesa dall'API: {data!r}")

    missing = set(coins) - {c.get("id") for c in data}
    if missing:
        print(f"Attenzione: nessun dato per {', '.join(sorted(missing))} (id non valido?)", file=sys.stderr)
    return data


def build_report(data: list[dict], filename: str | Path, currency: str = "eur", now: datetime | None = None) -> Path:
    """Genera un file Excel formattato a partire dai dati di mercato."""
    now = now or datetime.now()
    cur = currency.upper()
    sym = CURRENCY_SYMBOLS.get(currency.lower(), cur)
    money = f'#,##0.00"{sym}"'
    money_int = f'#,##0"{sym}"'

    wb = Workbook()
    ws = wb.active
    ws.title = "Report prezzi"

    ws["A1"] = f"Report prezzi criptovalute ({cur}) — generato il {now:%d/%m/%Y %H:%M}"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:F1")

    headers = ["Nome", "Simbolo", f"Prezzo ({cur})", "Variazione 24h (%)", f"Cap. di mercato ({cur})", f"Volume 24h ({cur})"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    first_row = 4
    row = first_row
    for coin in data:
        ws.cell(row=row, column=1, value=coin.get("name"))
        ws.cell(row=row, column=2, value=(coin.get("symbol") or "").upper())
        ws.cell(row=row, column=3, value=coin.get("current_price")).number_format = money
        change = coin.get("price_change_percentage_24h") or 0
        change_cell = ws.cell(row=row, column=4, value=change / 100)
        change_cell.number_format = "0.00%"
        change_cell.font = POS_FONT if change >= 0 else NEG_FONT
        ws.cell(row=row, column=5, value=coin.get("market_cap")).number_format = money_int
        ws.cell(row=row, column=6, value=coin.get("total_volume")).number_format = money_int
        row += 1
    last_row = row - 1

    for i, width in enumerate([16, 10, 16, 18, 22, 22], start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A4"

    if data:
        chart = BarChart()
        chart.title = "Variazione 24h"
        chart.y_axis.title = "%"
        chart.y_axis.numFmt = "0%"
        chart.legend = None
        chart.x_axis.tickLblPos = "low"  # etichette sotto il grafico anche con barre negative
        values = Reference(ws, min_col=4, min_row=3, max_row=last_row)
        labels = Reference(ws, min_col=1, min_row=first_row, max_row=last_row)
        chart.add_data(values, titles_from_data=True)
        chart.set_categories(labels)
        chart.height, chart.width = 7.5, 16
        ws.add_chart(chart, f"A{last_row + 3}")

    path = Path(filename)
    wb.save(path)
    return path


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Genera un report Excel con i prezzi delle criptovalute (dati CoinGecko).")
    parser.add_argument("--coins", nargs="+", default=DEFAULT_COINS, help="id CoinGecko delle monete (default: %(default)s)")
    parser.add_argument("--currency", default="eur", help="valuta di riferimento, es. eur, usd (default: %(default)s)")
    parser.add_argument("--output", "-o", default="crypto_report.xlsx", help="file di output (default: %(default)s)")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        data = fetch_market_data([c.lower() for c in args.coins], args.currency.lower())
    except FetchError as exc:
        print(exc, file=sys.stderr)
        return 1
    if not data:
        print("Nessun dato ricevuto: controlla gli id delle monete.", file=sys.stderr)
        return 1
    path = build_report(data, args.output, args.currency)
    print(f"Report salvato in: {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
