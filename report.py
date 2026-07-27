"""
crypto-price-report
--------------------
Script di automazione: interroga l'API pubblica di CoinGecko, prende i prezzi
delle principali criptovalute e genera automaticamente un report Excel
formattato, pronto da consultare o inviare via email.

Dimostra: consumo di API REST, gestione errori, generazione report con
openpyxl, formattazione professionale (niente numeri "a caso" nel codice:
tutto calcolato/formattato a runtime).

Uso:
    pip install requests openpyxl
    python report.py
"""

import sys
from datetime import datetime

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

API_URL = "https://api.coingecko.com/api/v3/coins/markets"
COINS = ["bitcoin", "ethereum", "solana", "cardano", "dogecoin"]

HEADER_FILL = PatternFill("solid", fgColor="1E2A38")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")
POS_FONT = Font(name="Calibri", color="1B8A3A")
NEG_FONT = Font(name="Calibri", color="C0392B")


def fetch_market_data():
    """Chiama l'API pubblica CoinGecko e restituisce i dati grezzi."""
    params = {
        "vs_currency": "eur",
        "ids": ",".join(COINS),
        "order": "market_cap_desc",
    }
    try:
        resp = requests.get(API_URL, params=params, timeout=15)
        resp.raise_for_status()
        return resp.json()
    except requests.RequestException as exc:
        print(f"Errore nel recupero dati da CoinGecko: {exc}", file=sys.stderr)
        sys.exit(1)


def build_report(data, filename="crypto_report.xlsx"):
    """Genera un file Excel formattato a partire dai dati di mercato."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Report prezzi"

    ws["A1"] = f"Report prezzi criptovalute — generato il {datetime.now():%d/%m/%Y %H:%M}"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:F1")

    headers = ["Nome", "Simbolo", "Prezzo (EUR)", "Variazione 24h (%)", "Cap. di mercato (EUR)", "Volume 24h (EUR)"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    row = 4
    for coin in data:
        ws.cell(row=row, column=1, value=coin.get("name"))
        ws.cell(row=row, column=2, value=(coin.get("symbol") or "").upper())
        ws.cell(row=row, column=3, value=coin.get("current_price")).number_format = '#,##0.00"€"'
        change = coin.get("price_change_percentage_24h") or 0
        change_cell = ws.cell(row=row, column=4, value=change / 100)
        change_cell.number_format = "0.00%"
        change_cell.font = POS_FONT if change >= 0 else NEG_FONT
        ws.cell(row=row, column=5, value=coin.get("market_cap")).number_format = '#,##0"€"'
        ws.cell(row=row, column=6, value=coin.get("total_volume")).number_format = '#,##0"€"'
        row += 1

    for i, width in enumerate([16, 10, 16, 18, 20, 20], start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    wb.save(filename)
    print(f"Report salvato in: {filename}")


if __name__ == "__main__":
    market_data = fetch_market_data()
    build_report(market_data)
