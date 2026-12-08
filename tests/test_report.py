from datetime import datetime

import pytest
import requests
from openpyxl import load_workbook

import report

SAMPLE = [
    {"id": "bitcoin", "name": "Bitcoin", "symbol": "btc", "current_price": 60000.5,
     "price_change_percentage_24h": 2.5, "market_cap": 1_200_000_000_000, "total_volume": 30_000_000_000},
    {"id": "ethereum", "name": "Ethereum", "symbol": "eth", "current_price": 3000.25,
     "price_change_percentage_24h": -1.25, "market_cap": 360_000_000_000, "total_volume": 15_000_000_000},
]


def test_build_report_scrive_dati_e_formati(tmp_path):
    out = report.build_report(SAMPLE, tmp_path / "r.xlsx", "eur", now=datetime(2026, 1, 2, 9, 30))
    ws = load_workbook(out)["Report prezzi"]

    assert "02/01/2026 09:30" in ws["A1"].value
    assert ws["A4"].value == "Bitcoin"
    assert ws["B5"].value == "ETH"
    assert ws["D4"].value == pytest.approx(0.025)
    assert ws["D5"].value == pytest.approx(-0.0125)
    assert ws["C4"].number_format.endswith('"€"')
    assert ws["D4"].font.color.rgb.endswith("1B8A3A")  # verde
    assert ws["D5"].font.color.rgb.endswith("C0392B")  # rosso
    assert len(ws._charts) == 1


def test_build_report_valuta_usd(tmp_path):
    ws = load_workbook(report.build_report(SAMPLE, tmp_path / "r.xlsx", "usd"))["Report prezzi"]
    assert ws["C3"].value == "Prezzo (USD)"
    assert ws["C4"].number_format.endswith('"$"')


def test_variazione_mancante_vale_zero(tmp_path):
    coin = dict(SAMPLE[0], price_change_percentage_24h=None)
    ws = load_workbook(report.build_report([coin], tmp_path / "r.xlsx"))["Report prezzi"]
    assert ws["D4"].value == 0


class FakeResponse:
    def __init__(self, payload, status=200):
        self.payload, self.status_code = payload, status

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(f"{self.status_code}")

    def json(self):
        return self.payload


class FakeSession:
    def __init__(self, response=None, exc=None):
        self.response, self.exc, self.calls = response, exc, []

    def get(self, url, params=None, timeout=None):
        self.calls.append(params)
        if self.exc:
            raise self.exc
        return self.response


def test_fetch_passa_parametri_corretti():
    s = FakeSession(FakeResponse(SAMPLE))
    assert report.fetch_market_data(["bitcoin", "ethereum"], "usd", session=s) == SAMPLE
    assert s.calls[0]["ids"] == "bitcoin,ethereum"
    assert s.calls[0]["vs_currency"] == "usd"


def test_fetch_errore_di_rete():
    s = FakeSession(exc=requests.ConnectionError("offline"))
    with pytest.raises(report.FetchError):
        report.fetch_market_data(["bitcoin"], "eur", session=s)


def test_fetch_risposta_non_valida():
    with pytest.raises(report.FetchError):
        report.fetch_market_data(["bitcoin"], "eur", session=FakeSession(FakeResponse({"error": "x"})))


def test_main_end_to_end(tmp_path, monkeypatch):
    monkeypatch.setattr(report, "fetch_market_data", lambda coins, cur: SAMPLE)
    out = tmp_path / "out.xlsx"
    assert report.main(["--coins", "bitcoin", "ethereum", "-o", str(out)]) == 0
    assert out.exists()
