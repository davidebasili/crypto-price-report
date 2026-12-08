# crypto-price-report

[![CI](https://github.com/davidebasili/crypto-price-report/actions/workflows/ci.yml/badge.svg)](https://github.com/davidebasili/crypto-price-report/actions/workflows/ci.yml)

Script Python di automazione: interroga l'API pubblica di [CoinGecko](https://www.coingecko.com/en/api), recupera i prezzi delle criptovalute scelte e genera un **report Excel formattato** (variazioni 24h colorate, capitalizzazione, volumi e grafico), pronto da consultare o allegare a un'email.

Dimostra un pattern molto richiesto dalle piccole aziende: *"prendi dati da una fonte esterna e mandami un report leggibile, senza che io debba controllare a mano"*.

![Esempio di report generato (dati di esempio)](docs/esempio-report.png)
<sub>Report generato con dati di esempio.</sub>

## Stack
- Python 3.10+
- `requests` con retry automatico (backoff su errori 429/5xx)
- `openpyxl` per il file Excel: formati valuta e percentuale, colori condizionali, grafico a barre
- `pytest` + GitHub Actions per i test automatici

## Uso
```bash
pip install -r requirements.txt

# report di default: BTC, ETH, SOL, ADA, DOGE in euro
python report.py

# monete, valuta e file a scelta
python report.py --coins bitcoin ethereum --currency usd --output btc_eth.xlsx
```

| Opzione | Default | Descrizione |
|---|---|---|
| `--coins` | bitcoin ethereum solana cardano dogecoin | id CoinGecko delle monete |
| `--currency` | eur | valuta di riferimento (eur, usd, gbp, ...) |
| `--output`, `-o` | crypto_report.xlsx | percorso del file generato |

## Test
```bash
pip install pytest
pytest -q
```
I test non chiamano la rete: la risposta dell'API viene simulata e il file Excel generato viene riletto per controllare valori, formati e colori.

## Cosa dimostra
- Consumo di API REST esterne con gestione di errori, timeout e rate limit
- Generazione automatica di report Excel curati, con grafico
- Script configurabile da riga di comando e coperto da test
- Codice facile da adattare ad altre fonti dati o altri output (PDF, email, Google Sheets)

## Possibili estensioni
- Invio automatico del report via email ogni mattina
- Esecuzione pianificata con `cron` o GitHub Actions
- Storico dei prezzi su Google Sheets o database

## Licenza
MIT
