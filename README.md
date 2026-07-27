# crypto-price-report

Script Python di automazione: interroga l'API pubblica di [CoinGecko](https://www.coingecko.com/en/api), recupera i prezzi delle principali criptovalute e genera automaticamente un **report Excel formattato** (variazione 24h colorata, capitalizzazione, volumi), pronto da consultare o allegare a un'email.

Progetto personale — dimostra un pattern molto richiesto dai piccoli clienti: *"prendi dati da una fonte esterna e mandami un report leggibile, senza che io debba controllare manualmente"*.

## Stack
- Python 3
- `requests` per il consumo dell'API REST
- `openpyxl` per generare il file Excel (formattazione condizionale, valuta, percentuali)

## Uso
```bash
pip install -r requirements.txt
python report.py
```
Genera `crypto_report.xlsx` nella cartella corrente.

## Cosa dimostra
- Consumo di API REST esterne e gestione errori di rete
- Generazione automatica di report Excel formattati professionalmente
- Codice riutilizzabile: bastano poche righe per cambiare fonte dati o output (PDF, email, Google Sheets)

## Possibili estensioni (idee per un cliente vero)
- Invio automatico del report via email ogni mattina
- Programmazione con `cron` per esecuzione giornaliera
- Salvataggio storico su Google Sheets invece che Excel locale
