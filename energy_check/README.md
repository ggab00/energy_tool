# Confronto Forniture Energia

Tool locale (Python Shiny) per l'efficientamento energetico di luce e gas. Carichi due Excel e il tool:

- segnala con un **alert** (popup + indicatore in alto) i clienti per cui un fornitore ha un prezzo più basso
- ordina le **opportunità** per priorità (alta / media / bassa)
- fa il **backtesting**: quanto pagavano prima e quanto pagano ora
- esporta tutto in un Excel

## Avvio (Windows)
1. Prima volta: doppio clic su `Setup_Iniziale.bat` (crea l'ambiente Python in `%LOCALAPPDATA%\EnergyCheck\venv`,
   un percorso corto: dentro cartelle profonde come OneDrive Windows blocca l'installazione)
2. Poi: `Avvia_Confronto_Energia.bat` (il browser si apre da solo; se la porta 8031 è occupata ne usa un'altra)

Da terminale: `pip install -r requirements.txt` e `shiny run app.py`.

## File da caricare
**Clienti** (una riga per fornitura: luce e gas sono due righe)
`Luce/Gas, Nome, Cognome, Fisso/Variabile, Prezzo` obbligatorie; facoltative: `CCV, Fornitore attuale,
Durata contratto in mesi, Mese prima fornitura, Erogazione bolletta, Info, Fisso/Variabile Precedente,
Prezzo Precedente, CCV Precedente, Fornitore Precedente` (e `Consumo annuo`).

**Fornitori** (una riga per offerta)
`Luce/Gas, Fornitore, Fisso/Variabile, Prezzo` obbligatorie; facoltative: `Offerta, CCV, Durata contratto in mesi,
Erogazione bolletta, Info`.

Prezzi in €/kWh (luce) e €/Smc (gas), uguali nei due file. In `sample_data/` trovi i file di esempio
(`*_esempio.xlsx` = i tuoi, `*_demo.xlsx` = dati di fantasia più ricchi, gli stessi del pulsante "Carica dati di esempio").

## Regole
- Si confronta luce con luce e gas con gas; di default anche fisso con fisso e variabile con variabile.
- Alert se il prezzo del fornitore è **strettamente inferiore** (a parità non scatta); soglia minima di risparmio in %.
- Cliente senza prezzo → resta in elenco come "Non confrontabile". Righe con valori sbagliati → scheda *Controlli*.
- **CCV**: con l'interruttore acceso il confronto usa il costo annuo stimato = prezzo × consumo + CCV × 12
  (o × 1 se la CCV è già annua: si sceglie nei parametri). CCV mancante = 0.
- **Consumo**: se il file non lo riporta si usa il consumo ipotizzato nei parametri (default 2.700 kWh e 1.400 Smc
  all'anno). Le cifre in euro sono stime.
- **Priorità**: alta se risparmio ≥ 10% (modificabile) o contratto scaduto / in scadenza entro 3 mesi (modificabile,
  serve *Mese prima fornitura* + *Durata*); media se risparmio ≥ 3%; bassa gli altri.
- **Backtesting**: esito sul costo annuo stimato (sul solo prezzo se manca il consumo); "invariato" sotto lo 0,05%.
- Il confronto non considera oneri, imposte e condizioni contrattuali.

## File del progetto
`app.py` interfaccia · `core/` lettura file, confronto, backtest, export · `www/` stili · `sample_data/` esempi ·
`test_core.py` test (`pytest`)
