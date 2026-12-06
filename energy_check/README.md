# Confronto Forniture Energia

Tool locale (Python Shiny) per l'efficientamento energetico di luce e gas. Carichi due Excel e il tool:

- segnala con un **alert** (popup + indicatori in alto) i clienti per cui un fornitore ha un prezzo più basso
- ordina le **opportunità** per priorità (alta / media / bassa)
- tiene a parte i **prospect**: contratti non ancora sottoscritti, e ti avvisa quando conviene ricontattarli
- calcola i **compensi** (maturati, da maturare, totale, lordo e netto)
- fa il **backtesting**: quanto pagavano prima e quanto pagano ora
- mostra il **PUN** reale, aggiornato da solo dal sito GME
- esporta tutto in un Excel

## Avvio (Windows)
1. Prima volta: doppio clic su `Setup_Iniziale.bat` (crea l'ambiente Python in `%LOCALAPPDATA%\EnergyCheck\venv`,
   un percorso corto: dentro cartelle profonde come OneDrive Windows blocca l'installazione)
2. Poi: `Avvia_Confronto_Energia.bat` (il browser si apre da solo; se la porta 8031 è occupata ne usa un'altra)

Da terminale: `pip install -r requirements.txt` e `shiny run app.py`.

## File da caricare
**Clienti** (una riga per contratto: luce e gas sono due righe)
`Luce/Gas, Nome, Cognome, Fisso/Variabile, Prezzo` obbligatorie. Facoltative:
`CCV, Fornitore attuale, Durata contratto in mesi, Mese prima fornitura, Erogazione bolletta, Info,
Fisso/Variabile Precedente, Prezzo Precedente, CCV Precedente, Fornitore Precedente`, `Consumo annuo` e
- **`Cliente`**: `Sì` se il contratto è sottoscritto, `No` se non lo è e hai solo la bolletta. Vuoto = Sì.
  Le righe `No` compaiono **solo** nella scheda Prospect.
- **`Status compensi`**: `Da ricevere` oppure `Ricevuto`. Vuoto = Da ricevere.

**Fornitori** (una riga per offerta)
`Luce/Gas, Fornitore, Fisso/Variabile, Prezzo` obbligatorie; facoltative: `Offerta, CCV, Durata contratto in mesi,
Erogazione bolletta, Info`.

Prezzi in €/kWh (luce) e €/Smc (gas), uguali nei due file. In `sample_data/` trovi i file di esempio
(`*_esempio.xlsx` = i tuoi, `*_demo.xlsx` = dati di fantasia più ricchi, quelli del pulsante "Carica dati di esempio").

## Regole
- Si confronta luce con luce e gas con gas; di default anche fisso con fisso e variabile con variabile.
- Alert se il prezzo del fornitore è **strettamente inferiore** (a parità non scatta); soglia minima di risparmio in %.
- **CCV**: con l'interruttore acceso il confronto usa il costo annuo stimato = prezzo x consumo + CCV x 12
  (x 1 se la CCV è già annua). CCV mancante = 0.
- **Consumo**: se il file non lo riporta si usa quello ipotizzato nei parametri (default 2.700 kWh e 1.400 Smc/anno).
- **Priorità** dei clienti: alta se risparmio >= 10% o contratto scaduto/in scadenza entro 3 mesi; media se >= 3%.
- **Prospect**: "da contattare" se il contratto scade (o è scaduto) entro N mesi (default 3) oppure se c'è un'offerta con
  risparmio >= X% (default 10); altrimenti "da monitorare". Non entrano in Opportunità, Backtesting né Compensi.
- **Compensi**: 41 € lordi per contratto (ogni riga con Cliente = Sì), netto = lordo meno il 20% di tasse; entrambi
  modificabili. "Già maturato" = status Ricevuto, "Da maturare" = Da ricevere. Lo status si cambia nella scheda
  (seleziona i contratti e premi il pulsante) e si salva scaricando l'Excel clienti aggiornato.
- **PUN**: media aritmetica dei prezzi orari del Mercato del Giorno Prima (GME); mensile = media dei giorni.
  Il tool scarica da solo i giorni mancanti dal sito GME (senza credenziali) e li conserva in
  `%LOCALAPPDATA%\EnergyCheck\pun_cache.json`. Se la rete aziendale blocca il sito usa l'ultimo dato salvato o, in
  mancanza, un riferimento incluso nell'app (dichiarato "non aggiornato"); puoi anche inserire il PUN a mano.
  Il sito GME non offre un'interfaccia documentata per questo download: se un giorno cambia, il tool lo segnala e
  continua a funzionare con gli ultimi dati.
- Il confronto non considera oneri, imposte e condizioni contrattuali. Le cifre in euro sono stime.

## File del progetto
`app.py` interfaccia · `core/` lettura file, confronto, backtest, compensi, PUN, export · `www/` stili e font
(Plus Jakarta Sans e Inter, licenza OFL, inclusi: funzionano offline) · `sample_data/` esempi ·
`test_core.py`, `test_pun.py` test (`pytest`)
