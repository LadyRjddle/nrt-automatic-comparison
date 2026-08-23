# NRT Automatic Comparison

Tool Python per automatizzare i **NRT (Non Regression Test)** che finora venivano fatti a mano dal team BW: prende due dataset (es. estrazione FW5 vs FW3, o estrazione sorgente vs PSA dopo l'InfoPackage), li allinea su una chiave e confronta ogni colonna, producendo un file Excel con la stessa logica del template manuale — ma con in più una **tolleranza configurabile** (numerica e sulle date) per distinguere le differenze "vere" da quelle dovute a scarti minimi (es. 1 giorno di sfasamento in una data di caricamento, un arrotondamento).

**Testato sui tuoi file**: sui due NRT `2LIS_11_VAITM` e `2LIS_11_VASCL` che mi hai passato, il conteggio delle differenze prodotto dallo script combacia **esattamente** con quello del foglio "Result" fatto a mano (0 scostamenti su 201 e 193 colonne rispettivamente). Il terzo file (`ARR_FIAR...`) è invece un test book con screenshot/analisi manuali incollate (non dati tabellari strutturati), quindi non è replicabile 1:1 con questo approccio — ma la logica di confronto a chiave+colonne è la stessa base che si usa in quell'analisi (es. "Open Invoices FW5 vs FW3 vs KE7").

---

## Cosa fa

1. Carica **due dataset** (Excel o CSV) — dataset A (riferimento) e dataset B (da verificare).
2. Li allinea usando una o più **colonne chiave** (es. numero documento, o una combinazione di campi — come la colonna `concat` del template).
3. Confronta tutte le colonne in comune, cella per cella.
4. Per ogni cella classifica il risultato come:
   - **MATCH** — valori uguali (gestisce anche `None` vs stringa vuota come "uguali", come faceva il team a mano).
   - **TOLLERANZA** — valori diversi ma entro la soglia configurata (es. differenza numerica ≤ 0.01, o data che si scosta di ≤ 1 giorno).
   - **MISMATCH** — differenza reale.
5. Genera un file Excel con:
   - `Read Me` — spiegazione dei fogli (come nel template originale)
   - `Result` — matrice larga con contatore MISMATCH per colonna in alto (equivalente a "COUNTER FALSE") + colori (verde/giallo/rosso)
   - `Differenze` — elenco puntuale di ogni singola differenza, con valore A, valore B e il motivo (utile per capire *subito* cosa guardare, invece di scorrere 200 colonne)
   - `Riepilogo` — % di match per colonna, ordinato dalle colonne più problematiche
   - `Solo in A` / `Solo in B` — righe che esistono in un dataset ma non nell'altro (chiave non trovata)
   - Fogli con i dati originali A e B
   - `Config tolleranza` — i parametri usati, per tracciabilità

---

## Struttura dei file

```
nrt_tool/
├── nrt_compare.py    # motore di confronto (logica pura, riusabile)
├── nrt_report.py      # genera il file Excel di output
├── main.py             # esecuzione da riga di comando
├── app.py               # interfaccia web (Streamlit) - stessa logica, con upload file
├── requirements.txt
└── README.md
```

---

## 1. Uso in locale (riga di comando)

### Installazione

Serve Python 3.10+ (va bene anche 3.9). Da terminale, nella cartella `nrt_tool`:

```bash
python3 -m venv venv
source venv/bin/activate          # su Windows: venv\Scripts\activate
pip install -r requirements.txt
```

Questo installa `pandas`, `openpyxl`, `numpy`, `streamlit`.

### Esecuzione

```bash
python main.py rif.xlsx test.xlsx --key CONCAT --output risultato.xlsx
```

Esempio più completo, replicando il caso VAITM (FW5 vs FW3, tolleranza di 1 giorno sulle date):

```bash
python main.py NRT_Template_Test_Document_2LIS_11_VAITM.xlsx NRT_Template_Test_Document_2LIS_11_VAITM.xlsx \
    --sheet-a FW5 --sheet-b FW3 \
    --header-row-a 1 --header-row-b 1 \
    --key concat \
    --name-a FW5 --name-b FW3 \
    --date-tol-days 1 \
    --output risultato_VAITM.xlsx
```

Note:
- `--sheet-a` / `--sheet-b`: nome del foglio Excel da usare (se il file ha più fogli).
- `--header-row-a` / `--header-row-b`: riga di intestazione, **contando da 0**. Nel template originale la riga con i nomi campo reali (`SOURSYSTEM`, `DOC_NUMBER`, ...) è la seconda riga del foglio → `--header-row-a 1`.
- `--key`: una colonna, o più separate da virgola (es. `--key DOC_NUMBER,S_ORD_ITEM`), usate per costruire la chiave di confronto (equivalente alla colonna `concat`).
- Tutte le opzioni di tolleranza: `--numeric-tol`, `--numeric-pct-tol`, `--date-tol-days`, `--case-insensitive`, `--no-trim`.

Elenco completo:

```bash
python main.py --help
```

### Uso come libreria in un tuo script Python

```python
from nrt_compare import load_table, compare_datasets, ToleranceConfig
from nrt_report import write_report

df_a = load_table("rif.xlsx", sheet="FW5", header_row=1)
df_b = load_table("test.xlsx", sheet="FW3", header_row=1)

tol = ToleranceConfig(date_tolerance_days=1, numeric_abs_tolerance=0.01)
result = compare_datasets(df_a, df_b, key_cols=["concat"], tolerance=tol, name_a="FW5", name_b="FW3")

write_report(result, "risultato.xlsx", tol, key_cols=["concat"])
```

---

## 2. Interfaccia web (locale)

Per provarla subito sul tuo computer, senza deploy:

```bash
streamlit run app.py
```

Si apre automaticamente nel browser su `http://localhost:8501`. Da lì: carichi i due file, scegli foglio/riga intestazione/colonne chiave/tolleranza, premi "Esegui confronto" e scarichi il file Excel risultato. Questa è la stessa interfaccia che vedrà il tuo capo online, una volta fatto il deploy (punto sotto).

---

## 3. Deploy gratuito (per farlo vedere online entro il 24 agosto)

L'opzione più rapida e **completamente gratuita** è **Streamlit Community Cloud**, pensato apposta per app come questa (nessuna carta di credito richiesta).

### Passo per passo

1. **Crea un account GitHub** (se non l'hai già) su [github.com](https://github.com).
2. **Crea un nuovo repository** (puoi anche renderlo privato) e carica dentro tutti i file di questa cartella (`app.py`, `nrt_compare.py`, `nrt_report.py`, `main.py`, `requirements.txt`).
   - Via web: "Add file" → "Upload files" → trascina i file → "Commit".
   - Oppure da terminale:
     ```bash
     git init
     git add .
     git commit -m "NRT automatic comparison tool"
     git branch -M main
     git remote add origin https://github.com/<tuo-utente>/<nome-repo>.git
     git push -u origin main
     ```
3. Vai su **[share.streamlit.io](https://share.streamlit.io)** e accedi con l'account GitHub.
4. Clicca **"New app"**, seleziona il repository appena creato, il branch (`main`) e come **"Main file path"** metti `app.py`.
5. Clicca **"Deploy"**. Dopo 1-2 minuti l'app è online con un link tipo `https://<nome-a-caso>.streamlit.app`, condivisibile con il tuo capo.

Nessun costo, nessuna configurazione server: Streamlit Community Cloud legge da solo `requirements.txt` e installa le dipendenze.

**Nota sui dati**: se i file che confrontate contengono dati aziendali sensibili, valuta di rendere il repository e l'app **privati** (Streamlit Community Cloud lo permette collegando repo privati) o, se serve massima riservatezza, valuta poi un deploy interno (es. server aziendale con Docker) — ma per la demo del 24 agosto questa soluzione gratuita va benissimo.

### Alternative gratuite (se preferisci non usare Streamlit)

- **Hugging Face Spaces** (gratis, supporta anch'esso Streamlit/Gradio) — utile se già usate account HF.
- **Render.com** (free tier, ma con "sleep" dopo inattività, quindi il primo accesso è più lento).

Streamlit Community Cloud resta la scelta più semplice e diretta per questo caso.

---

## 4. Come è stata validata la logica

Ho preso i due file NRT che mi hai passato (`2LIS_11_VAITM` e `2LIS_11_VASCL`), estratto i fogli `FW5` e `FW3` (le due estrazioni da confrontare), e fatto girare il tool usando come chiave la colonna `concat` (esattamente come nel template manuale). Il conteggio di differenze per colonna prodotto dallo script è risultato **identico** a quello nel foglio `Result` originale, per tutte le colonne, in entrambi i file. Questo conferma che la logica di confronto (allineamento su chiave, gestione di `None`/stringa vuota come equivalenti, confronto esatto in assenza di tolleranza) replica fedelmente quanto fatto finora a mano.

La tolleranza è una funzionalità **aggiuntiva** (il template manuale non la aveva): l'ho provata sulle colonne data (`CH_ON`, `ST_UP_DTE`) dove il file originale mostrava scarti di pochi giorni — con `--date-tol-days 1` queste vengono correttamente segnalate come "TOLLERANZA" invece che "MISMATCH secco", così potete distinguere a colpo d'occhio un vero problema di dato da uno sfasamento di caricamento.

---

## Prossimi passi possibili (se serve estendere)

- Aggiungere un terzo confronto in cascata (es. KE7 vs PSA, come nel template) — la funzione `compare_datasets` è già pensata per essere richiamata più volte in sequenza.
- Salvare in `Config tolleranza` regole diverse per colonna (`ToleranceConfig.per_column`, già supportato nel motore, non ancora esposto nell'interfaccia web — semplice da aggiungere).
- Se in futuro vorrete che il "ML" citato dal tuo capo faccia qualcosa in più del confronto deterministico (es. classificare automaticamente se una differenza è "plausibilmente accettabile" imparando dai casi passati), la tabella `Differenze` prodotta qui è già nel formato giusto per diventare un dataset di training.
