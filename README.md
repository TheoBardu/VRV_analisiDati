# VRV_analisiDati

Analisi automatizzata della **valutazione del rischio da vibrazioni meccaniche**
(D.Lgs 81/2008, Titolo VIII Capo III, Allegato XXXV): vibrazioni al sistema
mano-braccio (**HAV**) e al corpo intero (**WBV**).

Il codice sostituisce il foglio di calcolo che finora veniva aggiornato a mano:
legge gli excel delle misure, esegue i calcoli, produce i due excel di risultato
gia' formattati e ne esporta i PDF di allegato.

E' l'analogo, per le vibrazioni, di `VRR_analisiDati` (rumore).

---

## Installazione

Servono Python 3 con `pandas` e `openpyxl`, e — solo per l'export dei PDF —
LibreOffice (comando `soffice` nel PATH).

```bash
pip install pandas openpyxl
```

## Uso

1. Compilare `parameters.py` (almeno `main_directory`).
2. Lanciare:

```bash
python main.py
```

Opzioni da riga di comando:

```bash
python main.py --main-directory /percorso/della/cartella   # sovrascrive parameters.py
python main.py --no-pdf                                    # salta l'export dei PDF
```

## Struttura delle cartelle

```
<cartella superiore>/
├── scheda_gruppi_dpi.xlsx        <- FUORI dalla main_directory
└── <main_directory>/             <- p.es. .../AZIENDA/Vibrazioni
    ├── misure/
    │   ├── misureHAV.xlsx
    │   ├── misureWBV.xlsx
    │   └── datiCostr.xlsx
    └── output/                   <- creata dal codice
        ├── misureVIB.xlsx
        ├── VR_VIB.xlsx
        ├── VRV_analisiDati.log
        └── allegati/
            ├── misureVIB_HAV.pdf
            ├── misureVIB_WBV.pdf
            ├── datiCostr.pdf
            └── VR_VIB.pdf
```

I nomi dei file e delle cartelle sono tutti modificabili in `parameters.py`.

## File del progetto

| file | contenuto |
|---|---|
| `parameters.py` | configurazione utente: cartelle, nomi file, costanti di calcolo, soglie |
| `config.py` | struttura dei fogli (colonne, righe, colori, etichette) e configurazione del log |
| `analisi_datiVIB.py` | classe `files` (lettura excel) e classe `analisi` (calcoli) |
| `excel_vib.py` | classe `excel_file`: scrittura di `misureVIB.xlsx` e `VR_VIB.xlsx` |
| `main.py` | script di esecuzione |
| `templates/` | template excel usati per la scrittura (vedi sotto) |
| `utility/export_excel2pdf.py` | export PDF con LibreOffice headless |
| `utility/crea_templates.py` | rigenerazione dei template dai fogli di calcolo di riferimento |
| `tests/general_test.py` | test end-to-end su dati sintetici |

### Template

`misureVIB.xlsx` e `VR_VIB.xlsx` vengono generati a partire dai file in
`templates/`, che sono copie ripulite dei fogli di calcolo compilati finora a
mano: cosi' intestazioni, celle unite, font, bordi, colori e impostazioni di
stampa restano identici all'originale. Il codice scrive i **valori calcolati**
(non le formule) e adatta al contenuto il numero di righe delle tabelle e
l'area di stampa.

Se il layout dei fogli di riferimento cambia, si rigenerano i template con:

```bash
python utility/crea_templates.py /percorso/misureVIB.xlsx /percorso/VR_VIB.xlsx
```

e si aggiornano di conseguenza le costanti di layout in `config.py`.

---

## Calcoli

### Lettura di misureHAV.xlsx / misureWBV.xlsx

Le intestazioni di questi file vivono su celle unite distribuite su piu'
righe: leggerle per nome non e' affidabile, ma nemmeno la posizione delle
colonne e' fissa da un file all'altro (alcuni hanno una colonna aggiuntiva di
descrizione del compito prima dei dati, altri no, altri ancora una colonna
vuota iniziale). Il codice individua percio' le colonne dall'intestazione:
cerca l'etichetta `foto` e le tre etichette `Sec.` (una per MISURA n°1/2/3) e
calcola le posizioni di ID/Descrizione/Marca/Modello e di Tm/X/Y/Z (+VDVx/y/z
per il WBV) come offset da quelle, invece di usare indici fissi. Se non trova
queste etichette sulla stessa riga il file viene rifiutato con un errore
esplicito, invece di produrre dati letti in colonne sbagliate.

### Step 1 — misure (foglio `HAV` e foglio `WBV` di `misureVIB.xlsx`)

**HAV**, per ogni misura k = 1, 2, 3:

```
Aw(sum),Tk = radq(X_k^2 + Y_k^2 + Z_k^2)
Aw(sum),Tp = media dei Aw(sum),Tk disponibili        <- valore di calcolo dell'attrezzatura
UL         = Aw(sum),Tp * C_P_HAV                    (default 0.10)
US         = Aw(sum),Tp * C_S                        (default 0.01)
UA(HAV)    = radq( SOMMA_k (Aw(sum),Tk - Aw(sum),Tp)^2 ) / 6
U          = radq(UL^2 + US^2 + UA^2)
Tmax Limite = 480 se Aw <= 5,   altrimenti (5^2 * 480) / Aw^2
Tmax Azione = 480 se Aw <= 2.5, altrimenti (2.5^2 * 480) / Aw^2
Valore limite su brevi periodi: SUPERATO se (Aw + U) > 20
```

**WBV**:

```
Xmed, Ymed, Zmed = medie per asse delle tre misure
Aw(max),Tp = MAX(1.4*Xmed, 1.4*Ymed, Zmed)           <- valore di calcolo
asse maggiormente sollecitato = quello che realizza il massimo
UL         = Aw(max),Tp * C_P_WBV                    (default 0.05)
US         = Aw(max),Tp * C_S
Amax_k     = componente dell'asse dominante della misura k (1.4*X_k, 1.4*Y_k oppure Z_k)
UA(WBV)    = radq( SOMMA_k (Amax_k - Aw(max),Tp)^2 / 6 )
U          = radq(UL^2 + US^2 + UA^2)
VDV_k      = VDV della componente dell'asse dominante
FC         = MAX(VDV_k) / Aw(max),Tp     -> caratteristiche impulsive se FC >= 9
Tmax Limite = 480 se Aw <= 1,   altrimenti (1^2 * 480) / Aw^2
Tmax Azione = 480 se Aw <= 0.5, altrimenti (0.5^2 * 480) / Aw^2
Valore limite su brevi periodi: SUPERATO se (Aw + U) > 1.5
```

> Nota: nel calcolo di UA la divisione per 6 e' **fuori** dalla radice per HAV e
> **dentro** per WBV, esattamente come nei fogli di calcolo di riferimento.

### Step 2 — gruppi omogenei (`VR_VIB.xlsx`, un foglio `Scheda N` per gruppo)

Separatamente per HAV e WBV, con `Ti` = tempo di esposizione del compito:

```
A(8)    = radq( SOMMA_i (Aw_i^2 * Ti) / 480 )
A(8)_U  = radq( SOMMA_i ((Aw_i + U_i)^2 * Ti) / 480 )
UA(8)   = A(8)_U - A(8)
A(8)MAX = A(8) + UA(8)
Dy      = 31.8 / A(8)MAX^1.06        (solo HAV, anni di esposizione)
```

Classe di rischio su `A(8)MAX` (soglie in `parameters.py`):

| classe | HAV | WBV | colore |
|---|---|---|---|
| bassa | < 2.5 | < 0.5 | verde |
| media | 2.5 ÷ 5.0 | 0.5 ÷ 1.0 | blu |
| alta | ≥ 5.0 | ≥ 1.0 | rosso |

### Risoluzione degli ID delle misure

Per ogni ID indicato nelle colonne `HAV` e `WBV` di `scheda_gruppi_dpi.xlsx` il
codice cerca, nell'ordine:

1. il file di misura del lato dichiarato dalla colonna;
2. l'altro file di misura — in questo caso la misura viene calcolata secondo il
   tipo del file in cui e' stata trovata e viene emesso un **warning** di
   incoerenza (nei file di esempio le due colonne risultano invertite);
3. `datiCostr.xlsx` (dati da banche dati o da libretto del costruttore):
   `Valore di calcolo = HAV + K` se la colonna HAV e' popolata, altrimenti `WBV`.
   Per le misure HAV, `K` (colonna "K (solo per HAV)") viene usato anche come
   incertezza `U` della misura, cosi' che UA(8) tenga conto del margine
   dichiarato dal costruttore; se `K` manca, l'incertezza non viene calcolata
   (resta 0). Per il WBV non esiste un `K` equivalente, l'incertezza resta 0;
4. se l'ID non viene trovato da nessuna parte la misura viene esclusa dal
   calcolo e a log compare il messaggio
   `Valore A(8) assente per mancanza di dati delle misure ...`.

Le righe con lo stesso ID dentro lo stesso gruppo omogeneo vengono aggregate
sommando i tempi (`Aw^2*T1 + Aw^2*T2 = Aw^2*(T1+T2)`).

`misureHAV.xlsx` e `misureWBV.xlsx` sono **opzionali**: se uno dei due manca,
la ricerca degli ID di quel tipo parte direttamente dal punto 3
(`datiCostr.xlsx`). Se invece nessuna riga di `scheda_gruppi_dpi.xlsx` dichiara
un ID né in colonna `HAV` né in colonna `WBV`, non c'e' nulla da calcolare:
l'analisi si interrompe subito con il warning `Nessun ID in HAV o WBV` e non
produce output.

---

## Note e differenze rispetto ai fogli di calcolo di riferimento

* **Valori invece di formule.** Gli excel prodotti contengono i valori gia'
  calcolati: nessun `#DIV/0!`, nessun ricalcolo necessario, righe e aree di
  stampa completamente dinamiche.
* **Misure incomplete.** Se una attrezzatura ha meno di tre misure, medie e
  incertezze sono calcolate sulle sole misure presenti (nel foglio di calcolo
  originale le celle vuote entravano nella media come zeri) e viene emesso un
  warning.
* **Incertezza UA (WBV) quando l'asse dominante e' Z.** Nel foglio WBV di
  riferimento, la formula che seleziona la componente dell'asse dominante
  della misura n°3 (usata per calcolare UA(WBV)) ha un errore di
  trascinamento: la cella `BQ` richiama `AE` (componente Y della misura n°2)
  invece di `AM` (componente Z della misura n°3), ripetuto identico su tutte
  le righe del foglio. L'effetto si vede solo quando l'asse maggiormente
  sollecitato e' Z: UA (e quindi U, UA(8), A(8)MAX) risultano diversi da
  quelli del foglio di riferimento. Il codice legge la componente Z della
  misura n°3 direttamente dal dataframe delle misure, quindi non ha questo
  problema: il valore calcolato e' quello corretto.
* **Soglie della classe di rischio.** Il foglio `VR_VIB.xlsx` di riferimento
  usava per HAV le soglie 2.46 e 4.96; qui i valori di default sono quelli di
  legge (2.5 e 5.0) e restano modificabili in `parameters.py`.
* **Arrotondamenti.** `DECIMALI` (default 2) vale per tutti i valori,
  `DECIMALI_INCERTEZZE` (default 3) per le sole colonne di incertezza: con due
  sole cifre le incertezze piu' piccole verrebbero scritte come zero.
* **Categoria delle misure.** La categoria dell'attrezzatura si legge dalla
  colonna subito dopo l'ID in `misureHAV.xlsx`/`misureWBV.xlsx` (es.
  "Carrello elevatore elettrico a forche"); se e' vuota si usa come fallback
  `datiCostr.xlsx` (stesso ID), e solo se manca da entrambe le fonti si
  scrive `/` (warning non bloccante). La colonna "Lavorazione e
  caratteristiche macchina attrezzatura" dell'output resta invece vuota: nei
  file di misura non c'e' una colonna affidabile, valida su tutti i layout,
  per la descrizione del compito svolto.

## Test

```bash
python tests/general_test.py
```

Genera dati sintetici in una cartella temporanea, esegue l'analisi completa e
verifica valori calcolati, fallback, messaggi di errore e struttura degli excel
prodotti (comprese le schede con piu' misure della capacita' del template).
