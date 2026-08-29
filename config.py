"""
config.py
Costanti di struttura del progetto VRV_analisiDati: nomi dei fogli, posizione
delle colonne nei file excel di input e nei template di output, etichette e
colori. Sono valori legati al LAYOUT dei fogli di calcolo, non parametri di
calcolo: quelli stanno in parameters.py e li modifica l'utente.
"""

import logging
import os
import sys

# ===========================================================================
# NOMI DEI FOGLI
# ===========================================================================

# scheda_gruppi_dpi.xlsx
SCHEDA_MANSIONI = 'Scheda_mansioni'
SCHEDA_DPI      = 'Scheda_DPI'

# datiCostr.xlsx
FOGLIO_DATI_COSTR = 'DatCostr'

# misureVIB.xlsx (output) e relativo template
FOGLIO_HAV = 'HAV'
FOGLIO_WBV = 'WBV'

# VR_VIB.xlsx (output): il template contiene un unico foglio modello che viene
# duplicato per ogni gruppo omogeneo in fogli chiamati "<PREFISSO_SCHEDA> <N>"
FOGLIO_MODELLO_VR = 'MODELLO'
PREFISSO_SCHEDA   = 'Scheda'

# Nomi dei file prodotti
NOME_MISURE_VIB = 'misureVIB.xlsx'
NOME_VR_VIB     = 'VR_VIB.xlsx'
NOME_LOG        = 'VRV_analisiDati.log'

# Nomi dei template (cartella templates/ del progetto)
TEMPLATE_MISURE = 'misureVIB_template.xlsx'
TEMPLATE_VR     = 'VR_VIB_template.xlsx'

# ===========================================================================
# COLONNE DEI FILE DI INPUT (indici 0-based, lettura posizionale)
# Le intestazioni di misureHAV/misureWBV vivono su celle unite su piu' righe:
# leggerle per nome non e' affidabile, si usa la posizione.
# ===========================================================================

# --- misureHAV.xlsx --------------------------------------------------------
IN_HAV = {
    'foto': 0, 'ID': 1, 'Descrizione': 2, 'Marca': 3, 'Modello': 4,
    # per ogni misura k: Tm, X, Y, Z
    'misure': [
        {'Tm': 5,  'X': 6,  'Y': 7,  'Z': 8},
        {'Tm': 9,  'X': 10, 'Y': 11, 'Z': 12},
        {'Tm': 13, 'X': 14, 'Y': 15, 'Z': 16},
    ],
}

# --- misureWBV.xlsx --------------------------------------------------------
IN_WBV = {
    'foto': 0, 'ID': 1, 'Descrizione': 2, 'Marca': 3, 'Modello': 4,
    # per ogni misura k: Tm, AEQ X/Y/Z, VDV X/Y/Z
    'misure': [
        {'Tm': 5,  'X': 6,  'Y': 7,  'Z': 8,  'VDVx': 9,  'VDVy': 10, 'VDVz': 11},
        {'Tm': 12, 'X': 13, 'Y': 14, 'Z': 15, 'VDVx': 16, 'VDVy': 17, 'VDVz': 18},
        {'Tm': 19, 'X': 20, 'Y': 21, 'Z': 22, 'VDVx': 23, 'VDVy': 24, 'VDVz': 25},
    ],
}

# Testo cercato nella prima colonna per individuare la riga di intestazione
# dei file di misura: i dati cominciano dalla riga successiva.
TESTO_INTESTAZIONE_MISURE = 'foto'

# --- datiCostr.xlsx --------------------------------------------------------
RIGA_INIZIO_DATI_COSTR = 4          # 0-based: i dati partono dalla riga 5 del foglio
# Area della tabella da stampare: dalla cella PRIMA_CELLA_STAMPA_DATI_COSTR alla
# colonna COL_STAMPA_DATI_COSTR (il foglio contiene celle di servizio lontane)
PRIMA_CELLA_STAMPA_DATI_COSTR = 'A2'
COL_STAMPA_DATI_COSTR = 'J'
COL_RIFERIMENTO_DATI_COSTR = 'A'   # l'ultima riga della tabella e' l'ultimo ID
IN_DATI_COSTR = {
    'ID': 0, 'Categoria': 1, 'Marca': 2, 'Modello': 3,
    'HAV': 4, 'WBV': 5, 'K': 6,
    'Valore di calcolo': 7, 'Tmax Limite': 8, 'Tmax Azione': 9,
    'Fonte': 10,
}

# --- scheda_gruppi_dpi.xlsx ------------------------------------------------
RIGA_INTESTAZIONE_SCHEDA_MANSIONI = 1   # 0-based -> header sulla riga 2
COL_ID_GROM        = 'ID_GrOm'
COL_DESCR_GROM     = 'Descrizione_GrOm'
COL_ID_REPARTO     = 'ID_reparto'
COL_DESCR_REPARTO  = 'Descrizione_reparto'
COL_DESCR_COMPITO  = 'Descrizione_compito'
COL_ID_MISURA      = 'ID_misura'
COL_TI             = 'Ti'
COL_WBV            = 'WBV'
COL_HAV            = 'HAV'

# ===========================================================================
# LAYOUT DEL TEMPLATE misureVIB_template.xlsx (indici 1-based, openpyxl)
# ===========================================================================

RIGA_INIZIO_MISURE_VIB = 7     # prima riga di dati nei fogli HAV e WBV

# --- foglio HAV ------------------------------------------------------------
OUT_HAV = {
    'Addetto': 1, 'foto': 2, 'ID': 3, 'Categoria': 4, 'Marca': 5, 'Modello': 6,
    'Descrizione': 7, 'Brevi periodi': 8, 'Impugnatura': 9, 'Tipo vibrazione': 10,
    'Aw': 11, 'U': 12, 'UL': 13, 'US': 14, 'UA': 15,
    'Tmax Limite': 16, 'Tmax Azione': 17, 'Data': 18,
    'misure': [
        {'Tm': 19, 'X': 20, 'Y': 21, 'Z': 22, 'Awk': 23},
        {'Tm': 24, 'X': 25, 'Y': 26, 'Z': 27, 'Awk': 28},
        {'Tm': 29, 'X': 30, 'Y': 31, 'Z': 32, 'Awk': 33},
    ],
}
# Celle dei parametri richiamate dalle formule originali del foglio
CELLA_CP_HAV     = 'AN1'
CELLA_LIMITE_HAV = 'BM2'
CELLA_AZIONE_HAV = 'BN2'
# Colonna finale dell'area di stampa
COL_STAMPA_HAV = 'AG'

# --- foglio WBV ------------------------------------------------------------
OUT_WBV = {
    'Addetto': 1, 'foto': 2, 'ID': 3, 'Categoria': 4, 'Marca': 5, 'Modello': 6,
    'Descrizione': 7, 'Brevi periodi': 8, 'Impulsive': 9,
    'Aw': 10, 'U': 11, 'UL': 12, 'US': 13, 'UA': 14, 'Asse': 15,
    'Xmed': 16, 'Ymed': 17, 'Zmed': 18,
    'Tmax Limite': 19, 'Tmax Azione': 20, 'Data': 21,
    'misure': [
        {'Tm': 22, 'X': 23, 'Y': 24, 'Z': 25, 'VDVx': 26, 'VDVy': 27, 'VDVz': 28},
        {'Tm': 29, 'X': 30, 'Y': 31, 'Z': 32, 'VDVx': 33, 'VDVy': 34, 'VDVz': 35},
        {'Tm': 36, 'X': 37, 'Y': 38, 'Z': 39, 'VDVx': 40, 'VDVy': 41, 'VDVz': 42},
    ],
    # colonne di servizio (fuori area di stampa): componenti pesate per asse,
    # componente dell'asse dominante di ogni misura, VDV dell'asse dominante
    'pesate': [
        {'X': 61, 'Y': 62, 'Z': 63},
        {'X': 64, 'Y': 65, 'Z': 66},
        {'X': 67, 'Y': 68, 'Z': 69},
    ],
    'Amax': [70, 71, 72],
    'VDV':  [73, 74, 75],
    'MaxVDV': 76, 'FC': 77,
}
CELLA_LIMITE_WBV = 'BI3'
CELLA_AZIONE_WBV = 'BJ3'
COL_STAMPA_WBV = 'AP'

# Valore scritto quando l'informazione non e' disponibile (categoria/marca/modello)
TESTO_DATO_ASSENTE = '/'

# ===========================================================================
# LAYOUT DEL TEMPLATE VR_VIB_template.xlsx (foglio MODELLO, indici 1-based)
# ===========================================================================

# Blocco intestazione: etichetta in colonna C, valore in colonna D
COL_VALORE_INTESTAZIONE_VR = 4
RIGHE_INTESTAZIONE_VR = {          # riga -> chiave del dizionario di intestazione
    2: 'ID_GrOm',
    3: 'Descrizione_GrOm',
    4: 'ID_reparto',
    5: 'Descrizione_reparto',
}

RIGA_INIZIO_DATI_VR = 9            # prima riga delle due tabelle misure
CAPACITA_RIGHE_TEMPLATE_VR = 31    # righe dati presenti nel template (9..39)

# Colonne delle due tabelle
COL_VR_HAV = {'ID': 2,  'Categoria': 3,  'Marca': 4,  'Modello': 5,
              'Aw': 6,  'U': 7,  'Te': 8}
COL_VR_WBV = {'ID': 12, 'Categoria': 13, 'Marca': 14, 'Modello': 15,
              'Aw': 16, 'U': 17, 'Te': 18}

# Colonne di servizio: a^2*Ti e (a+U)^2*Ti per HAV e WBV, e in corrispondenza
# del blocco di valutazione i due valori di A(8)
COL_SERVIZIO_VR = {'HAV': 41, 'HAV_U': 42, 'WBV': 43, 'WBV_U': 44}

# Blocchi sotto la tabella: offset rispetto all'ULTIMA riga di dati
OFFSET_RIGA_TEMPO_TOTALE   = 1     # "Tempo totale di esposizione (min)"
OFFSET_RIGA_TEMPO_RIF      = 2     # "Tempo di riferimento (min)"
OFFSET_RIGA_TITOLO_VALUT   = 4     # "VALUTAZIONE SU BASE GIORNALIERA"
OFFSET_RIGA_A8             = 5     # A(8) = ... ± ...   A(8) MAX =
OFFSET_RIGA_UA8            = 6     # UA(8) = ...        Dy =
OFFSET_RIGA_CLASSE         = 7     # classe di rischio

# Colonne dei blocchi finali (HAV a sinistra, WBV a destra)
COL_TEMPO_TOTALE_HAV = 8
COL_TEMPO_TOTALE_WBV = 18
COL_A8_HAV, COL_UA8_AFFIANCO_HAV, COL_A8MAX_HAV = 4, 6, 8
COL_A8_WBV, COL_UA8_AFFIANCO_WBV, COL_A8MAX_WBV = 14, 16, 18
COL_UA8_HAV, COL_DY_HAV = 4, 8
COL_UA8_WBV = 14
COL_CLASSE_HAV, COL_CLASSE_WBV = 2, 12

# Colonna finale dell'area di stampa delle schede
COL_STAMPA_VR = 'R'

# Etichette del blocco di valutazione (gia' presenti nel template, riscritte
# per sicurezza quando la tabella viene ridimensionata)
ETICHETTE_BLOCCHI_VR = {
    OFFSET_RIGA_TEMPO_TOTALE: {7: 'Tempo totale di esposizione (min) ',
                               15: 'Tempo totale di esposizione (min) '},
    OFFSET_RIGA_TEMPO_RIF:    {7: 'Tempo di riferimento (min)',
                               15: 'Tempo di riferimento (min)'},
    OFFSET_RIGA_TITOLO_VALUT: {2: 'VALUTAZIONE SU BASE GIORNALIERA',
                               12: 'VALUTAZIONE SU BASE GIORNALIERA'},
    OFFSET_RIGA_A8:           {3: 'A(8) = ', 5: '±', 7: 'A(8) MAX =',
                               13: 'A(8) = ', 15: '±', 17: 'A(8) MAX ='},
    OFFSET_RIGA_UA8:          {3: 'UA(8)=', 7: 'Dy =', 13: 'UA(8)='},
}

# ===========================================================================
# CLASSI DI RISCHIO
# ===========================================================================

CLASSE_BASSA = 'Classe di rischio bassa'
CLASSE_MEDIA = 'Classe di rischio media'
CLASSE_ALTA  = 'Classe di rischio alta'

# Colori ripresi dalla formattazione condizionale dei fogli di calcolo originali
COLORE_CLASSE = {
    CLASSE_BASSA: '00FF00',   # verde
    CLASSE_MEDIA: '1535F7',   # blu
    CLASSE_ALTA:  'FF0000',   # rosso
}

# Testi delle colonne di verifica
TESTO_SUPERATO   = 'SUPERATO'
TESTO_RISPETTATO = 'RISPETTATO'
TESTO_SI = 'SI'
TESTO_NO = 'NO'

# Coefficienti della formula di Dy (anni di esposizione, solo HAV):
# Dy = DY_NUMERATORE / A(8)MAX ^ DY_ESPONENTE
DY_NUMERATORE = 31.8
DY_ESPONENTE  = 1.06

# ===========================================================================
# LOG
# ===========================================================================

LOGGER_NAME = 'VRV'
FORMATO_LOG = '%(levelname)-8s %(message)s'


def configura_log(directory_output=None, nome_file=NOME_LOG, livello=logging.INFO):
    """
    Configura il logger del progetto: stampa a video e, se viene passata una
    directory, scrive anche su file.

    INPUT:
        directory_output = <str> o None, cartella in cui salvare il file di log
        nome_file        = <str>, nome del file di log
        livello          = <int>, livello di logging (default logging.INFO)
    OUTPUT:
        <logging.Logger> il logger configurato
    """
    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(livello)
    logger.handlers.clear()
    logger.propagate = False

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(logging.Formatter(FORMATO_LOG))
    logger.addHandler(console)

    if directory_output is not None:
        os.makedirs(directory_output, exist_ok=True)
        file_handler = logging.FileHandler(os.path.join(directory_output, nome_file), mode='w')
        file_handler.setFormatter(logging.Formatter('%(asctime)s ' + FORMATO_LOG))
        logger.addHandler(file_handler)

    return logger


def log():
    """Restituisce il logger del progetto (gia' configurato da configura_log)."""
    return logging.getLogger(LOGGER_NAME)


def titolo(testo):
    """Intestazione di sezione nel log, nello stile di VRR_analisiDati."""
    log().info('')
    log().info('=' * 78)
    log().info(testo)
    log().info('=' * 78)
