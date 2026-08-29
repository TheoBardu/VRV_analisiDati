"""
parameters.py
File di configurazione utente di VRV_analisiDati.
E' l'unico file che va modificato per lanciare un'analisi su una nuova azienda.
"""

# ===========================================================================
# DIRECTORY
# ===========================================================================
# La main directory e' la cartella di lavoro principale (la cartella
# "Vibrazioni" dell'azienda). Il file scheda_gruppi_dpi.xlsx si trova UNA
# CARTELLA SOPRA la main_directory.
main_directory      = '/Users/theo/Desktop/P.IVA/Aziende/Ermes/Lavori/PROVA/Vibrazioni'
misure_directory    = '/misure'      # dentro main_directory
risultati_directory = '/output'      # dentro main_directory
allegati_directory  = '/output/allegati'   # dentro main_directory, PDF di allegato

# ===========================================================================
# NOMI DEI FILE DI INPUT
# ===========================================================================
NOME_MISURE_HAV    = 'misureHAV.xlsx'          # in <main_directory>/misure
NOME_MISURE_WBV    = 'misureWBV.xlsx'          # in <main_directory>/misure
NOME_DATI_COSTR    = 'datiCostr.xlsx'          # in <main_directory>/misure
NOME_SCHEDA_GRUPPI = 'scheda_gruppi_dpi.xlsx'  # fuori da <main_directory>

# ===========================================================================
# COSTANTI DI CALCOLO
# ===========================================================================
T0 = 480.0                # minuti di riferimento della giornata lavorativa (8 h)

# --- Incertezze ------------------------------------------------------------
C_P_HAV = 0.10            # incertezza di posizionamento dello strumento, HAV
C_P_WBV = 0.05            # incertezza di posizionamento dello strumento, WBV
C_S     = 0.01            # incertezza strumentale: US = C_S * Aw

# --- Vibrazioni al corpo intero (WBV) --------------------------------------
FATTORE_XY_WBV = 1.4      # fattore di pesatura degli assi X e Y

# --- Valori di azione e valori limite (D.Lgs 81/08, Allegato XXXV) ---------
MAX_LIMIT_HAV  = 5.0      # m/s^2, valore limite di esposizione HAV
MAX_ACTION_HAV = 2.5      # m/s^2, valore d'azione HAV
MAX_LIMIT_WBV  = 1.0      # m/s^2, valore limite di esposizione WBV
MAX_ACTION_WBV = 0.5      # m/s^2, valore d'azione WBV

# --- Verifiche su brevi periodi -------------------------------------------
LIMITE_BREVI_HAV = 20.0   # m/s^2
LIMITE_BREVI_WBV = 1.5    # m/s^2

# --- Caratteristiche impulsive (WBV) --------------------------------------
SOGLIA_FC_IMPULSIVO = 9.0  # VDVmax / Aw(max),Tp >= soglia -> vibrazione impulsiva

# --- Soglie delle classi di rischio, valutate su A(8)MAX ------------------
# bassa: A(8)MAX < soglia_media | media: soglia_media <= A(8)MAX < soglia_alta
# alta:  A(8)MAX >= soglia_alta
SOGLIA_MEDIA_HAV = 2.5
SOGLIA_ALTA_HAV  = 5.0
SOGLIA_MEDIA_WBV = 0.5
SOGLIA_ALTA_WBV  = 1.0

# ===========================================================================
# OPZIONI DI OUTPUT
# ===========================================================================
DECIMALI    = 2           # cifre decimali dei valori scritti negli excel
DECIMALI_INCERTEZZE = 3   # cifre decimali delle sole colonne di incertezza
                          # (UL, US, UA, U, UA(8)): con 2 cifre le incertezze
                          # piu' piccole verrebbero arrotondate a zero
ESPORTA_PDF = True        # export PDF degli allegati (richiede LibreOffice)
