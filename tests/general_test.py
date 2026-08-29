"""
general_test.py
Test end-to-end di VRV_analisiDati su dati sintetici.

Vengono generati in una cartella temporanea i file di input (misureHAV.xlsx,
misureWBV.xlsx, datiCostr.xlsx e scheda_gruppi_dpi.xlsx), viene lanciata
l'analisi completa e vengono verificati i valori calcolati e la struttura degli
excel prodotti.

Uso:
    python tests/general_test.py
"""

import math
import os
import shutil
import sys
import tempfile

import openpyxl

CARTELLA_PROGETTO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, CARTELLA_PROGETTO)
sys.path.insert(0, os.path.join(CARTELLA_PROGETTO, 'utility'))

import config
import main as vrv
import parameters as par


TOLLERANZA = 1e-9
esiti = []


# ===========================================================================
# Generazione dei file di input
# ===========================================================================

def crea_misure_HAV(percorso, misure, colonna_iniziale=0, col_task=False):
    """
    misure: liste [foto, ID, categoria, marca, modello, (Tm,X,Y,Z) x 3]

    colonna_iniziale: colonne vuote prima di 'foto' (layout reale NISI, dove
    l'etichetta 'foto' non e' in colonna A).
    col_task: se True, lascia una colonna vuota in piu' tra Modello e i dati,
    come la colonna di descrizione del compito dei layout reali RSPCT/
    Materiale Claudio (non essendo usata dal codice, resta vuota anche qui).
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'HAV'
    col_foto = colonna_iniziale + 1
    col_dati = col_foto + 5 + (1 if col_task else 0)
    for k, testo in enumerate(('MISURA n°1', 'MISURA n°2', 'MISURA n°3')):
        ws.cell(row=1, column=col_dati + k * 4, value=testo)
        for offset, sotto in enumerate(['Sec.', 'X', 'Y', 'Z']):
            ws.cell(row=3, column=col_dati + k * 4 + offset, value=sotto)
    ws.cell(row=3, column=col_foto, value='foto')
    for indice, misura in enumerate(misure):
        anagrafica, dati = misura[:5], misura[5:]
        for offset, valore in enumerate(anagrafica):
            ws.cell(row=5 + indice, column=col_foto + offset, value=valore)
        for offset, valore in enumerate(dati):
            ws.cell(row=5 + indice, column=col_dati + offset, value=valore)
    wb.save(percorso)


def crea_misure_WBV(percorso, misure, colonna_iniziale=0, col_task=False):
    """
    misure: liste [foto, ID, categoria, marca, modello, (Tm,X,Y,Z,VDVx,VDVy,VDVz) x 3]

    colonna_iniziale/col_task: vedi crea_misure_HAV.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'WBV'
    col_foto = colonna_iniziale + 1
    col_dati = col_foto + 5 + (1 if col_task else 0)
    for k, testo in enumerate(('MISURA n°1', 'MISURA n°2', 'MISURA n°3')):
        ws.cell(row=1, column=col_dati + k * 7, value=testo)
        for offset, sotto in enumerate(['Sec.', 'X', 'Y', 'Z', 'X', 'Y', 'Z']):
            ws.cell(row=3, column=col_dati + k * 7 + offset, value=sotto)
    ws.cell(row=3, column=col_foto, value='foto')
    for indice, misura in enumerate(misure):
        anagrafica, dati = misura[:5], misura[5:]
        for offset, valore in enumerate(anagrafica):
            ws.cell(row=4 + indice, column=col_foto + offset, value=valore)
        for offset, valore in enumerate(dati):
            ws.cell(row=4 + indice, column=col_dati + offset, value=valore)
    wb.save(percorso)


def crea_dati_costruttori(percorso, righe):
    """righe: liste [ID, categoria, marca, modello, HAV, WBV, K]"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = config.FOGLIO_DATI_COSTR
    ws['A2'] = 'DATI PROVENIENTI DA BANCHE DATI O DAI COSTRUTTORI'
    for colonna, testo in zip('ABCDEGHIJ', ['ID', 'Categoria', 'Marca', 'Modello',
                                            "Dati da libretto d'uso e manutenzione", 'K',
                                            'Valore di calcolo', 'T max Limite',
                                            'T max Azione']):
        ws[f'{colonna}3'] = testo
    ws['E4'], ws['F4'] = 'HAV', 'WBV'
    for indice, riga in enumerate(righe):
        for colonna, valore in enumerate(riga, start=1):
            ws.cell(row=5 + indice, column=colonna, value=valore)
    wb.save(percorso)


def crea_scheda_gruppi(percorso, righe):
    """righe: liste [ID_GrOm, Descrizione_GrOm, ID_reparto, Descrizione_reparto,
                     Descrizione_compito, ID_misura, Ti, WBV, HAV]"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = config.SCHEDA_MANSIONI
    ws['A1'] = 'Scheda Mansioni'
    intestazioni = [config.COL_ID_GROM, config.COL_DESCR_GROM, config.COL_ID_REPARTO,
                    config.COL_DESCR_REPARTO, config.COL_DESCR_COMPITO,
                    config.COL_ID_MISURA, config.COL_TI, config.COL_WBV, config.COL_HAV]
    for colonna, testo in enumerate(intestazioni, start=1):
        ws.cell(row=2, column=colonna, value=testo)
    for indice, riga in enumerate(righe):
        for colonna, valore in enumerate(riga, start=1):
            ws.cell(row=3 + indice, column=colonna, value=valore)
    wb.save(percorso)


def prepara_cartella(cartella, misure_hav, misure_wbv, dati_costr, scheda):
    """
    Crea la struttura di cartelle e i quattro file di input.

    misure_hav/misure_wbv possono essere None: in questo caso il file
    corrispondente non viene creato affatto, per testare il fallback su
    datiCostr.xlsx quando misureHAV.xlsx/misureWBV.xlsx sono assenti.
    """
    lavoro = os.path.join(cartella, 'Vibrazioni')
    os.makedirs(os.path.join(lavoro, 'misure'), exist_ok=True)
    if misure_hav is not None:
        crea_misure_HAV(os.path.join(lavoro, 'misure', par.NOME_MISURE_HAV), misure_hav)
    if misure_wbv is not None:
        crea_misure_WBV(os.path.join(lavoro, 'misure', par.NOME_MISURE_WBV), misure_wbv)
    crea_dati_costruttori(os.path.join(lavoro, 'misure', par.NOME_DATI_COSTR), dati_costr)
    crea_scheda_gruppi(os.path.join(cartella, par.NOME_SCHEDA_GRUPPI), scheda)
    return lavoro


# ===========================================================================
# Verifiche
# ===========================================================================

def verifica(descrizione, condizione, dettaglio=''):
    esiti.append((descrizione, bool(condizione)))
    stato = 'OK  ' if condizione else 'FAIL'
    print(f"  [{stato}] {descrizione}" + (f"  -> {dettaglio}" if dettaglio and not condizione else ''))


def uguale(atteso, ottenuto, tolleranza=1e-6):
    if atteso is None or ottenuto is None:
        return atteso is ottenuto
    return abs(atteso - ottenuto) < tolleranza


# ===========================================================================
# Test
# ===========================================================================

def test_calcoli_di_riferimento(cartella):
    """
    Misure di riferimento (le stesse dei fogli di calcolo di esempio):
    verifica i valori di Aw, delle incertezze e di A(8).
    """
    print('\nTEST 1 — calcoli di riferimento HAV e WBV')
    misure_hav = [['7817-7818', 'VIBR1', 'Lancia 25 bar', 'ST', '3225',
                   60, 0.17, 0.23, 0.15, 60, 0.12, 0.14, 0.10, 60, 0.12, 0.16, 0.12]]
    misure_wbv = [['7820-7821', 'VIB1', 'Carrello elevatore', 'Toyota', '9FBEK16T',
                   180, 0.15, 0.17, 0.14, 3.77, 4.39, 2.55,
                   180, 0.23, 0.14, 0.14, 5.83, 3.46, 2.49,
                   180, 0.27, 0.21, 0.13, 7.00, 5.47, 2.45]]
    scheda = [[1, 'Addetto', '', '', 'Sanificazione', 'W1', 60, '', 'VIBR1'],
              [1, 'Addetto', '', '', 'Movimentazione', 'W2', 60, 'VIB1', '']]

    lavoro = prepara_cartella(cartella, misure_hav, misure_wbv, [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    # --- HAV: Aw(sum),Tk = sqrt(X^2+Y^2+Z^2), Aw(sum),Tp = media ---------
    awk = [math.sqrt(0.17**2 + 0.23**2 + 0.15**2),
           math.sqrt(0.12**2 + 0.14**2 + 0.10**2),
           math.sqrt(0.12**2 + 0.16**2 + 0.12**2)]
    aw_atteso = sum(awk) / 3
    ua_atteso = math.sqrt(sum((v - aw_atteso) ** 2 for v in awk)) / 6
    ul_atteso = aw_atteso * par.C_P_HAV
    us_atteso = aw_atteso * par.C_S
    u_atteso = math.sqrt(ul_atteso**2 + us_atteso**2 + ua_atteso**2)

    misura = a.df_HAV.iloc[0]
    verifica('HAV Aw(sum),Tp', uguale(aw_atteso, misura['Aw']), f"{aw_atteso} != {misura['Aw']}")
    verifica('HAV UL', uguale(ul_atteso, misura['UL']))
    verifica('HAV US', uguale(us_atteso, misura['US']))
    verifica('HAV UA (radice divisa per 6)', uguale(ua_atteso, misura['UA']))
    verifica('HAV U combinata', uguale(u_atteso, misura['U']))
    verifica('HAV Tmax Limite = 480 (Aw < 5)', uguale(480.0, misura['Tmax Limite']))
    verifica('HAV brevi periodi RISPETTATO', misura['Brevi periodi'] == config.TESTO_RISPETTATO)

    # --- WBV: Aw(max),Tp = max(1.4*Xmed, 1.4*Ymed, Zmed) ----------------
    xmed, ymed, zmed = (0.15 + 0.23 + 0.27) / 3, (0.17 + 0.14 + 0.21) / 3, (0.14 + 0.14 + 0.13) / 3
    aw_wbv = max(1.4 * xmed, 1.4 * ymed, zmed)
    amax = [1.4 * 0.15, 1.4 * 0.23, 1.4 * 0.27]
    ua_wbv = math.sqrt(sum((v - aw_wbv) ** 2 for v in amax) / 6)
    u_wbv = math.sqrt((aw_wbv * par.C_P_WBV)**2 + (aw_wbv * par.C_S)**2 + ua_wbv**2)

    misura = a.df_WBV.iloc[0]
    verifica('WBV medie assiali', uguale(xmed, misura['Xmed']) and uguale(zmed, misura['Zmed']))
    verifica('WBV Aw(max),Tp', uguale(aw_wbv, misura['Aw']))
    verifica('WBV asse maggiormente sollecitato = X', misura['Asse'] == 'X')
    verifica('WBV UA (divisione per 6 sotto radice)', uguale(ua_wbv, misura['UA']))
    verifica('WBV U combinata', uguale(u_wbv, misura['U']))
    verifica('WBV MaxVDV = 7', uguale(7.0, misura['MaxVDV']))
    verifica('WBV FC = MaxVDV/Aw', uguale(7.0 / aw_wbv, misura['FC']))
    verifica('WBV caratteristiche impulsive SI', misura['Impulsive'] == config.TESTO_SI)

    # --- A(8) del gruppo omogeneo ---------------------------------------
    a8_hav = math.sqrt(aw_atteso**2 * 60 / par.T0)
    a8max_hav = math.sqrt((aw_atteso + u_atteso)**2 * 60 / par.T0)
    scheda_1 = a.schede[0]
    verifica('A(8) HAV', uguale(a8_hav, scheda_1['HAV']['A8']))
    verifica('UA(8) HAV = A(8)_U - A(8)', uguale(a8max_hav - a8_hav, scheda_1['HAV']['UA8']))
    verifica('A(8)MAX HAV = A(8) + UA(8)', uguale(a8max_hav, scheda_1['HAV']['A8max']))
    verifica('Classe di rischio bassa HAV', scheda_1['HAV']['Classe'] == config.CLASSE_BASSA)

    a8_wbv = math.sqrt(aw_wbv**2 * 60 / par.T0)
    verifica('A(8) WBV', uguale(a8_wbv, scheda_1['WBV']['A8']))

    # --- le misure sono state assegnate al lato corretto -----------------
    verifica('misura HAV dichiarata in colonna HAV',
             [r['ID'] for r in scheda_1['HAV']['righe']] == ['VIBR1'])
    verifica('misura WBV dichiarata in colonna WBV',
             [r['ID'] for r in scheda_1['WBV']['righe']] == ['VIB1'])


def test_colonne_invertite(cartella):
    """ID dichiarato nella colonna sbagliata: deve essere ricondotto al tipo corretto."""
    print('\nTEST 2 — ID dichiarato nella colonna sbagliata')
    misure_hav = [['1', 'H1', 'Trapano', 'Bosch', 'X1', 60, 2.0, 2.0, 2.0,
                   60, 2.0, 2.0, 2.0, 60, 2.0, 2.0, 2.0]]
    misure_wbv = [['2', 'W1', 'Carrello', 'Still', 'Y1',
                   180, 0.5, 0.5, 0.5, 1, 1, 1, 180, 0.5, 0.5, 0.5, 1, 1, 1,
                   180, 0.5, 0.5, 0.5, 1, 1, 1]]
    # H1 (misura HAV) messo nella colonna WBV e viceversa
    scheda = [[3, 'Operatore', '', '', 'Compito A', 'M1', 480, 'H1', ''],
              [3, 'Operatore', '', '', 'Compito B', 'M2', 480, '', 'W1']]

    lavoro = prepara_cartella(cartella, misure_hav, misure_wbv, [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)
    scheda_3 = a.schede[0]

    verifica('H1 ricondotta al lato HAV', [r['ID'] for r in scheda_3['HAV']['righe']] == ['H1'])
    verifica('W1 ricondotta al lato WBV', [r['ID'] for r in scheda_3['WBV']['righe']] == ['W1'])
    # Aw HAV = sqrt(3*4) = 3.4641 su 480 min -> A(8) = 3.46: supera il valore
    # d'azione (2.5) ma non il valore limite (5)
    verifica('classe di rischio media HAV', scheda_3['HAV']['Classe'] == config.CLASSE_MEDIA,
             scheda_3['HAV']['Classe'])
    verifica('Tmax Azione < 480 quando Aw supera il valore di azione',
             a.df_HAV.iloc[0]['Tmax Azione'] < 480)


def test_fallback_costruttori_e_misure_mancanti(cartella):
    """Fallback su datiCostr.xlsx e messaggio di errore per le misure assenti."""
    print('\nTEST 3 — fallback su datiCostr e misure mancanti')
    misure_hav = []
    misure_wbv = []
    dati_costr = [['HAV1', 'Trapano elettrico', 'Milwaukee', 'KS119', 2.5, None, 1.0],
                  ['WBV3', 'Escavatore', 'CAT', 'M315', None, 0.8, None]]
    scheda = [[4, 'Manutentore', 'R1', 'Officina', 'Foratura', 'M1', 120, '', 'HAV1'],
              [4, 'Manutentore', 'R1', 'Officina', 'Scavo', 'M2', 240, 'WBV3', ''],
              [4, 'Manutentore', 'R1', 'Officina', 'Ignoto', 'M3', 60, '', 'HAV99']]

    lavoro = prepara_cartella(cartella, misure_hav, misure_wbv, dati_costr, scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)
    scheda_4 = a.schede[0]

    # Valore di calcolo HAV1 = HAV + K = 2.5 + 1.0 = 3.5, incertezza U = K
    riga_hav = scheda_4['HAV']['righe'][0]
    verifica('valore di calcolo = HAV + K', uguale(3.5, riga_hav['Aw']))
    verifica("incertezza HAV = K dichiarato in datiCostr", uguale(1.0, riga_hav['U']))
    verifica('categoria presa da datiCostr', riga_hav['Categoria'] == 'Trapano elettrico')
    verifica('valore di calcolo WBV senza K', uguale(0.8, scheda_4['WBV']['righe'][0]['Aw']))
    verifica('incertezza nulla per i dati WBV da banche dati (K e\' solo per HAV)',
             uguale(0.0, scheda_4['WBV']['righe'][0]['U']))

    a8_atteso = math.sqrt(3.5**2 * 120 / par.T0)
    verifica('A(8) HAV con dati da banche dati', uguale(a8_atteso, scheda_4['HAV']['A8']))
    verifica('misura mancante segnalata', 'HAV99' in scheda_4['HAV']['non_trovate'])
    verifica('messaggio di errore presente',
             scheda_4['HAV']['Errore'] is not None and 'HAV99' in scheda_4['HAV']['Errore'],
             str(scheda_4['HAV']['Errore']))


def test_scheda_con_molte_misure(cartella):
    """Piu' misure della capacita' del template: la scheda deve allungarsi."""
    print('\nTEST 4 — scheda con piu' " misure della capacita' del template")
    n_misure = 40
    misure_hav = [[f'foto{i}', f'H{i}', f'Attrezzo {i}', 'Marca', f'Mod{i}',
                   60, 0.2, 0.2, 0.2, 60, 0.2, 0.2, 0.2, 60, 0.2, 0.2, 0.2]
                  for i in range(1, n_misure + 1)]
    scheda = [[5, 'Addetto multiattrezzo', '', '', f'Compito {i}', f'M{i}', 5, '', f'H{i}']
              for i in range(1, n_misure + 1)]

    lavoro = prepara_cartella(cartella, misure_hav, [], [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    verifica('tutte le misure nella scheda', len(a.schede[0]['HAV']['righe']) == n_misure)

    percorso = os.path.join(lavoro, par.risultati_directory.lstrip('/'), config.NOME_VR_VIB)
    ws = openpyxl.load_workbook(percorso)['Scheda 5']
    prima = config.RIGA_INIZIO_DATI_VR
    ultima = prima + n_misure - 1
    riga_classe = ultima + config.OFFSET_RIGA_CLASSE

    verifica('ultima riga dati popolata',
             ws.cell(row=ultima, column=config.COL_VR_HAV['ID']).value == f'H{n_misure}')
    verifica('nessun dato oltre la tabella',
             ws.cell(row=ultima + 1, column=config.COL_VR_HAV['ID']).value is None)
    verifica('etichetta VALUTAZIONE traslata',
             ws.cell(row=ultima + config.OFFSET_RIGA_TITOLO_VALUT,
                     column=config.COL_CLASSE_HAV).value == 'VALUTAZIONE SU BASE GIORNALIERA')
    verifica('classe di rischio nella riga corretta',
             str(ws.cell(row=riga_classe, column=config.COL_CLASSE_HAV).value or '')
             .startswith('Classe di rischio'))
    verifica('area di stampa adattata al contenuto',
             ws.print_area == f"'Scheda 5'!$B$1:${config.COL_STAMPA_VR}${riga_classe}",
             str(ws.print_area))
    verifica('celle unite dei blocchi finali traslate',
             any(str(intervallo) == f'B{riga_classe}:H{riga_classe}'
                 for intervallo in ws.merged_cells.ranges))
    verifica('nessuna riga nascosta nella tabella',
             not any(ws.row_dimensions[r].hidden for r in range(prima, riga_classe + 1)))

    ws_misure = openpyxl.load_workbook(
        os.path.join(lavoro, par.risultati_directory.lstrip('/'),
                     config.NOME_MISURE_VIB))[config.FOGLIO_HAV]
    ultima_misura = config.RIGA_INIZIO_MISURE_VIB + n_misure - 1
    verifica('foglio HAV: area di stampa adattata',
             ws_misure.print_area == f"'HAV'!$B$1:${config.COL_STAMPA_HAV}${ultima_misura}",
             str(ws_misure.print_area))
    verifica('foglio HAV: ultima misura scritta',
             ws_misure.cell(row=ultima_misura,
                            column=config.OUT_HAV['ID']).value == f'H{n_misure}')


def test_gruppo_senza_vibrazioni(cartella):
    """I gruppi omogenei senza misure di vibrazione non generano schede."""
    print('\nTEST 5 — gruppi senza esposizione a vibrazioni')
    misure_hav = [['1', 'H1', 'Trapano', 'Bosch', 'X1', 60, 0.5, 0.5, 0.5,
                   60, 0.5, 0.5, 0.5, 60, 0.5, 0.5, 0.5]]
    scheda = [[6, 'Esposto', '', '', 'Foratura', 'M1', 60, '', 'H1'],
              [7, 'Non esposto', '', '', 'Ufficio', 'M2', 480, '', '']]

    lavoro = prepara_cartella(cartella, misure_hav, [], [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    verifica('una sola scheda creata', len(a.schede) == 1)
    verifica('scheda del gruppo esposto', a.schede[0]['ID_GrOm'] == '6')

    fogli = openpyxl.load_workbook(
        os.path.join(lavoro, par.risultati_directory.lstrip('/'),
                     config.NOME_VR_VIB)).sheetnames
    verifica('foglio unico "Scheda 6"', fogli == ['Scheda 6'], str(fogli))
    verifica('lato WBV vuoto', a.schede[0]['WBV']['A8'] is None)


def test_file_misure_assenti(cartella):
    """misureHAV.xlsx/misureWBV.xlsx assenti: fallback su datiCostr.xlsx, nessun crash."""
    print('\nTEST 6 — misureHAV.xlsx/misureWBV.xlsx assenti, fallback su datiCostr')
    dati_costr = [['HAV1', 'Trapano elettrico', 'Milwaukee', 'KS119', 2.5, None, 1.0]]
    scheda = [[8, 'Manutentore', '', '', 'Foratura', 'M1', 120, '', 'HAV1']]

    lavoro = prepara_cartella(cartella, None, None, dati_costr, scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    verifica('nessun crash con misureHAV.xlsx/misureWBV.xlsx assenti', a is not None)
    riga_hav = a.schede[0]['HAV']['righe'][0]
    verifica('valore di calcolo da datiCostr con file misure assente',
             uguale(3.5, riga_hav['Aw']))
    verifica('fonte costruttori', riga_hav['Fonte'] == 'costruttori')


def test_id_non_risolvibile_senza_file_misure(cartella):
    """File di misura assenti e ID non presente nemmeno in datiCostr: errore segnalato, non crash."""
    print('\nTEST 7 — ID non risolvibile con file di misura assenti')
    scheda = [[9, 'Manutentore', '', '', 'Foratura', 'M1', 120, '', 'SCONOSCIUTO']]

    lavoro = prepara_cartella(cartella, None, None, [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    verifica('nessun crash con ID non risolvibile', a is not None)
    scheda_9 = a.schede[0]
    verifica('ID segnalato come non trovato', 'SCONOSCIUTO' in scheda_9['HAV']['non_trovate'])
    verifica('errore segnalato per ID non trovato',
             scheda_9['HAV']['Errore'] is not None and 'SCONOSCIUTO' in scheda_9['HAV']['Errore'],
             str(scheda_9['HAV']['Errore']))


def test_nessun_id_hav_wbv(cartella):
    """Nessun ID nelle colonne HAV/WBV di scheda_gruppi_dpi.xlsx: l'analisi si interrompe."""
    print('\nTEST 8 — nessun ID in HAV o WBV')
    scheda = [[10, 'Ufficio', '', '', 'Impiegato', 'M1', 480, '', '']]

    lavoro = prepara_cartella(cartella, None, None, [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    verifica('analisi interrotta (nessun risultato)', a is None)


def test_layout_colonne_variabili(cartella):
    """
    Le colonne di misureHAV.xlsx/misureWBV.xlsx si individuano dall'intestazione
    ('foto' e 'Sec.'), non da indici fissi: stessi dati con 5 colonne di
    anagrafica (layout Allcoop/Tuttoverde), 6 colonne con una colonna
    aggiuntiva di descrizione del compito (layout RSPCT/Materiale Claudio) o
    una colonna vuota iniziale (layout NISI) devono dare lo stesso risultato.
    """
    print('\nTEST 9 — layout di colonne diversi nei file di misura reali')
    misura_wbv = ['453-454', 'VIB1', 'Carrello elevatore elettrico a forche', 'OM', 'XE 25',
                  180, 0.28, 0.22, 0.46, 7.08, 5.65, 8.4,
                  180, 0.24, 0.26, 0.68, 6.22, 6.56, 12.47,
                  180, 0.19, 0.28, 0.69, 4.83, 7.12, 12.54]
    scheda = [[11, 'Operatore', '', '', 'Compito', 'M1', 60, 'VIB1', '']]
    crea_scheda_gruppi(os.path.join(cartella, par.NOME_SCHEDA_GRUPPI), scheda)

    varianti = [
        ('5col', dict(colonna_iniziale=0, col_task=False)),
        ('6col_task', dict(colonna_iniziale=0, col_task=True)),
        ('col_iniziale_vuota', dict(colonna_iniziale=1, col_task=False)),
    ]
    aw_atteso = None
    for nome, parametri in varianti:
        lavoro = os.path.join(cartella, nome, 'Vibrazioni')
        os.makedirs(os.path.join(lavoro, 'misure'), exist_ok=True)
        crea_misure_WBV(os.path.join(lavoro, 'misure', par.NOME_MISURE_WBV), [misura_wbv],
                        **parametri)
        crea_dati_costruttori(os.path.join(lavoro, 'misure', par.NOME_DATI_COSTR), [])
        crea_scheda_gruppi(os.path.join(cartella, nome, par.NOME_SCHEDA_GRUPPI), scheda)

        a = vrv.main(lavoro, esporta_pdf_finale=False)
        misura = a.df_WBV.iloc[0]
        if aw_atteso is None:
            aw_atteso = misura['Aw']
        verifica(f"{nome}: Aw(max),Tp coerente tra i layout",
                 uguale(aw_atteso, misura['Aw']), f"{aw_atteso} != {misura['Aw']}")
        verifica(f"{nome}: asse dominante Z", misura['Asse'] == 'Z')
        verifica(f"{nome}: Tm1 letto correttamente (180, non testo/dato disallineato)",
                 uguale(180.0, misura['Tm1']))

    verifica('Aw(max),Tp coerente col valore di riferimento (~0.61 m/s2)',
             uguale(0.61, aw_atteso, tolleranza=0.01), str(aw_atteso))


def test_incertezza_K_datiCostr(cartella):
    """L'incertezza di una misura HAV da datiCostr.xlsx e' il valore K dichiarato."""
    print('\nTEST 10 — incertezza K per le misure HAV da datiCostr')
    dati_costr = [['HAV1', 'Smerigliatrice angolare', 'HITACHI', 'G12SR2', 2.5, None, 1.5]]
    scheda = [[12, 'Manutentore', '', '', 'Smerigliatura', 'M1', 60, '', 'HAV1']]

    lavoro = prepara_cartella(cartella, None, None, dati_costr, scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    riga_hav = a.schede[0]['HAV']['righe'][0]
    verifica("U della misura da datiCostr = K dichiarato", uguale(1.5, riga_hav['U']))
    verifica("UA(8) > 0 grazie all'incertezza K", a.schede[0]['HAV']['UA8'] > 0,
             str(a.schede[0]['HAV']['UA8']))


def test_categoria_da_file_misure(cartella):
    """
    La colonna subito dopo l'ID nei file di misura e' la Categoria
    dell'attrezzatura (es. "Carrello elevatore elettrico a forche"), non una
    descrizione del compito: non deve finire nella colonna 'Descrizione'
    ne' restare '/' quando datiCostr.xlsx non ha quell'ID.
    """
    print('\nTEST 11 — Categoria letta dai file di misura')
    misura_wbv = ['453-454', 'VIB1', 'Carrello elevatore elettrico a forche', 'OM', 'XE 25',
                  180, 0.28, 0.22, 0.46, 7.08, 5.65, 8.4,
                  180, 0.24, 0.26, 0.68, 6.22, 6.56, 12.47,
                  180, 0.19, 0.28, 0.69, 4.83, 7.12, 12.54]
    scheda = [[13, 'Operatore', '', '', 'Compito', 'M1', 60, 'VIB1', '']]

    lavoro = prepara_cartella(cartella, None, [misura_wbv], [], scheda)
    a = vrv.main(lavoro, esporta_pdf_finale=False)

    misura = a.df_WBV.iloc[0]
    verifica("Categoria letta dal file di misura (non '/')",
             misura['Categoria'] == 'Carrello elevatore elettrico a forche', misura['Categoria'])
    verifica('Descrizione vuota (nessuna colonna affidabile per il compito)',
             misura['Descrizione'] == '', repr(misura['Descrizione']))

    riga_wbv = a.schede[0]['WBV']['righe'][0]
    verifica('Categoria riportata nella scheda del gruppo omogeneo',
             riga_wbv['Categoria'] == 'Carrello elevatore elettrico a forche')


# ===========================================================================
# Esecuzione
# ===========================================================================

def main():
    prove = [test_calcoli_di_riferimento, test_colonne_invertite,
             test_fallback_costruttori_e_misure_mancanti, test_scheda_con_molte_misure,
             test_gruppo_senza_vibrazioni, test_file_misure_assenti,
             test_id_non_risolvibile_senza_file_misure, test_nessun_id_hav_wbv,
             test_layout_colonne_variabili, test_incertezza_K_datiCostr,
             test_categoria_da_file_misure]

    for prova in prove:
        cartella = tempfile.mkdtemp(prefix='VRV_test_')
        try:
            prova(cartella)
        finally:
            shutil.rmtree(cartella, ignore_errors=True)

    falliti = [descrizione for descrizione, esito in esiti if not esito]
    print('\n' + '=' * 78)
    print(f"Verifiche eseguite: {len(esiti)} | superate: {len(esiti) - len(falliti)} | "
          f"fallite: {len(falliti)}")
    if falliti:
        for descrizione in falliti:
            print(f"  FAIL: {descrizione}")
        sys.exit(1)
    print('Tutti i test superati.')


if __name__ == '__main__':
    main()
