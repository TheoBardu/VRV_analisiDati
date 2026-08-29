"""
excel_vib.py
Scrittura degli excel di output della valutazione del rischio vibrazioni.

I due file vengono generati a partire dai template contenuti nella cartella
templates/ (copie ripulite dei fogli di calcolo usati finora a mano), cosi' da
mantenere identiche intestazioni, celle unite, font, bordi e impaginazione.
Il codice scrive i VALORI gia' calcolati (non le formule) e adatta la
geometria dei fogli e l'area di stampa al numero effettivo di righe.

    misureVIB.xlsx -> fogli HAV e WBV con l'elaborazione delle misure
    VR_VIB.xlsx    -> un foglio "Scheda N" per ogni gruppo omogeneo esposto
"""

import math
import os
import shutil
from copy import copy

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

import config
from config import log


# ===========================================================================
# Funzioni di supporto
# ===========================================================================

def _scrivi(ws, riga, colonna, valore, decimali=None):
    """
    Scrive un valore in una cella lasciandone intatto lo stile.
    I float vengono arrotondati a `decimali` cifre; i None lasciano la cella vuota.
    """
    cella = ws.cell(row=riga, column=colonna)
    if valore is None or valore == '' or (isinstance(valore, float) and math.isnan(valore)):
        cella.value = None
    elif isinstance(valore, float) and decimali is not None:
        cella.value = round(valore, decimali)
    else:
        cella.value = valore
    return cella


def _copia_stile_riga(ws, riga_modello, riga_destinazione, prima_colonna=1, ultima_colonna=None):
    """Copia lo stile di una riga su un'altra (openpyxl non lo fa da solo)."""
    if riga_modello == riga_destinazione:
        return
    ultima_colonna = ultima_colonna or ws.max_column
    for colonna in range(prima_colonna, ultima_colonna + 1):
        modello = ws.cell(row=riga_modello, column=colonna)
        destinazione = ws.cell(row=riga_destinazione, column=colonna)
        destinazione._style = copy(modello._style)


def _pulisci_righe(ws, prima_riga, ultima_riga):
    """Svuota il contenuto delle righe indicate mantenendo lo stile."""
    if ultima_riga < prima_riga:
        return
    for riga in ws.iter_rows(min_row=prima_riga, max_row=ultima_riga):
        for cella in riga:
            cella.value = None


def _allarga_colonna(ws, colonna, testi, padding=1.5):
    """
    Allarga una colonna quanto basta a contenere i testi indicati.
    Le colonne non vengono mai ristrette: le larghezze del template restano il
    minimo garantito.
    """
    if not testi:
        return
    larghezza_richiesta = max(len(str(testo)) for testo in testi) + padding
    lettera = get_column_letter(colonna)
    attuale = ws.column_dimensions[lettera].width
    if attuale is None or attuale < larghezza_richiesta:
        ws.column_dimensions[lettera].width = larghezza_richiesta


def _colora(ws, riga, prima_colonna, ultima_colonna, colore):
    """Riempimento pieno di un intervallo di celle (usato per la classe di rischio)."""
    riempimento = PatternFill(start_color=colore, end_color=colore, fill_type='solid')
    for colonna in range(prima_colonna, ultima_colonna + 1):
        ws.cell(row=riga, column=colonna).fill = riempimento


def _imposta_stampa(ws, area, orientamento='landscape', margini=None):
    """Area di stampa e impaginazione A4 adattata alla larghezza della pagina."""
    ws.print_area = area
    ws.page_setup.orientation = orientamento
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    # senza pageSetUpPr openpyxl ignora fitToWidth/fitToHeight
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(
        fitToPage=True)
    if margini is not None:
        ws.page_margins.left = ws.page_margins.right = margini
        ws.page_margins.top = ws.page_margins.bottom = margini
    log().info(f"   foglio '{ws.title}': area di stampa {area}")


# ===========================================================================
# CLASSE excel_file
# ===========================================================================

class excel_file:
    """Generazione dei due file excel di output a partire dai template."""

    # ===================================================================
    # misureVIB.xlsx
    # ===================================================================

    @staticmethod
    def scrivi_misure_VIB(df_HAV, df_WBV, template, output, par):
        """
        Crea misureVIB.xlsx: foglio HAV e foglio WBV con i dati grezzi delle tre
        misure e tutti i valori calcolati nello Step 1.

        INPUT:
            df_HAV   = <pd.DataFrame>, misure HAV elaborate
            df_WBV   = <pd.DataFrame>, misure WBV elaborate
            template = <str>, percorso di templates/misureVIB_template.xlsx
            output   = <str>, percorso del file da creare
            par      = <module>, modulo parameters
        OUTPUT:
            <str> percorso del file creato
        """
        config.titolo('STEP 3a — Scrittura di ' + os.path.basename(output))

        if not os.path.exists(template):
            raise FileNotFoundError(f"Template non trovato: '{template}'")
        os.makedirs(os.path.dirname(output), exist_ok=True)
        shutil.copyfile(template, output)

        wb = openpyxl.load_workbook(output)
        excel_file._scrivi_foglio_HAV(wb[config.FOGLIO_HAV], df_HAV, par)
        excel_file._scrivi_foglio_WBV(wb[config.FOGLIO_WBV], df_WBV, par)
        wb.save(output)

        log().info(f"File creato: {output}")
        return output

    # -------------------------------------------------------------------
    @staticmethod
    def _prepara_foglio_misure(ws, n_righe):
        """
        Prepara un foglio misure: svuota le righe residue del template, replica
        lo stile della prima riga di dati su tutte le righe necessarie, rende
        visibili le righe usate (nel foglio di calcolo originale alcune righe
        vuote erano nascoste) e lascia l'altezza in automatico, cosi' le
        descrizioni lunghe vanno a capo senza essere tagliate.
        """
        prima = config.RIGA_INIZIO_MISURE_VIB
        ultima = prima + max(n_righe, 1) - 1
        _pulisci_righe(ws, prima, ws.max_row)
        for riga in range(prima, ultima + 1):
            _copia_stile_riga(ws, prima, riga)
            dimensione = ws.row_dimensions[riga]
            dimensione.height = None
            dimensione.hidden = False
        return ultima

    # -------------------------------------------------------------------
    @staticmethod
    def _scrivi_foglio_HAV(ws, df, par):
        """Riempie il foglio HAV di misureVIB.xlsx."""
        colonne = config.OUT_HAV
        decimali = par.DECIMALI
        decimali_u = getattr(par, 'DECIMALI_INCERTEZZE', par.DECIMALI)
        ultima = excel_file._prepara_foglio_misure(ws, len(df))

        # Celle dei parametri richiamate nelle note del foglio originale
        ws[config.CELLA_CP_HAV] = par.C_P_HAV
        ws[config.CELLA_LIMITE_HAV] = par.MAX_LIMIT_HAV
        ws[config.CELLA_AZIONE_HAV] = par.MAX_ACTION_HAV

        for indice, (_, misura) in enumerate(df.iterrows()):
            riga = config.RIGA_INIZIO_MISURE_VIB + indice
            _scrivi(ws, riga, colonne['foto'], misura['foto'])
            _scrivi(ws, riga, colonne['ID'], misura['ID'])
            _scrivi(ws, riga, colonne['Categoria'], misura['Categoria'])
            _scrivi(ws, riga, colonne['Marca'], misura['Marca'])
            _scrivi(ws, riga, colonne['Modello'], misura['Modello'])
            _scrivi(ws, riga, colonne['Descrizione'], misura['Descrizione'])
            _scrivi(ws, riga, colonne['Brevi periodi'], misura['Brevi periodi'])
            _scrivi(ws, riga, colonne['Aw'], misura['Aw'], decimali)
            for nome in ('U', 'UL', 'US', 'UA'):
                _scrivi(ws, riga, colonne[nome], misura[nome], decimali_u)
            for nome in ('Tmax Limite', 'Tmax Azione'):
                _scrivi(ws, riga, colonne[nome], misura[nome], decimali)
            for k, colonne_misura in enumerate(colonne['misure'], start=1):
                _scrivi(ws, riga, colonne_misura['Tm'], misura[f'Tm{k}'], decimali)
                for asse in ('X', 'Y', 'Z'):
                    _scrivi(ws, riga, colonne_misura[asse], misura[f'{asse}{k}'], decimali)
                _scrivi(ws, riga, colonne_misura['Awk'], misura[f'Awk{k}'], decimali)

        _allarga_colonna(ws, colonne['ID'], df['ID'].tolist() if len(df) else [])
        _imposta_stampa(ws, f"B1:{config.COL_STAMPA_HAV}{ultima}")
        log().info(f"   foglio HAV: {len(df)} misure scritte "
                   f"(righe {config.RIGA_INIZIO_MISURE_VIB}-{ultima})")

    # -------------------------------------------------------------------
    @staticmethod
    def _scrivi_foglio_WBV(ws, df, par):
        """Riempie il foglio WBV di misureVIB.xlsx, colonne di servizio comprese."""
        colonne = config.OUT_WBV
        decimali = par.DECIMALI
        decimali_u = getattr(par, 'DECIMALI_INCERTEZZE', par.DECIMALI)
        ultima = excel_file._prepara_foglio_misure(ws, len(df))

        ws[config.CELLA_LIMITE_WBV] = par.MAX_LIMIT_WBV
        ws[config.CELLA_AZIONE_WBV] = par.MAX_ACTION_WBV

        for indice, (_, misura) in enumerate(df.iterrows()):
            riga = config.RIGA_INIZIO_MISURE_VIB + indice
            _scrivi(ws, riga, colonne['foto'], misura['foto'])
            _scrivi(ws, riga, colonne['ID'], misura['ID'])
            _scrivi(ws, riga, colonne['Categoria'], misura['Categoria'])
            _scrivi(ws, riga, colonne['Marca'], misura['Marca'])
            _scrivi(ws, riga, colonne['Modello'], misura['Modello'])
            _scrivi(ws, riga, colonne['Descrizione'], misura['Descrizione'])
            _scrivi(ws, riga, colonne['Brevi periodi'], misura['Brevi periodi'])
            _scrivi(ws, riga, colonne['Impulsive'], misura['Impulsive'])
            _scrivi(ws, riga, colonne['Asse'], misura['Asse'])
            for nome in ('U', 'UL', 'US', 'UA'):
                _scrivi(ws, riga, colonne[nome], misura[nome], decimali_u)
            for nome in ('Aw', 'Xmed', 'Ymed', 'Zmed', 'Tmax Limite', 'Tmax Azione'):
                _scrivi(ws, riga, colonne[nome], misura[nome], decimali)

            for k, colonne_misura in enumerate(colonne['misure'], start=1):
                _scrivi(ws, riga, colonne_misura['Tm'], misura[f'Tm{k}'], decimali)
                for asse in ('X', 'Y', 'Z'):
                    _scrivi(ws, riga, colonne_misura[asse], misura[f'{asse}{k}'], decimali)
                for nome in ('VDVx', 'VDVy', 'VDVz'):
                    _scrivi(ws, riga, colonne_misura[nome], misura[f'{nome}{k}'], decimali)

            # colonne di servizio: componenti pesate, componente e VDV dell'asse
            # maggiormente sollecitato, VDV massimo e fattore di cresta
            for k, colonne_pesate in enumerate(colonne['pesate'], start=1):
                for asse in ('X', 'Y', 'Z'):
                    _scrivi(ws, riga, colonne_pesate[asse],
                            misura[f'pesata{asse}{k}'], decimali)
            for k in (1, 2, 3):
                _scrivi(ws, riga, colonne['Amax'][k - 1], misura[f'Amax{k}'], decimali)
                _scrivi(ws, riga, colonne['VDV'][k - 1], misura[f'VDVmax{k}'], decimali)
            _scrivi(ws, riga, colonne['MaxVDV'], misura['MaxVDV'], decimali)
            _scrivi(ws, riga, colonne['FC'], misura['FC'], decimali)

        _allarga_colonna(ws, colonne['ID'], df['ID'].tolist() if len(df) else [])
        _imposta_stampa(ws, f"B1:{config.COL_STAMPA_WBV}{ultima}")
        log().info(f"   foglio WBV: {len(df)} misure scritte "
                   f"(righe {config.RIGA_INIZIO_MISURE_VIB}-{ultima})")

    # ===================================================================
    # VR_VIB.xlsx
    # ===================================================================

    @staticmethod
    def scrivi_VR_VIB(schede, template, output, par):
        """
        Crea VR_VIB.xlsx: un foglio "Scheda N" per ogni gruppo omogeneo esposto
        a vibrazioni, con la tabella HAV, la tabella WBV, la valutazione su base
        giornaliera e la classe di rischio colorata.

        INPUT:
            schede   = <list>, risultato di analisi.calcola_schede()
            template = <str>, percorso di templates/VR_VIB_template.xlsx
            output   = <str>, percorso del file da creare
            par      = <module>, modulo parameters
        OUTPUT:
            <str> percorso del file creato
        """
        config.titolo('STEP 3b — Scrittura di ' + os.path.basename(output))

        if not os.path.exists(template):
            raise FileNotFoundError(f"Template non trovato: '{template}'")
        if not schede:
            log().error("Nessun gruppo omogeneo esposto a vibrazioni: "
                        f"{os.path.basename(output)} non viene creato")
            return None

        os.makedirs(os.path.dirname(output), exist_ok=True)
        wb = openpyxl.load_workbook(template)
        modello = wb[config.FOGLIO_MODELLO_VR]

        for scheda in schede:
            nome_foglio = f"{config.PREFISSO_SCHEDA} {scheda['ID_GrOm']}"
            ws = wb.copy_worksheet(modello)
            ws.title = nome_foglio
            excel_file._scrivi_scheda(ws, scheda, par)

        wb.remove(modello)
        wb.save(output)

        log().info(f"File creato: {output} ({len(schede)} schede)")
        return output

    # -------------------------------------------------------------------
    @staticmethod
    def _adatta_righe_dati(ws, n_righe):
        """
        Adatta il numero di righe della tabella misure al contenuto: il template
        ne prevede CAPACITA_RIGHE_TEMPLATE_VR, se le misure sono di piu' si
        inseriscono righe, se sono di meno si cancellano, cosi' la tabella e
        l'area di stampa seguono sempre il contenuto.

        Le celle unite e le altezze delle righe dei blocchi sottostanti vengono
        traslate a mano: openpyxl non lo fa inserendo o cancellando righe.

        OUTPUT:
            <int> ultima riga della tabella dati
        """
        inizio = config.RIGA_INIZIO_DATI_VR
        capacita = config.CAPACITA_RIGHE_TEMPLATE_VR
        fine_template = inizio + capacita - 1
        n_righe = max(n_righe, 1)
        delta = n_righe - capacita
        fine_dati = inizio + n_righe - 1

        # Stato delle righe sotto la tabella (altezza e visibilita'): va
        # traslato a mano, openpyxl non lo fa inserendo o cancellando righe.
        dimensioni_sotto = {riga: (dimensione.height, dimensione.hidden)
                            for riga, dimensione in ws.row_dimensions.items()
                            if riga > fine_template}

        if delta != 0:
            # le celle unite dei blocchi finali vanno sciolte e ricreate
            merge_sotto = [tuple(intervallo.bounds) for intervallo in ws.merged_cells.ranges
                           if intervallo.min_row > fine_template]
            for min_col, min_row, max_col, max_row in merge_sotto:
                ws.unmerge_cells(start_row=min_row, start_column=min_col,
                                 end_row=max_row, end_column=max_col)

            if delta > 0:
                ws.insert_rows(inizio + 1, delta)
                for riga in range(inizio + 1, inizio + 1 + delta):
                    _copia_stile_riga(ws, inizio, riga)
            else:
                ws.delete_rows(inizio, -delta)

            for min_col, min_row, max_col, max_row in merge_sotto:
                ws.merge_cells(start_row=min_row + delta, start_column=min_col,
                               end_row=max_row + delta, end_column=max_col)

        # Ricostruzione delle dimensioni dalla prima riga di dati in giu': nel
        # foglio di calcolo originale le righe dati non utilizzate erano
        # nascoste, vanno rese visibili quelle che ora contengono le misure.
        for riga in [r for r in list(ws.row_dimensions) if r >= inizio]:
            del ws.row_dimensions[riga]
        for riga in range(inizio, fine_dati + 1):
            dimensione = ws.row_dimensions[riga]
            dimensione.height = None      # altezza automatica
            dimensione.hidden = False
        for riga, (altezza, nascosta) in dimensioni_sotto.items():
            dimensione = ws.row_dimensions[riga + delta]
            dimensione.height = altezza
            dimensione.hidden = nascosta

        return fine_dati

    # -------------------------------------------------------------------
    @staticmethod
    def _scrivi_scheda(ws, scheda, par):
        """Riempie un foglio "Scheda N" con i dati di un gruppo omogeneo."""
        decimali = par.DECIMALI
        decimali_u = getattr(par, 'DECIMALI_INCERTEZZE', par.DECIMALI)
        righe_hav = scheda['HAV']['righe']
        righe_wbv = scheda['WBV']['righe']

        fine_dati = excel_file._adatta_righe_dati(ws, max(len(righe_hav), len(righe_wbv)))
        inizio = config.RIGA_INIZIO_DATI_VR

        # ---- intestazione del gruppo omogeneo ---------------------------
        for riga, chiave in config.RIGHE_INTESTAZIONE_VR.items():
            _scrivi(ws, riga, config.COL_VALORE_INTESTAZIONE_VR, scheda[chiave])

        # ---- tabelle delle misure ---------------------------------------
        for tipo, colonne, righe_dati, colonne_servizio in (
                ('HAV', config.COL_VR_HAV, righe_hav,
                 (config.COL_SERVIZIO_VR['HAV'], config.COL_SERVIZIO_VR['HAV_U'])),
                ('WBV', config.COL_VR_WBV, righe_wbv,
                 (config.COL_SERVIZIO_VR['WBV'], config.COL_SERVIZIO_VR['WBV_U']))):
            for indice, dato in enumerate(righe_dati):
                riga = inizio + indice
                _scrivi(ws, riga, colonne['ID'], dato['ID'])
                _scrivi(ws, riga, colonne['Categoria'], dato['Categoria'])
                _scrivi(ws, riga, colonne['Marca'], dato['Marca'])
                _scrivi(ws, riga, colonne['Modello'], dato['Modello'])
                _scrivi(ws, riga, colonne['Aw'], dato['Aw'], decimali)
                _scrivi(ws, riga, colonne['U'], dato['U'], decimali_u)
                _scrivi(ws, riga, colonne['Te'], dato['Te'], decimali)
                # colonne di servizio: contributi a A(8) della singola misura
                _scrivi(ws, riga, colonne_servizio[0],
                        dato['Aw'] ** 2 * dato['Te'], decimali)
                _scrivi(ws, riga, colonne_servizio[1],
                        (dato['Aw'] + dato['U']) ** 2 * dato['Te'], decimali)

        _allarga_colonna(ws, config.COL_VR_HAV['ID'], [d['ID'] for d in righe_hav])
        _allarga_colonna(ws, config.COL_VR_WBV['ID'], [d['ID'] for d in righe_wbv])

        # ---- blocchi sotto la tabella -----------------------------------
        riga_tempo = fine_dati + config.OFFSET_RIGA_TEMPO_TOTALE
        riga_rif = fine_dati + config.OFFSET_RIGA_TEMPO_RIF
        riga_a8 = fine_dati + config.OFFSET_RIGA_A8
        riga_ua8 = fine_dati + config.OFFSET_RIGA_UA8
        riga_classe = fine_dati + config.OFFSET_RIGA_CLASSE

        # etichette (gia' nel template, riscritte perche' la riga puo' cambiare)
        for offset, etichette in config.ETICHETTE_BLOCCHI_VR.items():
            for colonna, testo in etichette.items():
                _scrivi(ws, fine_dati + offset, colonna, testo)

        _scrivi(ws, riga_tempo, config.COL_TEMPO_TOTALE_HAV, scheda['HAV']['Te_totale'], decimali)
        _scrivi(ws, riga_tempo, config.COL_TEMPO_TOTALE_WBV, scheda['WBV']['Te_totale'], decimali)
        _scrivi(ws, riga_rif, config.COL_TEMPO_TOTALE_HAV, par.T0, decimali)
        _scrivi(ws, riga_rif, config.COL_TEMPO_TOTALE_WBV, par.T0, decimali)

        for tipo, col_a8, col_ua8_affianco, col_a8max, col_ua8 in (
                ('HAV', config.COL_A8_HAV, config.COL_UA8_AFFIANCO_HAV,
                 config.COL_A8MAX_HAV, config.COL_UA8_HAV),
                ('WBV', config.COL_A8_WBV, config.COL_UA8_AFFIANCO_WBV,
                 config.COL_A8MAX_WBV, config.COL_UA8_WBV)):
            blocco = scheda[tipo]
            _scrivi(ws, riga_a8, col_a8, blocco['A8'], decimali)
            _scrivi(ws, riga_a8, col_ua8_affianco, blocco['UA8'], decimali_u)
            _scrivi(ws, riga_a8, col_a8max, blocco['A8max'], decimali)
            _scrivi(ws, riga_ua8, col_ua8, blocco['UA8'], decimali_u)

        _scrivi(ws, riga_ua8, config.COL_DY_HAV, scheda['HAV']['Dy'], decimali)

        # ---- classe di rischio, con il colore corrispondente -------------
        for tipo, colonna in (('HAV', config.COL_CLASSE_HAV), ('WBV', config.COL_CLASSE_WBV)):
            classe = scheda[tipo]['Classe']
            _scrivi(ws, riga_classe, colonna, classe)
            if classe:
                _colora(ws, riga_classe, colonna, colonna + 6, config.COLORE_CLASSE[classe])

        # ---- colonne di servizio con A(8) --------------------------------
        riga_servizio = fine_dati + config.OFFSET_RIGA_TITOLO_VALUT
        for tipo in ('HAV', 'WBV'):
            _scrivi(ws, riga_servizio, config.COL_SERVIZIO_VR[tipo],
                    scheda[tipo]['A8'], decimali)
            _scrivi(ws, riga_servizio, config.COL_SERVIZIO_VR[f'{tipo}_U'],
                    scheda[tipo]['A8max'], decimali)

        # le altezze delle righe rimaste vuote sotto la scheda vengono azzerate
        for riga in [r for r in ws.row_dimensions if r > riga_classe]:
            del ws.row_dimensions[riga]

        _imposta_stampa(ws, f"B1:{config.COL_STAMPA_VR}{riga_classe}")
        log().info(f"   foglio '{ws.title}': {len(righe_hav)} misure HAV, "
                   f"{len(righe_wbv)} misure WBV, righe dati {inizio}-{fine_dati}")
