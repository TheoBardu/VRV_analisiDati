#! /opt/anaconda3/bin/python3

"""
main.py
Script di esecuzione della valutazione del rischio da vibrazioni meccaniche
(D.Lgs 81/2008, Titolo VIII Capo III, Allegato XXXV).

Il flusso e' il seguente:

    STEP 0  lettura di misureHAV.xlsx, misureWBV.xlsx, datiCostr.xlsx e
            scheda_gruppi_dpi.xlsx
    STEP 1  elaborazione delle misure (Aw(sum),Tp per HAV e Aw(max),Tp per WBV,
            incertezze, tempi massimi) e scrittura di misureVIB.xlsx
    STEP 2  calcolo di A(8), UA(8), A(8)MAX e classe di rischio per ogni gruppo
            omogeneo esposto, e scrittura di VR_VIB.xlsx
    STEP 3  export in PDF degli allegati

Prima di lanciarlo va compilato parameters.py con la cartella di lavoro e i
nomi dei file di input.

Uso:
    python main.py [--main-directory /percorso/della/cartella] [--no-pdf]
"""

import argparse
import os
import sys

CARTELLA_PROGETTO = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(CARTELLA_PROGETTO, 'utility'))

import config
from config import log
import parameters as par
from analisi_datiVIB import files, analisi
from excel_vib import excel_file
from utility.export_excel2pdf import esporta_pdf


def percorsi(main_directory):
    """
    Costruisce i percorsi di lavoro a partire dalla main_directory.

    Il file scheda_gruppi_dpi.xlsx si trova UNA CARTELLA SOPRA la main_directory.
    """
    main_directory = os.path.abspath(os.path.expanduser(main_directory))
    cartella_misure = main_directory + par.misure_directory
    return {
        'main': main_directory,
        'misure': cartella_misure,
        'output': main_directory + par.risultati_directory,
        'allegati': main_directory + par.allegati_directory,
        'misureHAV': os.path.join(cartella_misure, par.NOME_MISURE_HAV),
        'misureWBV': os.path.join(cartella_misure, par.NOME_MISURE_WBV),
        'datiCostr': os.path.join(cartella_misure, par.NOME_DATI_COSTR),
        'scheda_gruppi': os.path.join(os.path.dirname(main_directory),
                                      par.NOME_SCHEDA_GRUPPI),
        'template_misure': os.path.join(CARTELLA_PROGETTO, 'templates', config.TEMPLATE_MISURE),
        'template_VR': os.path.join(CARTELLA_PROGETTO, 'templates', config.TEMPLATE_VR),
    }


def esporta_allegati(vie, file_misure, file_VR):
    """
    Export in PDF degli allegati nella cartella <main_directory>/output/allegati:
        - un PDF per il foglio HAV di misureVIB.xlsx (se popolato)
        - un PDF per il foglio WBV di misureVIB.xlsx (se popolato)
        - un PDF per la tabella di datiCostr.xlsx
        - un PDF con tutte le schede di VR_VIB.xlsx
    """
    config.titolo('STEP 4 — Export dei PDF di allegato')
    os.makedirs(vie['allegati'], exist_ok=True)
    prodotti = []

    for foglio in (config.FOGLIO_HAV, config.FOGLIO_WBV):
        try:
            pdf = esporta_pdf(file_misure,
                              os.path.join(vie['allegati'], f'misureVIB_{foglio}.pdf'),
                              fogli=[foglio])
            if pdf:
                prodotti.append(pdf)
        except Exception as errore:
            log().error(f"Export PDF del foglio {foglio} non riuscito: {errore}")

    if os.path.exists(vie['datiCostr']):
        try:
            # il file sorgente non viene toccato: prepara_copia lavora su una copia
            pdf = esporta_pdf(vie['datiCostr'],
                              os.path.join(vie['allegati'], 'datiCostr.pdf'),
                              area_automatica=True,
                              prima_cella=config.PRIMA_CELLA_STAMPA_DATI_COSTR,
                              colonna_finale=config.COL_STAMPA_DATI_COSTR,
                              colonna_riferimento=config.COL_RIFERIMENTO_DATI_COSTR)
            if pdf:
                prodotti.append(pdf)
        except Exception as errore:
            log().error(f"Export PDF di {par.NOME_DATI_COSTR} non riuscito: {errore}")

    if file_VR is not None:
        try:
            pdf = esporta_pdf(file_VR, os.path.join(vie['allegati'], 'VR_VIB.pdf'))
            if pdf:
                prodotti.append(pdf)
        except Exception as errore:
            log().error(f"Export PDF di {config.NOME_VR_VIB} non riuscito: {errore}")

    log().info(f"PDF creati in {vie['allegati']}: "
               f"{', '.join(os.path.basename(p) for p in prodotti) if prodotti else 'nessuno'}")
    return prodotti


def stampa_riepilogo(a):
    """Riepilogo finale a log di tutti i gruppi omogenei calcolati."""
    config.titolo('RIEPILOGO')
    df = a.riepilogo()
    if df.empty:
        log().warning('Nessun gruppo omogeneo esposto a vibrazioni')
        return df

    for _, riga in df.iterrows():
        log().info(f"GrOm {riga['ID_GrOm']:<4} | {riga['Descrizione_GrOm']}")
        for tipo in ('HAV', 'WBV'):
            a8, a8max = riga[f'A(8) {tipo}'], riga[f'A(8)MAX {tipo}']
            if a8 is None:
                log().info(f"         {tipo}: non esposto / dati non disponibili")
            else:
                log().info(f"         {tipo}: A(8) = {a8:.2f} m/s2, "
                           f"A(8)MAX = {a8max:.2f} m/s2 -> {riga[f'Classe {tipo}']}")
    return df


def main(main_directory, esporta_pdf_finale=True):
    vie = percorsi(main_directory)
    config.configura_log(vie['output'])

    config.titolo('VRV_analisiDati — Valutazione del rischio da vibrazioni meccaniche')
    log().info(f"Cartella di lavoro: {vie['main']}")
    log().info(f"Cartella misure:    {vie['misure']}")
    log().info(f"Cartella output:    {vie['output']}")

    # ------------------------------------------------------------------
    config.titolo('STEP 0 — Lettura dei file di input')
    df_hav_grezzo = files.leggi_misure(vie['misureHAV'], 'HAV')
    df_wbv_grezzo = files.leggi_misure(vie['misureWBV'], 'WBV')
    df_costr = files.leggi_dati_costruttori(vie['datiCostr'])
    df_scheda = files.leggi_scheda_gruppi(vie['scheda_gruppi'])

    if (df_scheda[config.COL_HAV] == '').all() and (df_scheda[config.COL_WBV] == '').all():
        log().warning('Nessun ID in HAV o WBV')
        config.titolo(f"Analisi interrotta: nessuna misura di vibrazione dichiarata in "
                      f"{par.NOME_SCHEDA_GRUPPI}")
        return None

    # ------------------------------------------------------------------
    a = analisi(df_hav_grezzo, df_wbv_grezzo, df_costr, df_scheda, par)
    a.calcola_misure_HAV()
    a.calcola_misure_WBV()

    file_misure = excel_file.scrivi_misure_VIB(
        a.df_HAV, a.df_WBV, vie['template_misure'],
        os.path.join(vie['output'], config.NOME_MISURE_VIB), par)

    # ------------------------------------------------------------------
    a.calcola_schede()
    file_VR = excel_file.scrivi_VR_VIB(
        a.schede, vie['template_VR'],
        os.path.join(vie['output'], config.NOME_VR_VIB), par)

    # ------------------------------------------------------------------
    stampa_riepilogo(a)

    if esporta_pdf_finale and par.ESPORTA_PDF:
        esporta_allegati(vie, file_misure, file_VR)

    config.titolo(f'Analisi completata. Risultati in {vie["output"]}')
    return a


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Valutazione del rischio vibrazioni meccaniche")
    parser.add_argument('--main-directory', default=par.main_directory,
                        help="cartella di lavoro (default: quella di parameters.py)")
    parser.add_argument('--no-pdf', action='store_true', help="salta l'export dei PDF")
    argomenti = parser.parse_args()

    try:
        main(argomenti.main_directory, esporta_pdf_finale=not argomenti.no_pdf)
    except KeyboardInterrupt:
        print('End Program')
