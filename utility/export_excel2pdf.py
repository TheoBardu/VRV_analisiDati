"""
export_excel2pdf.py
Esporta in PDF i fogli di un file excel prodotto da VRV_analisiDati.

L'export usa LibreOffice (soffice) in modalita' headless: nessuna finestra
viene aperta e i fogli richiesti finiscono in un unico PDF rispettando l'area
di stampa gia' impostata dal codice.

Il file sorgente NON viene mai modificato: si lavora sempre su una copia in una
cartella temporanea, dalla quale vengono eliminati i fogli non richiesti.

NOTA: Microsoft Excel per Mac non e' utilizzabile come motore alternativo
perche' non espone piu' alcun comando AppleScript per l'export in PDF.

Uso da riga di comando:
    python export_excel2pdf.py <excel_document> [--output file.pdf] [--fogli HAV WBV]
                               [--area-automatica] [--prima-cella A1]
"""

import argparse
import os
import shutil
import subprocess
import tempfile

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------------------------------------------------------------------
# Configurazione
# ---------------------------------------------------------------------------

ORIENTAMENTO = 'landscape'   # 'landscape' oppure 'portrait'
MARGINI = 0.3                # pollici
TIMEOUT_EXPORT = 300         # secondi


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _ultima_riga_popolata(ws, max_colonna=None):
    """
    Ultima riga del foglio con almeno una cella valorizzata.
    Con `max_colonna` la ricerca si limita alle prime colonne: serve per i fogli
    che hanno celle di servizio lontane dalla tabella da stampare.
    """
    ultima = 0
    for riga in ws.iter_rows(max_col=max_colonna):
        for cella in riga:
            if cella.value is not None:
                ultima = cella.row
                break
    return ultima


def _ultima_colonna_popolata(ws, max_colonna=None):
    """Ultima colonna del foglio con almeno una cella valorizzata."""
    ultima = 0
    for riga in ws.iter_rows(max_col=max_colonna):
        for cella in riga:
            if cella.value is not None and cella.column > ultima:
                ultima = cella.column
    return ultima


def _ultima_riga_colonna(ws, colonna):
    """Ultima riga in cui la colonna indicata (es. 'A') e' valorizzata."""
    indice = column_index_from_string(colonna)
    ultima = 0
    for riga in ws.iter_rows(min_col=indice, max_col=indice):
        for cella in riga:
            if cella.value is not None:
                ultima = cella.row
    return ultima


def _foglio_vuoto(ws, max_colonna=None):
    """True se il foglio non contiene alcun valore."""
    return _ultima_riga_popolata(ws, max_colonna) == 0


def _impagina(ws, orientamento=ORIENTAMENTO, margini=MARGINI):
    """A4, orientamento richiesto, adattato alla larghezza della pagina."""
    ws.page_setup.orientation = orientamento
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    # senza pageSetUpPr openpyxl ignora i parametri fitToWidth/fitToHeight
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left = ws.page_margins.right = margini
    ws.page_margins.top = ws.page_margins.bottom = margini


# ---------------------------------------------------------------------------
# Preparazione della copia da esportare
# ---------------------------------------------------------------------------

def prepara_copia(excel_document, destinazione, fogli=None, area_automatica=False,
                  prima_cella='A1', colonna_finale=None, colonna_riferimento=None,
                  orientamento=ORIENTAMENTO):
    """
    Copia l'excel in `destinazione` tenendo solo i fogli richiesti e, se
    richiesto, impostando l'area di stampa sul rettangolo di celle popolate.

    INPUT:
        excel_document  = <str>, file sorgente (non viene modificato)
        destinazione    = <str>, percorso della copia da preparare
        fogli           = <list> o None, nomi dei fogli da tenere (None = tutti)
        area_automatica = <bool>, ricalcola l'area di stampa sul contenuto
        prima_cella     = <str>, angolo in alto a sinistra dell'area di stampa
        colonna_finale  = <str> o None, ultima colonna da considerare (es. 'J')
        colonna_riferimento = <str> o None, colonna che determina l'ultima riga
                          della tabella (es. 'A'): utile quando sotto la tabella
                          restano formule residue in altre colonne
        orientamento    = <str>, 'landscape' o 'portrait'
    OUTPUT:
        <list> nomi dei fogli rimasti nella copia
    """
    shutil.copyfile(excel_document, destinazione)
    wb = openpyxl.load_workbook(destinazione)
    max_colonna = None if colonna_finale is None else column_index_from_string(colonna_finale)

    if fogli is not None:
        mancanti = [nome for nome in fogli if nome not in wb.sheetnames]
        if mancanti:
            raise ValueError(f"Fogli non presenti in {os.path.basename(excel_document)}: "
                             f"{', '.join(mancanti)}")
        for ws in list(wb.worksheets):
            if ws.title not in fogli:
                wb.remove(ws)

    rimasti = []
    for ws in list(wb.worksheets):
        if _foglio_vuoto(ws, max_colonna):
            print(f"  '{ws.title}': foglio vuoto, escluso dall'export")
            if len(wb.worksheets) > 1:
                wb.remove(ws)
            continue

        if area_automatica or ws.print_area in (None, [], ''):
            if colonna_riferimento is None:
                riga = _ultima_riga_popolata(ws, max_colonna)
            else:
                riga = _ultima_riga_colonna(ws, colonna_riferimento)
            colonna = _ultima_colonna_popolata(ws, max_colonna)
            ws.print_area = f"{prima_cella}:{get_column_letter(colonna)}{riga}"

        _impagina(ws, orientamento=orientamento)
        print(f"  '{ws.title}': area di stampa {ws.print_area}")
        rimasti.append(ws.title)

    wb.save(destinazione)
    return rimasti


# ---------------------------------------------------------------------------
# Motore di export
# ---------------------------------------------------------------------------

def _export_libreoffice(excel_document, pdf_output):
    """Esporta in PDF con LibreOffice headless (nessuna finestra viene aperta)."""
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if soffice is None:
        raise RuntimeError(
            "LibreOffice non trovato nel PATH (cercati 'soffice' e 'libreoffice').\n"
            "Installalo per poter esportare i PDF, oppure imposta ESPORTA_PDF = False "
            "in parameters.py"
        )

    # soffice nomina il PDF come il sorgente: converto in una dir temporanea e
    # poi sposto il risultato sul percorso richiesto.
    with tempfile.TemporaryDirectory() as tmpdir:
        comando = [soffice, '--headless', '--norestore',
                   '--convert-to', 'pdf:calc_pdf_Export',
                   '--outdir', tmpdir, excel_document]
        risultato = subprocess.run(comando, capture_output=True, text=True,
                                   timeout=TIMEOUT_EXPORT)

        if risultato.returncode != 0:
            raise RuntimeError(
                f"LibreOffice ha restituito un errore (codice {risultato.returncode}):\n"
                f"{risultato.stderr.strip() or risultato.stdout.strip()}")

        nome_pdf = os.path.splitext(os.path.basename(excel_document))[0] + '.pdf'
        prodotto = os.path.join(tmpdir, nome_pdf)
        if not os.path.exists(prodotto):
            raise RuntimeError(f"LibreOffice non ha prodotto il PDF atteso ({nome_pdf}).\n"
                               f"{risultato.stdout.strip()}")

        os.makedirs(os.path.dirname(os.path.abspath(pdf_output)), exist_ok=True)
        shutil.move(prodotto, pdf_output)


# ---------------------------------------------------------------------------
# Funzione principale
# ---------------------------------------------------------------------------

def esporta_pdf(excel_document, pdf_output=None, fogli=None, area_automatica=False,
                prima_cella='A1', colonna_finale=None, colonna_riferimento=None,
                orientamento=ORIENTAMENTO):
    """
    Esporta in un unico PDF i fogli richiesti di un file excel.

    INPUT:
        excel_document  = <str>, percorso del file .xlsx da esportare
        pdf_output      = <str> o None, percorso del PDF (default: stesso nome del sorgente)
        fogli           = <list> o None, nomi dei fogli da esportare (None = tutti)
        area_automatica = <bool>, ricalcola l'area di stampa sul contenuto
        prima_cella     = <str>, angolo in alto a sinistra dell'area di stampa
        colonna_finale  = <str> o None, ultima colonna da considerare (es. 'J')
        colonna_riferimento = <str> o None, colonna che determina l'ultima riga
        orientamento    = <str>, 'landscape' o 'portrait'
    OUTPUT:
        <str> percorso del PDF prodotto, None se non c'era nulla da esportare
    """
    excel_document = os.path.abspath(os.path.expanduser(excel_document))
    if not os.path.exists(excel_document):
        raise FileNotFoundError(f"File excel non trovato: {excel_document}")

    if pdf_output is None:
        pdf_output = os.path.splitext(excel_document)[0] + '.pdf'
    pdf_output = os.path.abspath(os.path.expanduser(pdf_output))

    print(f"Preparazione export di {os.path.basename(excel_document)}"
          + (f" (fogli: {', '.join(fogli)})" if fogli else ''))

    with tempfile.TemporaryDirectory() as tmpdir:
        copia = os.path.join(tmpdir, os.path.basename(excel_document))
        rimasti = prepara_copia(excel_document, copia, fogli=fogli,
                                area_automatica=area_automatica, prima_cella=prima_cella,
                                colonna_finale=colonna_finale,
                                colonna_riferimento=colonna_riferimento,
                                orientamento=orientamento)
        if not rimasti:
            print(f"  nessun foglio popolato in {os.path.basename(excel_document)}: "
                  f"PDF non creato")
            return None
        _export_libreoffice(copia, pdf_output)

    print(f"PDF creato: {pdf_output}")
    return pdf_output


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Esporta in PDF i fogli di un file excel rispettando l'area di stampa")
    parser.add_argument("excel_document", help="percorso del file .xlsx da esportare")
    parser.add_argument("--output", default=None, help="percorso del PDF di output")
    parser.add_argument("--fogli", nargs='*', default=None,
                        help="nomi dei fogli da esportare (default: tutti)")
    parser.add_argument("--area-automatica", action='store_true',
                        help="ricalcola l'area di stampa sul contenuto")
    parser.add_argument("--prima-cella", default='A1',
                        help="angolo in alto a sinistra dell'area di stampa")
    parser.add_argument("--colonna-finale", default=None,
                        help="ultima colonna da considerare nell'area di stampa (es. J)")
    parser.add_argument("--colonna-riferimento", default=None,
                        help="colonna che determina l'ultima riga della tabella (es. A)")
    args = parser.parse_args()

    esporta_pdf(args.excel_document, args.output, fogli=args.fogli,
                area_automatica=args.area_automatica, prima_cella=args.prima_cella,
                colonna_finale=args.colonna_finale,
                colonna_riferimento=args.colonna_riferimento)


if __name__ == "__main__":
    main()
