"""
crea_templates.py
Genera i template excel usati da VRV_analisiDati partendo dai file di esempio
compilati a mano (misureVIB.xlsx e VR_VIB.xlsx).

I template conservano INTEGRALMENTE la formattazione dei file originali
(font, bordi, celle unite, larghezze/altezze, formattazione condizionale,
impostazioni di stampa) ma vengono ripuliti di tutti i dati e di tutte le
formule: sara' il codice a riempirli con i valori calcolati.

Uso:
    python utility/crea_templates.py <misureVIB.xlsx> <VR_VIB.xlsx> [--outdir templates]

Questo script va lanciato una tantum (o quando l'utente modifica il layout dei
fogli di calcolo di riferimento), non fa parte del flusso di analisi.
"""

import argparse
import os

import openpyxl

# ---------------------------------------------------------------------------
# Configurazione: cosa ripulire
# ---------------------------------------------------------------------------

# misureVIB.xlsx: i dati delle misure partono da questa riga
RIGA_INIZIO_DATI_MISURE = 7

# VR_VIB.xlsx: nome che assume il foglio modello nel template
NOME_FOGLIO_MODELLO = 'MODELLO'

# VR_VIB.xlsx: celle/intervalli da svuotare (tutto cio' che e' dato o formula)
VR_VIB_RANGE_DA_SVUOTARE = [
    'D2:D5',        # intestazione gruppo omogeneo
    'B9:H39',       # tabella HAV
    'L9:R39',       # tabella WBV
    'AO9:AR39',     # colonne di servizio A(8)
    'AL6:AM7',      # soglie classe di rischio (ora vivono in parameters.py)
    'H40:H41',      # tempo totale / tempo di riferimento HAV
    'R40:R41',      # tempo totale / tempo di riferimento WBV
    'AO43:AR43',    # A(8) e A(8) con incertezza
    'D44:D45', 'F44:F45', 'H44:H45',   # blocco valutazione HAV
    'N44:N45', 'P44:P45', 'R44:R45',   # blocco valutazione WBV
    'B46:B46', 'L46:L46',              # classe di rischio
]


def _svuota(ws, riferimento):
    """Azzera il valore delle celle di un intervallo lasciandone intatto lo stile."""
    for riga in ws[riferimento]:
        for cella in riga:
            cella.value = None


def crea_template_misure(sorgente, destinazione):
    """Template di misureVIB.xlsx: fogli HAV e WBV senza righe di misura."""
    wb = openpyxl.load_workbook(sorgente)

    for ws in wb.worksheets:
        for riga in ws.iter_rows(min_row=RIGA_INIZIO_DATI_MISURE, max_row=ws.max_row):
            for cella in riga:
                cella.value = None
        print(f"  foglio '{ws.title}': svuotate le righe >= {RIGA_INIZIO_DATI_MISURE}")

    wb.save(destinazione)
    print(f"Template creato: {destinazione}")


def crea_template_VR(sorgente, destinazione):
    """Template di VR_VIB.xlsx: un unico foglio modello vuoto da duplicare."""
    wb = openpyxl.load_workbook(sorgente)

    # Tengo solo il primo foglio 'Scheda ...' e lo rinomino come foglio modello
    modello = wb.worksheets[0]
    for ws in wb.worksheets[1:]:
        wb.remove(ws)
    modello.title = NOME_FOGLIO_MODELLO

    for riferimento in VR_VIB_RANGE_DA_SVUOTARE:
        _svuota(modello, riferimento)
        print(f"  svuotato {riferimento}")

    wb.save(destinazione)
    print(f"Template creato: {destinazione}")


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('misureVIB', help="file di esempio misureVIB.xlsx")
    parser.add_argument('VR_VIB', help="file di esempio VR_VIB.xlsx")
    parser.add_argument('--outdir', default='templates', help="cartella di destinazione")
    args = parser.parse_args()

    os.makedirs(args.outdir, exist_ok=True)

    print('Creazione template misure...')
    crea_template_misure(args.misureVIB, os.path.join(args.outdir, 'misureVIB_template.xlsx'))
    print('Creazione template schede gruppi omogenei...')
    crea_template_VR(args.VR_VIB, os.path.join(args.outdir, 'VR_VIB_template.xlsx'))


if __name__ == '__main__':
    main()
