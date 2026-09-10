#! /opt/anaconda3/bin/python3

# Scrittura automatica della relazione di valutazione del rischio vibrazioni (.docx).
#
# Il documento viene compilato a partire dal template corretto da fix_template_VIB.py
# e dai file gia' prodotti/usati dalla pipeline di main.py:
#   - scheda_gruppi_dpi.xlsx  -> mansioni dei gruppi omogenei esposti a HAV/WBV
#   - misureHAV.xlsx / misureWBV.xlsx -> foto e anagrafica degli strumenti misurati
#   - datiCostr.xlsx          -> dati da banche dati o dai costruttori
#   - output/misureVIB.xlsx   -> presenza di misure HAV/WBV (metodo adottato)
#   - output/VR_VIB.xlsx      -> A(8), UA(8), A(8)MAX e classe di rischio per gruppo
#
# Il frontespizio scelto entra come sottodocumento; intestazione e pie' di pagina della
# prima pagina sono quelli del frontespizio (vuoti se il frontespizio non li ha), dalla
# seconda pagina quelli del modello.
#
# Il file e' diviso in sezioni: prima quello che l'utente deve compilare a mano,
# poi le parti che il codice recupera da solo.

import copy
import io
import re
import sys
from os import listdir, path

from docxtpl import DocxTemplate, InlineImage, RichText
from docx.enum.section import WD_HEADER_FOOTER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

# insert e non append: esiste un pacchetto 'config' in site-packages che altrimenti vince
sys.path.insert(0, path.dirname(path.dirname(path.abspath(__file__))))

import config
import parameters as par
from analisi_datiVIB import files, _tempo_massimo, _testo, _valido


# ==========================================================================
# SEZIONE 0 - PERCORSI DEI FILE
# ==========================================================================
# Cartella dell'azienda: la stessa main_directory di parameters.py. Contiene le
# sottocartelle misure/ e output/; scheda_gruppi_dpi.xlsx sta una cartella sopra.
MAIN_DIRECTORY   = par.main_directory
MISURE_DIRECTORY = MAIN_DIRECTORY + par.misure_directory
OUTPUT_DIRECTORY = MAIN_DIRECTORY + par.risultati_directory

# File excel di input
FILE_MISURE_HAV     = path.join(MISURE_DIRECTORY, par.NOME_MISURE_HAV)
FILE_MISURE_WBV     = path.join(MISURE_DIRECTORY, par.NOME_MISURE_WBV)
FILE_DATI_COSTR     = path.join(MISURE_DIRECTORY, par.NOME_DATI_COSTR)
FILE_SCHEDA_GRUPPI  = path.join(path.dirname(path.abspath(MAIN_DIRECTORY)),
                                par.NOME_SCHEDA_GRUPPI)

# File excel prodotti da main.py
FILE_MISURE_VIB = path.join(OUTPUT_DIRECTORY, config.NOME_MISURE_VIB)
FILE_VR_VIB     = path.join(OUTPUT_DIRECTORY, config.NOME_VR_VIB)

# Cartella con le foto degli strumenti misurati: i file si chiamano di solito
# IMG_<numero>.jpg, dove <numero> e' quello della colonna "foto" dei file di misura.
DIR_FOTO         = path.join(MAIN_DIRECTORY, 'fotocomp')
ESTENSIONI_FOTO  = ('.jpg', '.jpeg', '.png')
LARGHEZZA_FOTO_MM = 72

# Template word gia' corretto (prodotto da utility/fix_template_VIB.py)
DIR_MODELLI             = '/Users/theo/Desktop/P.IVA/Aziende/Ermes/Modelli/docx'
DOCUMENTO_WORD_TEMPLATE = DIR_MODELLI + '/strutture/Modello_VIB.docx'

# Cartella con i frontespizi selezionabili e nome di quello da usare
DIR_FRONTESPIZI = DIR_MODELLI + '/frontespizi/VIB'
FRONTESPIZIO    = 'frontespizio_Relyon_VIB.docx'

# Logo aziendale inserito nell'intestazione e nel frontespizio
LOGO_AZIENDA = '/Users/theo/Desktop/1631305251718.jpeg'
LARGHEZZA_LOGO_MM = 50

# Documento prodotto
OUTPUT_DOCUMENT = path.join(OUTPUT_DIRECTORY, 'Relazione_VIB.docx')


# ==========================================================================
# SEZIONE 1 - PARTI DA COMPILARE A MANO
# ==========================================================================

context = {
    # Compila i campi vuoti
    "nome_azienda": "",
    "indirizzo_azienda": "vicolo malvasia 980 (FC)",
    "data_emissione": "16/03/2026",
    "revisione": "rev.01",
    "data_scadenza": "16/03/2030",
    "datore_di_lavoro": "",
    "RSPP": "",
    "medico_competente": "",
    "RLS": "",
    "delegato_sicurezza": "",
    # Info generali azienda
    "attivita_azienda": "",
    "processo_produttivo": "",
    "sede_legale": "",
    "sede_operativa": "",
    "orario_lavoro": "Lunedì – Venerdì  8:00÷12:00  13:00÷17:00",
    "date_misurazione": ["05 dicembre 2025 dalle ore 08:00 alle ore 16:00",
                         "",
                         ""],   # le voci vuote vengono scartate
    "sostanze_ototossiche": "Si",   # presenza di sostanze ototossiche o meno
    "misure_attuative_ototossiche": "Si faccia riferimento al documento di valutazione del rischio chimico.",
    "interazione_vib_rum": "Si",    # presenza di interazione tra rumore e vibrazione
    "misure_attuative_vib_rum": "Certamente si considerato l’utilizzo di attrezzature elettriche portatili. Vi è dunque trasmissione ossea delle vibrazioni e del rumore all’orecchio medio. Si faccia riferimento alla valutazione del rischio chimico.",
    "effetti_indesiderati": "Si",
    "misure_attuative_effetti_indesiderati": "Nelle zone/postazioni di lavoro è possibile che gli addetti possano incorrere in tali situazioni. Si consiglia pertanto di utilizzare D.P.I. con grado di protezione SNR come prescritto dalla presente relazione e l’adozione di sistemi alternativi quali segnali oto-acustici.",
}

# Frasi della tabella "Metodo adottato" (capitolo 4). Il codice accende solo quelle
# corrispondenti alle fonti effettivamente usate, le altre diventano '/'.
FRASI_METODO = {
    "banche_dati": "Sono stati acquisiti i dati dei costruttori e/o banche dati.",
    "misure":      "Sono state eseguite le misurazioni degli attrezzi",
}
TESTO_METODO_ASSENTE = '/'

# Frasi del capitolo 16 "Osservazioni e raccomandazioni": ne viene scelta una sola,
# in base a quali gruppi superano il valore d'azione giornaliero.
FRASI_SUPERAMENTO = {
    "no_superamento": "Dai risultati non emerge il superamento del valore d’azione giornaliero per HAV e WBV.",
    "si_superamento": "Dai risultati emerge il superamento del valore d’azione giornaliero per HAV e WBV. Si riportano di seguito i soli valori superati:",
    "superamento_hav": "Dai risultati emerge il superamento del valore d’azione giornaliero per HAV",
    "superamento_wbv": "Dai risultati emerge il superamento del valore d’azione giornaliero per WBV",
}

TITOLO_HAV_SUPERAMENTO = ("Di seguito sono riportati i soli valori di esposizione HAV "
                          "che hanno superato il limite giornaliero di legge:")
TITOLO_WBV_SUPERAMENTO = ("Di seguito sono riportati i soli valori di esposizione WBV "
                          "che hanno superato il limite giornaliero di legge:")

# Colore del testo della classe di rischio: sul blu e sul rosso serve il bianco.
COLORE_FONT_CLASSE = {
    config.CLASSE_BASSA: '000000',
    config.CLASSE_MEDIA: 'FFFFFF',
    config.CLASSE_ALTA:  'FFFFFF',
}


# ==========================================================================
# SEZIONE 2 - FUNZIONI DI CARICAMENTO AUTOMATICO DAGLI EXCEL
# ==========================================================================

def formatta_numero(valore, decimali=par.DECIMALI):
    '''
    Formatta un valore numerico per la scrittura nel documento. I valori non numerici
    (o vuoti) vengono restituiti come stringa senza modifiche.
    '''
    if not _valido(valore):
        return ''
    try:
        return f'{float(valore):.{decimali}f}'
    except (TypeError, ValueError):
        return _testo(valore)


# --------------------------------------------------------------------------
def carica_metodo():
    '''
    Tabella "Metodo adottato" (capitolo 4): per HAV e per WBV dice se si e' partiti
    da misure dirette, da banche dati/costruttori o da entrambe.

    Le misure si cercano nei fogli HAV e WBV di misureVIB.xlsx (il file prodotto dal
    calcolo: se un foglio e' vuoto quel tipo di vibrazione non e' stato misurato);
    i dati di banca dati nella colonna Tipo di datiCostr.xlsx.

    OUTPUT:
        <dict> con le chiavi hav_misure, hav_banche_dati, wbv_misure, wbv_banche_dati
    '''
    misurati = leggi_tipi_misurati()

    df_costr = files.leggi_dati_costruttori(FILE_DATI_COSTR)
    da_banche = set(df_costr['Tipo']) if not df_costr.empty else set()

    metodo = {}
    for tipo in ('HAV', 'WBV'):
        prefisso = tipo.lower()
        metodo[f'{prefisso}_misure'] = (FRASI_METODO['misure'] if tipo in misurati
                                        else TESTO_METODO_ASSENTE)
        metodo[f'{prefisso}_banche_dati'] = (FRASI_METODO['banche_dati'] if tipo in da_banche
                                             else TESTO_METODO_ASSENTE)
    return metodo


def leggi_tipi_misurati():
    '''
    Tipi di vibrazione effettivamente misurati, letti dai fogli HAV e WBV di
    misureVIB.xlsx: un foglio senza righe di dati significa nessuna misura di quel tipo.

    OUTPUT:
        <set> sottoinsieme di {'HAV', 'WBV'}
    '''
    import openpyxl

    if not path.isfile(FILE_MISURE_VIB):
        print(f'ATTENZIONE: {FILE_MISURE_VIB} non trovato, '
              f'la tabella del metodo adottato resta vuota')
        return set()

    workbook = openpyxl.load_workbook(FILE_MISURE_VIB, data_only=True)
    misurati = set()

    for tipo, foglio, colonne in (('HAV', config.FOGLIO_HAV, config.OUT_HAV),
                                  ('WBV', config.FOGLIO_WBV, config.OUT_WBV)):
        if foglio not in workbook.sheetnames:
            continue
        ws = workbook[foglio]
        for riga in range(config.RIGA_INIZIO_MISURE_VIB, ws.max_row + 1):
            if _testo(ws.cell(row=riga, column=colonne['ID']).value) != '':
                misurati.add(tipo)
                break

    return misurati


# --------------------------------------------------------------------------
def carica_foto(documento):
    '''
    Costruisce la tabella delle immagini degli strumenti misurati (capitolo 5.1),
    impaginandole a due per riga.

    Per ogni misura di misureHAV.xlsx e misureWBV.xlsx con la colonna "foto"
    valorizzata si cerca in DIR_FOTO il file che contiene quel numero (di solito
    IMG_<numero>.jpg); la didascalia e' la concatenazione di categoria, marca e
    modello dello strumento. La cella puo' contenere piu' numeri (es. "453-454"):
    in quel caso si inserisce una foto per ciascuno, con la stessa didascalia.

    OUTPUT:
        <list> di dizionari {img1, didascalia1, img2, didascalia2}; le voci della
        seconda colonna sono '' quando le foto sono in numero dispari.
    '''
    elenco_foto = elenco_immagini()

    voci = []
    for percorso, tipo in ((FILE_MISURE_HAV, 'HAV'), (FILE_MISURE_WBV, 'WBV')):
        df = files.leggi_misure(percorso, tipo)
        if df.empty:
            continue

        for _, misura in df.iterrows():
            numeri = re.findall(r'\d+', _testo(misura['foto']))
            if not numeri:
                continue

            didascalia = ' '.join(parte for parte in (misura['Categoria'], misura['Marca'],
                                                      misura['Modello'])
                                  if parte and parte != config.TESTO_DATO_ASSENTE)

            for numero in numeri:
                immagine = elenco_foto.get(numero)
                if immagine is None:
                    print(f'ATTENZIONE: foto {numero} della misura {misura["ID"]} '
                          f'non trovata in {DIR_FOTO}')
                    continue

                voci.append({
                    'img': InlineImage(documento, immagine, width=Mm(LARGHEZZA_FOTO_MM)),
                    'cap': didascalia,
                })

    righe = []
    for indice in range(0, len(voci), 2):
        coppia = voci[indice:indice + 2]
        righe.append({
            'img1': coppia[0]['img'],
            'didascalia1': coppia[0]['cap'],
            'img2': coppia[1]['img'] if len(coppia) > 1 else '',
            'didascalia2': coppia[1]['cap'] if len(coppia) > 1 else '',
        })
    return righe


def elenco_immagini():
    '''
    Indice delle immagini presenti in DIR_FOTO: numero della foto -> percorso del file.
    Il numero e' la prima sequenza di cifre del nome (IMG_3350.jpg -> '3350'), senza
    zeri iniziali significativi, cosi' come lo scrive la colonna "foto" dell'excel.

    OUTPUT:
        <dict> {numero (str): percorso (str)}
    '''
    if not path.isdir(DIR_FOTO):
        print(f'ATTENZIONE: cartella delle foto non trovata, capitolo 5.1 vuoto '
              f'-> {DIR_FOTO}')
        return {}

    indice = {}
    for nome in sorted(listdir(DIR_FOTO)):
        radice, estensione = path.splitext(nome)
        if estensione.lower() not in ESTENSIONI_FOTO:
            continue
        cifre = re.search(r'\d+', radice)
        if cifre is None:
            continue
        # sia '0450' che '450': la colonna foto puo' contenere l'uno o l'altro
        for chiave in {cifre.group(0), cifre.group(0).lstrip('0') or '0'}:
            indice.setdefault(chiave, path.join(DIR_FOTO, nome))

    return indice


# --------------------------------------------------------------------------
def carica_mansioni():
    '''
    Elenco dei gruppi omogenei esposti a vibrazioni (capitolo 9), letto dal foglio
    Scheda_mansioni di scheda_gruppi_dpi.xlsx: entrano solo i gruppi che hanno almeno
    un ID misura nella colonna HAV o nella colonna WBV.

    OUTPUT:
        <list> di dizionari {"ID": <numero scheda>, "Mansione": <descrizione>}
    '''
    df = files.leggi_scheda_gruppi(FILE_SCHEDA_GRUPPI)
    esposti = df[(df[config.COL_HAV] != '') | (df[config.COL_WBV] != '')]
    esposti = esposti.drop_duplicates(subset=[config.COL_ID_GROM], keep='first')

    return [{"ID": _testo(riga[config.COL_ID_GROM]),
             "Mansione": _testo(riga[config.COL_DESCR_GROM])}
            for _, riga in esposti.iterrows()]


# --------------------------------------------------------------------------
def carica_banche():
    '''
    Tabella dei dati provenienti da banche dati o dai costruttori (capitolo 11),
    letta da datiCostr.xlsx.

    I tempi massimi di esposizione non sono presenti nel file (nell'originale sono
    formule) e vengono ricalcolati con la stessa formula dei fogli di calcolo, sul
    valore di calcolo e sulle soglie del tipo di vibrazione.

    OUTPUT:
        <list> di dizionari con le chiavi attese dal template word.
    '''
    df = files.leggi_dati_costruttori(FILE_DATI_COSTR)
    if df.empty:
        return []

    righe = []
    for _, dato in df.iterrows():
        if dato['Tipo'] == 'HAV':
            limite, azione = par.MAX_LIMIT_HAV, par.MAX_ACTION_HAV
        elif dato['Tipo'] == 'WBV':
            limite, azione = par.MAX_LIMIT_WBV, par.MAX_ACTION_WBV
        else:
            limite = azione = None

        valore = dato['Valore di calcolo']
        righe.append({
            "ID":        dato['ID'],
            "categoria": dato['Categoria'] or config.TESTO_DATO_ASSENTE,
            "marca":     dato['Marca'] or config.TESTO_DATO_ASSENTE,
            "modello":   dato['Modello'] or config.TESTO_DATO_ASSENTE,
            "hav":       formatta_numero(dato['HAV']),
            "wbv":       formatta_numero(dato['WBV']),
            "k":         formatta_numero(dato['K']),
            "calcolo":   formatta_numero(valore),
            "tlim":      formatta_numero(_tempo_massimo(valore, limite, par.T0), decimali=0)
                         if limite is not None else '',
            "taz":       formatta_numero(_tempo_massimo(valore, azione, par.T0), decimali=0)
                         if azione is not None else '',
        })
    return righe


# --------------------------------------------------------------------------
def leggi_VR_VIB():
    '''
    Legge VR_VIB.xlsx (una scheda per gruppo omogeneo) e ne estrae, separatamente per
    HAV e WBV, i valori del blocco "VALUTAZIONE SU BASE GIORNALIERA".

    La riga del blocco non e' fissa (la tabella delle misure viene ridimensionata per
    ogni scheda): la si trova cercando il titolo del blocco e ci si sposta poi con gli
    offset di config.py. I valori sono scritti da excel_vib.py come numeri e non come
    formule, quindi la rilettura e' sempre affidabile.

    OUTPUT:
        <dict> {'HAV': [...], 'WBV': [...]} con una voce per ogni gruppo esposto a
        quel tipo di vibrazione: {id, mansione, a8, ua8, a8max, classe, colore,
        a8_valore}. Le voci sono gia' pronte per il template ({{r X.a8}} e
        {% cellbg X.colore %}); a8_valore conserva il numero per i confronti.
    '''
    import openpyxl

    if not path.isfile(FILE_VR_VIB):
        raise FileNotFoundError(
            f"File non trovato: '{FILE_VR_VIB}'\n"
            f"Lancia prima main.py per produrre {config.NOME_VR_VIB}.")

    workbook = openpyxl.load_workbook(FILE_VR_VIB, data_only=True)
    tabelle = {'HAV': [], 'WBV': []}

    for nome_foglio in workbook.sheetnames:
        if not nome_foglio.startswith(config.PREFISSO_SCHEDA):
            continue
        ws = workbook[nome_foglio]

        intestazione = {chiave: _testo(ws.cell(row=riga,
                                               column=config.COL_VALORE_INTESTAZIONE_VR).value)
                        for riga, chiave in config.RIGHE_INTESTAZIONE_VR.items()}
        riga_titolo = riga_valutazione(ws, nome_foglio)
        riga_a8 = riga_titolo - config.OFFSET_RIGA_TITOLO_VALUT + config.OFFSET_RIGA_A8
        riga_ua8 = riga_titolo - config.OFFSET_RIGA_TITOLO_VALUT + config.OFFSET_RIGA_UA8
        riga_classe = riga_titolo - config.OFFSET_RIGA_TITOLO_VALUT + config.OFFSET_RIGA_CLASSE

        for tipo, col_a8, col_ua8, col_a8max, col_classe in (
                ('HAV', config.COL_A8_HAV, config.COL_UA8_HAV,
                 config.COL_A8MAX_HAV, config.COL_CLASSE_HAV),
                ('WBV', config.COL_A8_WBV, config.COL_UA8_WBV,
                 config.COL_A8MAX_WBV, config.COL_CLASSE_WBV)):

            a8 = ws.cell(row=riga_a8, column=col_a8).value
            if not _valido(a8):
                continue    # gruppo non esposto a questo tipo di vibrazione

            classe = _testo(ws.cell(row=riga_classe, column=col_classe).value)
            a8max = ws.cell(row=riga_a8, column=col_a8max).value

            tabelle[tipo].append({
                "id":        intestazione.get('ID_GrOm', ''),
                "mansione":  intestazione.get('Descrizione_GrOm', ''),
                "a8":        RichText(formatta_numero(a8),
                                      color=COLORE_FONT_CLASSE.get(classe, '000000'),
                                      bold=True),
                "ua8":       formatta_numero(ws.cell(row=riga_ua8, column=col_ua8).value,
                                             decimali=par.DECIMALI_INCERTEZZE),
                "a8max":     formatta_numero(a8max),
                "classe":    classe,
                "colore":    config.COLORE_CLASSE.get(classe, 'FFFFFF'),
                "a8max_valore": a8max,
            })

    return tabelle


def riga_valutazione(ws, nome_foglio):
    '''
    Riga del titolo "VALUTAZIONE SU BASE GIORNALIERA" in una scheda di VR_VIB.xlsx:
    e' l'ancora da cui si raggiungono, con gli offset di config.py, i valori di A(8) e
    la classe di rischio.
    '''
    titolo = config.ETICHETTE_BLOCCHI_VR[config.OFFSET_RIGA_TITOLO_VALUT][config.COL_CLASSE_HAV]

    for riga in range(1, ws.max_row + 1):
        if _testo(ws.cell(row=riga, column=config.COL_CLASSE_HAV).value) == titolo:
            return riga

    raise RuntimeError(f"Blocco '{titolo}' non trovato nel foglio '{nome_foglio}' di "
                       f"{config.NOME_VR_VIB}: layout del file inatteso")


# --------------------------------------------------------------------------
def filtra_per_classe(righe, classe):
    '''Sottoinsieme delle righe di esposizione appartenenti a una classe di rischio.'''
    return [riga for riga in righe if riga['classe'] == classe]


def carica_superamento(tabelle):
    '''
    Frase del capitolo 16: si considera superato il valore d'azione giornaliero quando
    A(8)MAX raggiunge la soglia della classe media (parameters.py, SOGLIA_MEDIA_HAV e
    SOGLIA_MEDIA_WBV), cioe' per i gruppi in classe media o alta.

    OUTPUT:
        <str> una delle frasi di FRASI_SUPERAMENTO
    '''
    superato = {}
    for tipo, soglia in (('HAV', par.SOGLIA_MEDIA_HAV), ('WBV', par.SOGLIA_MEDIA_WBV)):
        superato[tipo] = any(_valido(riga['a8max_valore']) and riga['a8max_valore'] >= soglia
                             for riga in tabelle[tipo])

    if superato['HAV'] and superato['WBV']:
        return FRASI_SUPERAMENTO['si_superamento']
    if superato['HAV']:
        return FRASI_SUPERAMENTO['superamento_hav']
    if superato['WBV']:
        return FRASI_SUPERAMENTO['superamento_wbv']
    return FRASI_SUPERAMENTO['no_superamento']


# --------------------------------------------------------------------------
def logo_inline(template):
    '''
    Logo aziendale come immagine da inserire nel documento. InlineImage e' legata al
    template che la ospita, quindi ne va creata una per ogni documento renderizzato.
    Se il file non esiste il logo viene lasciato vuoto invece di bloccare la scrittura.
    '''
    if not path.isfile(LOGO_AZIENDA):
        print(f'ATTENZIONE: logo non trovato, campo lasciato vuoto -> {LOGO_AZIENDA}')
        return ''

    return InlineImage(template, LOGO_AZIENDA, width=Mm(LARGHEZZA_LOGO_MM))


def costruisci_frontespizio(documento, file_frontespizio, contesto):
    '''
    Renderizza il frontespizio scelto come documento a se' stante e lo restituisce come
    sottodocumento da inserire nel template principale.

    Il render va fatto in due passate: docxtpl inserisce il sottodocumento cosi' com'e',
    senza rielaborarne i tag Jinja, quindi le variabili del frontespizio vanno risolte
    prima. Il passaggio intermedio resta in memoria: DocxTemplate.save() accetta un
    file-like, e new_subdoc() passa il suo argomento a docx.Document(), che pure lo
    accetta, quindi non serve scrivere nessun file di appoggio su disco.
    '''
    if not path.isfile(file_frontespizio):
        from glob import glob
        disponibili = sorted(path.basename(f) for f in glob(path.join(DIR_FRONTESPIZI, '*.docx')))
        raise FileNotFoundError(f'Frontespizio non trovato: {file_frontespizio}\n'
                                f'Frontespizi disponibili in {DIR_FRONTESPIZI}: {disponibili}')

    template_frontespizio = DocxTemplate(file_frontespizio)
    contesto_frontespizio = dict(contesto)
    # L'immagine e' legata al documento che la ospita: ne serve una per ogni template.
    contesto_frontespizio['img_logo_azienda'] = logo_inline(template_frontespizio)
    template_frontespizio.render(contesto_frontespizio)

    frontespizio_reso = io.BytesIO()
    template_frontespizio.save(frontespizio_reso)
    frontespizio_reso.seek(0)

    return documento.new_subdoc(frontespizio_reso)


# Attributi XML che puntano a una relazione della parte (immagini, collegamenti)
ATTRIBUTI_RELAZIONE = (qn('r:embed'), qn('r:id'), qn('r:link'))


def _parte_riferita(template, sezione, quale, tipo):
    '''
    Parte header/footer della sezione del tipo indicato (WD_HEADER_FOOTER), o None se la
    sezione non ha quel riferimento. Risolta passando dalle relazioni del documento e non
    da sezione.header/first_page_header: dopo il render docxtpl sostituisce le parti nelle
    relazioni, ma python-docx continua a restituire quelle originali non renderizzate.
    '''
    sectPr = sezione._sectPr
    riferimento = (sectPr.get_headerReference(tipo) if quale == 'header'
                   else sectPr.get_footerReference(tipo))
    if riferimento is None:
        return None
    return template.docx.part.rels[riferimento.rId].target_part


def _parte_visibile(template, sezione, quale):
    '''Header/footer che si vede sulla prima pagina della sezione, o None.'''
    tipo = (WD_HEADER_FOOTER.FIRST_PAGE if sezione.different_first_page_header_footer
            else WD_HEADER_FOOTER.PRIMARY)
    return _parte_riferita(template, sezione, quale, tipo)


def _copia_parte(sorgente, destinazione):
    '''Sostituisce il contenuto della parte destinazione con quello di sorgente (None = vuoto).'''
    elemento = destinazione.element
    for figlio in list(elemento):
        elemento.remove(figlio)
    if sorgente is None:
        elemento.append(OxmlElement('w:p'))
        return
    for figlio in sorgente.element:
        nuovo = copy.deepcopy(figlio)
        # immagini e link dell'intestazione: la relazione va ricreata nella parte di arrivo
        for nodo in nuovo.iter():
            for attributo in ATTRIBUTI_RELAZIONE:
                rid = nodo.get(attributo)
                if not rid:
                    continue
                rel = sorgente.rels[rid]
                if rel.is_external:
                    nuovo_rid = destinazione.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    nuovo_rid = destinazione.relate_to(rel.target_part, rel.reltype)
                nodo.set(attributo, nuovo_rid)
        elemento.append(nuovo)


def applica_intestazioni_frontespizio(documento, file_frontespizio, contesto):
    '''
    Porta nella prima sezione del documento (gia' renderizzato) intestazione e
    pie' di pagina della pagina del frontespizio: docxtpl inserisce il
    sottodocumento senza sezione, quindi la prima pagina userebbe quelli del
    modello. Se il frontespizio non li ha, restano vuoti.
    '''
    template_frontespizio = DocxTemplate(file_frontespizio)
    contesto_frontespizio = dict(contesto)
    contesto_frontespizio.pop('frontespizio', None)
    contesto_frontespizio['img_logo_azienda'] = logo_inline(template_frontespizio)
    template_frontespizio.render(contesto_frontespizio)

    # Non get_docx(): dopo il render ricarica il template da disco e butta via il risultato.
    sorgente = template_frontespizio.docx.sections[0]
    prima = documento.docx.sections[0]
    prima.different_first_page_header_footer = True
    for quale, intestazione in (('header', prima.first_page_header),
                                ('footer', prima.first_page_footer)):
        intestazione.is_linked_to_previous = False   # crea parte e riferimento se mancano
        destinazione = _parte_riferita(documento, prima, quale, WD_HEADER_FOOTER.FIRST_PAGE)
        _copia_parte(_parte_visibile(template_frontespizio, sorgente, quale), destinazione)


# ==========================================================================
# SEZIONE 3 - COSTRUZIONE DEI CONTEXT AUTOMATICI
# ==========================================================================
def main():
    doc = DocxTemplate(DOCUMENTO_WORD_TEMPLATE)

    tabelle = leggi_VR_VIB()
    hav_medio = filtra_per_classe(tabelle['HAV'], config.CLASSE_MEDIA)
    wbv_medio = filtra_per_classe(tabelle['WBV'], config.CLASSE_MEDIA)
    mansioni = carica_mansioni()
    righe_immagini = carica_foto(doc)

    context_metodo = carica_metodo()

    foto = {"img_misure": righe_immagini}

    context_tabella_mansioni = {"tabella_mansioni": mansioni}

    context_tabella_banca_dati = {"banche": carica_banche()}

    context_tabella_wbv = {"tabella_wbv": tabelle['WBV']}
    context_tabella_hav = {"tabella_hav": tabelle['HAV']}

    context_superamento = {"superamento": carica_superamento(tabelle)}

    # Nel capitolo 16 compaiono i soli gruppi in classe di rischio media; se non ce ne
    # sono, titolo e tabella vengono tolti dal documento.
    context_tabella_hav_medio = {
        "hav_superato": bool(hav_medio),
        "titolo_hav_superamento": TITOLO_HAV_SUPERAMENTO,
        "hav_medio": hav_medio,
    }
    context_tabella_wbv_medio = {
        "wbv_superato": bool(wbv_medio),
        "titolo_wbv_superamento": TITOLO_WBV_SUPERAMENTO,
        "wbv_medio": wbv_medio,
    }

    # Il template inserisce le date dei rilievi a meta' frase: serve una stringa,
    # non una lista.
    contesto_base = dict(context)
    contesto_base["date_misurazione"] = ', '.join(data for data in context["date_misurazione"]
                                                  if data.strip())

    # Unione di tutti i dizionari
    context_completo = (contesto_base | context_metodo | foto |
                        context_tabella_mansioni | context_tabella_banca_dati |
                        context_tabella_wbv | context_tabella_hav |
                        context_superamento | context_tabella_hav_medio |
                        context_tabella_wbv_medio)

    context_completo["frontespizio"] = costruisci_frontespizio(
        doc, path.join(DIR_FRONTESPIZI, FRONTESPIZIO), context_completo)
    context_completo["img_logo_azienda"] = logo_inline(doc)

    # ======================================================================
    # SEZIONE 4 - SCRITTURA DEL DOCUMENTO
    # ======================================================================
    doc.render(context_completo)
    # Dopo il render: le parti copiate non devono essere rielaborate da docxtpl.
    applica_intestazioni_frontespizio(
        doc, path.join(DIR_FRONTESPIZI, FRONTESPIZIO), context_completo)
    doc.save(OUTPUT_DOCUMENT)

    print(f'\nDocx scritto: {OUTPUT_DOCUMENT}')
    print(f'  frontespizio        : {FRONTESPIZIO}')
    print(f'  metodo adottato     : ' +
          ', '.join(f'{chiave}={"si" if valore != TESTO_METODO_ASSENTE else "/"}'
                    for chiave, valore in context_metodo.items()))
    print(f'  foto strumenti      : {sum(1 for r in righe_immagini for k in ("img1", "img2") if r[k] != "")} '
          f'({len(righe_immagini)} righe)')
    print(f'  mansioni esposte    : {len(mansioni)}')
    print(f'  dati banche dati    : {len(context_tabella_banca_dati["banche"])}')
    print(f'  gruppi HAV / WBV    : {len(tabelle["HAV"])} / {len(tabelle["WBV"])} '
          f'(classe media: {len(hav_medio)} / {len(wbv_medio)})')
    print(f'  superamento         : {context_superamento["superamento"]}')


if __name__ == '__main__':
    main()
