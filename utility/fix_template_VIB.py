#! /opt/anaconda3/bin/python3

# Correzione del template docx della relazione Vibrazioni.
#
# Il modello originale (Modello_VIB.docx) contiene errori di sintassi Jinja che ne
# impediscono il render con docxtpl ({% tr %} con lo spazio, {{% if %}} con i
# delimitatori sbagliati, typo vari). Questo script legge l'originale, applica le
# correzioni e salva una COPIA corretta in strutture/, lasciando intatto il file di
# partenza.
#
# In piu' estrae la copertina in un file a se' stante dentro la cartella dei
# frontespizi e la sostituisce nel template con il segnaposto {{p frontespizio }},
# esattamente come fa fix_template_RUM.py per la relazione rumore.

import copy
import re
import shutil
from os import makedirs, path

import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


# VARIABILI GLOBALI E COSE DA IMPORTARE ============
DIR_MODELLI        = '/Users/theo/Desktop/P.IVA/Aziende/Ermes/Modelli/docx'
TEMPLATE_ORIGINALE = DIR_MODELLI + '/Modello_VIB.docx'
DIR_STRUTTURE      = DIR_MODELLI + '/strutture'
TEMPLATE_CORRETTO  = DIR_STRUTTURE + '/Modello_VIB.docx'
DIR_FRONTESPIZI    = DIR_MODELLI + '/frontespizi/VIB'
FRONTESPIZIO_BASE  = 'frontespizio_Relyon_VIB.docx'

# Elementi del corpo che compongono la copertina: la sola tabella. Il paragrafo
# successivo contiene l'interruzione di pagina e resta nel template.
N_ELEMENTI_FRONTESPIZIO = 1

# Sostituzioni a livello di PARAGRAFO (non di singolo <w:t>): nel modello i tag sono
# spezzati su piu' run, quindi il confronto si fa sul testo completo del paragrafo e
# il paragrafo viene riscritto in un run solo.
#
#   {% tr ... %}      -> docxtpl vuole il prefisso attaccato: {%tr ... %}
#   {{% if ... %}}    -> delimitatori sbagliati, e endif non prende argomenti;
#                        il prefisso p elimina il paragrafo contenitore
#   imh2 / enfif      -> refusi
#   {{data_stampa }}  -> chiave inesistente, come in Modello_RUM.docx si usa la data
#                        di emissione
SOSTITUZIONI_PARAGRAFO = {
    '{% tr for img in img_misure %}':        '{%tr for img in img_misure %}',
    '{% tr endfor %}':                       '{%tr endfor %}',
    '{% if img.img2 %}{{img.imh2}}{% enfif %}': '{{img.img2}}',
    '{{% if hav_superato %}}':               '{%p if hav_superato %}',
    '{{% endif hav_superato %}}':            '{%p endif %}',
    '{{% if wbv_superato %}}':               '{%p if wbv_superato %}',
    '{{% endif wbv_superato %}}':            '{%p endif %}',
    '{{data_stampa }}':                      '{{data_emissione}}',
}

# Tabelle in cui la cella A(8) va colorata con la classe di rischio: nome della
# raccolta iterata dal {%tr for ... %} e indice (0-based) della colonna A(8).
TABELLE_A8 = {
    'tabella_hav': 2,
    'tabella_wbv': 2,
    'hav_medio':   2,
    'wbv_medio':   2,
}

RE_LOOP = re.compile(r'{%tr\s+for\s+(\w+)\s+in\s+(\w+)\s*%}')


# ===============================================
def testo_paragrafo(paragrafo):
    '''Testo completo di un paragrafo, ricomposto da tutti i suoi <w:t>.'''
    return ''.join(nodo.text or '' for nodo in paragrafo._p.iter(qn('w:t')))


def celle_uniche(riga):
    '''
    Restituisce le celle di una riga saltando i duplicati generati dalle celle unite
    (python-docx ripete lo stesso <w:tc> per ogni colonna coperta da un gridSpan).
    '''
    viste, uniche = set(), []
    for cella in riga.cells:
        if id(cella._tc) in viste:
            continue
        viste.add(id(cella._tc))
        uniche.append(cella)
    return uniche


def rpr_modello(contenitore):
    '''
    Copia delle proprieta' di formattazione (rPr) del primo run, da riapplicare al run
    che contiene il tag Jinja per non perdere font e dimensioni.
    '''
    for run in contenitore._p.iter(qn('w:r')) if isinstance(contenitore, Paragraph) \
            else contenitore._tc.iter(qn('w:r')):
        rpr = run.find(qn('w:rPr'))
        if rpr is not None:
            return copy.deepcopy(rpr)
    return None


def imposta_testo_paragrafo(paragrafo, testo, rpr=None):
    '''
    Svuota il paragrafo e ci scrive `testo` in un unico run, mantenendo pPr e la
    formattazione del primo run originale.
    '''
    if rpr is None:
        rpr = rpr_modello(paragrafo)

    for figlio in list(paragrafo._p):
        if figlio.tag != qn('w:pPr'):
            paragrafo._p.remove(figlio)

    run = paragrafo.add_run(testo)
    if rpr is not None:
        run._r.insert(0, copy.deepcopy(rpr))
    return run


def imposta_testo_cella(cella, testo):
    '''
    Svuota la cella e ci scrive `testo` in un unico run nel primo paragrafo,
    mantenendo la formattazione originale.
    '''
    rpr = rpr_modello(cella)

    for paragrafo in cella.paragraphs[1:]:
        paragrafo._p.getparent().remove(paragrafo._p)

    return imposta_testo_paragrafo(cella.paragraphs[0], testo, rpr)


def correggi_paragrafi(documento):
    '''
    Applica SOSTITUZIONI_PARAGRAFO a tutti i paragrafi del corpo, tabelle comprese.
    '''
    conteggi = {vecchio: 0 for vecchio in SOSTITUZIONI_PARAGRAFO}

    for elemento in documento.element.body.iter(qn('w:p')):
        paragrafo = Paragraph(elemento, documento)
        testo = testo_paragrafo(paragrafo).strip()
        if testo in SOSTITUZIONI_PARAGRAFO:
            imposta_testo_paragrafo(paragrafo, SOSTITUZIONI_PARAGRAFO[testo])
            conteggi[testo] += 1

    for vecchio, nuovo in SOSTITUZIONI_PARAGRAFO.items():
        if conteggi[vecchio] == 0:
            raise RuntimeError(f'Testo da correggere non trovato nel modello: {vecchio}')
        print(f'  [paragrafi] {vecchio} -> {nuovo}: {conteggi[vecchio]} sostituzioni')


def aggiungi_cellbg(documento):
    '''
    Aggiunge {% cellbg <var>.colore %} nella cella A(8) delle tabelle di esposizione,
    cosi' che write_docx_vib.py possa colorarla con la classe di rischio, e passa il
    valore come {{r <var>.a8}} (RichText, per il colore del testo).

    La tabella e la variabile del ciclo si riconoscono dalla riga che contiene il
    {%tr for ... %}: la riga dati e' quella immediatamente successiva.
    '''
    trovate = {nome: 0 for nome in TABELLE_A8}

    for tabella in documento.tables:
        for indice, riga in enumerate(tabella.rows[:-1]):
            celle = celle_uniche(riga)
            if not celle:
                continue
            corrispondenza = RE_LOOP.search(celle[0].text.strip())
            if corrispondenza is None:
                continue

            variabile, raccolta = corrispondenza.groups()
            if raccolta not in TABELLE_A8:
                continue

            celle_dati = celle_uniche(tabella.rows[indice + 1])
            colonna = TABELLE_A8[raccolta]
            if len(celle_dati) <= colonna:
                raise RuntimeError(f'Riga dati di {raccolta} con meno di '
                                   f'{colonna + 1} colonne')

            imposta_testo_cella(celle_dati[colonna],
                                '{%% cellbg %s.colore %%}{{r %s.a8}}' % (variabile, variabile))
            trovate[raccolta] += 1

    for nome, numero in trovate.items():
        if numero == 0:
            raise RuntimeError(f'Tabella con loop "{nome}" non trovata nel modello')
        print(f'  [cellbg] {nome}: colorata la cella A(8) in {numero} tabelle')


def estrai_frontespizio(originale, destinazione):
    '''
    Salva la copertina del modello come documento autonomo. Si parte da una copia del
    file completo e si cancella tutto il resto del corpo: cosi' immagini, stili e
    relazioni della copertina restano validi senza doverli ricostruire.
    '''
    makedirs(path.dirname(destinazione), exist_ok=True)
    shutil.copy(originale, destinazione)

    documento = docx.Document(destinazione)
    corpo = documento.element.body
    figli = list(corpo.iterchildren())
    da_tenere = {id(figlio) for figlio in figli[:N_ELEMENTI_FRONTESPIZIO]}

    for figlio in figli:
        if id(figlio) not in da_tenere and figlio.tag != qn('w:sectPr'):
            corpo.remove(figlio)

    documento.save(destinazione)
    print(f'  [frontespizio] copertina estratta in {destinazione}')


def sostituisci_frontespizio_con_segnaposto(documento):
    '''
    Toglie la copertina dal template e ci mette al suo posto {{p frontespizio }}.
    Il prefisso "p" dice a docxtpl di rimuovere il paragrafo contenitore, cosi' il
    contenuto del sottodocumento (tabelle comprese) viene inserito direttamente nel
    corpo e non dentro un <w:t>, che produrrebbe un docx non valido.

    Il paragrafo segnaposto e' una copia di quello che segue la copertina (contiene
    l'interruzione di pagina): se ne ripuliscono i run e ci si scrive il tag.
    '''
    corpo = documento.element.body
    figli = list(corpo.iterchildren())

    contenitore = copy.deepcopy(figli[N_ELEMENTI_FRONTESPIZIO])
    figli[0].addprevious(contenitore)

    paragrafo = Paragraph(contenitore, documento)
    for figlio in list(paragrafo._p):
        if figlio.tag != qn('w:pPr'):
            paragrafo._p.remove(figlio)
    paragrafo.add_run('{{p frontespizio }}')

    for figlio in figli[:N_ELEMENTI_FRONTESPIZIO]:
        corpo.remove(figlio)

    print('  [frontespizio] segnaposto {{p frontespizio }} inserito nel template')


def main():
    print(f'Modello di partenza: {TEMPLATE_ORIGINALE}')

    estrai_frontespizio(TEMPLATE_ORIGINALE, path.join(DIR_FRONTESPIZI, FRONTESPIZIO_BASE))

    documento = docx.Document(TEMPLATE_ORIGINALE)
    correggi_paragrafi(documento)
    aggiungi_cellbg(documento)
    sostituisci_frontespizio_con_segnaposto(documento)

    makedirs(DIR_STRUTTURE, exist_ok=True)
    documento.save(TEMPLATE_CORRETTO)

    # Verifica finale: se il template non compila, docxtpl solleva TemplateSyntaxError
    from docxtpl import DocxTemplate
    variabili = DocxTemplate(TEMPLATE_CORRETTO).get_undeclared_template_variables()
    print(f'\nTemplate corretto salvato in: {TEMPLATE_CORRETTO}')
    print(f'Compilazione Jinja OK. Variabili attese ({len(variabili)}):')
    for nome in sorted(variabili):
        print(f'  - {nome}')


if __name__ == '__main__':
    main()
