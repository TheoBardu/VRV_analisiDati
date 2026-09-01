# Questo codice esegue la scrittura del documento word per la relazione dei rischi sulle vibrazioni

context = {
    # Compila i campi vuoti
    "nome_azienda": "",
    "indirizzo_azienda": "vicolo malvasia 980 (FC)",
    "data_emissione": "16/03/2026",
    "revisione": "rev.01",
    "data_scadenza": "16/03/2030",
    "img_logo_azienda": "",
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

context_metodo = {
    "wbv_banche_dati": "Sono stati acquisiti i dati dei costruttori e/o banche dati.",
    "wbv_misure": "Sono state eseguite le misurazioni degli attrezzi",
    "hav_banche_dati": "Sono stati acquisiti i dati dei costruttori e/o banche dati.",
    "hav_misure": "Sono state eseguite le misurazioni degli attrezzi"
}

#questo è il dizionario per inserire le immagini e le relative didascalie nella tabella delle misurazioni
foto = {
    "img_misure":[
    {"img": InlineImage(doc, "yale_erp20vt.jpg", width=Mm(72)), "cap": "Carrello elevatore elettrico YALE ERP20VT"},
    {"img": InlineImage(doc, "yale_erc25atf.jpg", width=Mm(72)), "cap": "Carrello elevatore elettrico YALE ERC25ATF"},
    {"img": InlineImage(doc, "yale_pm20x.jpg", width=Mm(72)),   "cap": "Transpallet elettrico uomo a bordo YALE PM20X"},
    {"img": InlineImage(doc, "yale_erp20vt_2.jpg", width=Mm(72)), "cap": "Carrello elevatore elettrico YALE ERP20VT MWB E2380"},
    {"img": InlineImage(doc, "iveco_stralis.jpg", width=Mm(72)), "cap": "Autocarro IVECO STRALIS 350 FRANCO"},
    ]
}
# questo è il ciclo per inserire a due colonne le foto nella tabella delle misure
righe_immagini = []
for i in range(0, len(foto), 2):
    coppia = foto[i:i + 2]
    righe_immagini.append({
        "img1": coppia[0]["img"],
        "didascalia1": coppia[0]["cap"],
        "img2": coppia[1]["img"] if len(coppia) > 1 else None,
        "didascalia2": coppia[1]["cap"] if len(coppia) > 1 else None,
    })

#qui ci va la tabella mansioni, presa automaticamente da scheda_gruppi_dpi.xlsx
context_tabella_mansioni = {
    "tabella_mansioni":[{
        "ID":"",
        "mansione":"",
}]
}


#qui ci va la tabella dei dati presi dal costruttore, ottenuta automaticamente dal file excel 
context_tabella_banca_dati = {
    "banche":[{
        "ID": "",
        "categoria":"",
        "marca":"",
        "modello":"",
        "hav":"",
        "wbv":"",
        "k":"",
        "calcolo":"", #valore di calcolo
        "tlim":"",
        "taz":""
    }]
}

#qui verrà popolata automaticamente la tabella per WBV prendendo i dati dal documento excel creato dal codice
context_tabella_wbv = {
    "tabella_wbv" : [{
        "id":"",
        "mansione":"",
        "a8":"",
        "ua8":"",
        "a8max":""
    }]
}
#qui verrà popolata automaticamente la tabella per HAV prendendo i dati dal documento excel creato dal codice
context_tabella_wbv = {
    "tabella_hav" : [{
        "id":"",
        "mansione":"",
        "a8":"",
        "ua8":"",
        "a8max":""
    }]
}

#qui indranno inseriti solo i valori di hav con esposizione media
context_tabella_hav_medio = {

}

#qui indranno inseriti solo i valori di WBV con esposizione media
context_tabella_wbv_medio = {

}
