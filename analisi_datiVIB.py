"""
analisi_datiVIB.py
Lettura dei file excel di misura e calcoli per la valutazione del rischio da
vibrazioni meccaniche (D.Lgs 81/2008, Titolo VIII Capo III, Allegato XXXV).

Contiene due classi:
    files   -> lettura dei file excel di input in dataframe pandas
    analisi -> calcoli sulle misure (Step 1) e sui gruppi omogenei (Step 2)

I risultati sono dataframe pandas; la scrittura degli excel di output e' in
excel_vib.py.
"""

import math
import os

import pandas as pd

import config
from config import log


# ===========================================================================
# Funzioni di supporto
# ===========================================================================

def _num(valore):
    """
    Converte un valore letto da excel in float.
    Restituisce None se la cella e' vuota o non convertibile: in questo modo i
    dati mancanti restano distinguibili dagli zeri veri.
    """
    if valore is None:
        return None
    if isinstance(valore, float) and math.isnan(valore):
        return None
    if isinstance(valore, str):
        valore = valore.strip().replace(',', '.')
        if valore == '' or valore == '/':
            return None
    try:
        numero = float(valore)
    except (TypeError, ValueError):
        return None
    return None if math.isnan(numero) else numero


def _testo(valore):
    """Converte un valore letto da excel in stringa ('' se la cella e' vuota)."""
    if valore is None:
        return ''
    if isinstance(valore, float) and math.isnan(valore):
        return ''
    if isinstance(valore, str):
        return valore.strip()
    if isinstance(valore, float) and valore.is_integer():
        return str(int(valore))
    return str(valore)


def _valido(valore):
    """True se il valore e' un numero utilizzabile (non None e non NaN)."""
    if valore is None:
        return False
    if isinstance(valore, float) and math.isnan(valore):
        return False
    return True


def _normalizza(df):
    """
    Riporta a None i NaN introdotti da pandas.

    pandas converte i None di una colonna numerica in NaN: senza questa
    normalizzazione i dati mancanti diventerebbero numeri (NaN) e finirebbero
    nei calcoli e nelle celle excel.
    """
    if df.empty:
        return df
    return df.astype(object).where(pd.notnull(df), None)


def _media(valori):
    """Media dei soli valori disponibili (None ignorati). None se non ce ne sono."""
    presenti = [v for v in valori if _valido(v)]
    if not presenti:
        return None
    return sum(presenti) / len(presenti)


def _radice_quadratica(componenti):
    """Somma quadratica sotto radice: sqrt(sum(c^2)). None se manca tutto."""
    presenti = [c for c in componenti if _valido(c)]
    if not presenti:
        return None
    return math.sqrt(sum(c ** 2 for c in presenti))


def _tempo_massimo(aw, valore_soglia, T0):
    """
    Tempo massimo di esposizione consentito per un'accelerazione aw.

        Tmax = T0                       se aw <= valore_soglia
        Tmax = (soglia^2 * T0) / aw^2   altrimenti

    Corrisponde a  =SE(Aw>soglia;((soglia^2)*480)/(Aw^2);480)  dei fogli di calcolo.
    """
    if not _valido(aw) or aw <= 0:
        return None
    if aw > valore_soglia:
        return (valore_soglia ** 2) * T0 / (aw ** 2)
    return T0


# ===========================================================================
# CLASSE files: lettura dei file excel di input
# ===========================================================================

class files:
    """Lettura dei file excel di input in dataframe pandas."""

    # -------------------------------------------------------------------
    @staticmethod
    def _leggi_grezzo(percorso, foglio=0):
        """
        Legge un foglio excel senza interpretare le intestazioni.
        Le intestazioni dei file di misura vivono su celle unite distribuite su
        piu' righe: leggerle per nome non e' affidabile, si legge per posizione.
        """
        if not os.path.exists(percorso):
            raise FileNotFoundError(
                f"File excel non trovato: '{percorso}'\n"
                f"Controlla il nome del file e la directory indicati in parameters.py"
            )
        return pd.read_excel(percorso, sheet_name=foglio, header=None, dtype=object)

    # -------------------------------------------------------------------
    @staticmethod
    def _individua_colonne(df, percorso):
        """
        Individua nell'intestazione di un file di misura la riga di
        intestazione e le colonne di anagrafica e di misura cercando le
        etichette 'foto' e 'Sec.', invece di usare indici fissi: il numero di
        colonne di anagrafica prima dei dati varia da file a file (con o
        senza una colonna aggiuntiva di descrizione del compito tra Modello
        e i dati).

        OUTPUT:
            <dict> 'riga_intestazione' (int), 'foto'/'ID'/'Descrizione'/
            'Marca'/'Modello' (colonne singole) e 'misure' (le tre colonne
            'Sec.', una per misura, usate come ancora per Tm/X/Y/Z e, per il
            WBV, VDVx/y/z)
        """
        for i in range(len(df)):
            riga = [_testo(v).lower() for v in df.iloc[i]]
            if config.TESTO_INTESTAZIONE_MISURE not in riga:
                continue
            colonne_sec = [j for j, v in enumerate(riga) if v.startswith(config.TESTO_SEC_MISURE)]
            if len(colonne_sec) < 3:
                continue
            colonna_foto = riga.index(config.TESTO_INTESTAZIONE_MISURE)
            return {
                'riga_intestazione': i,
                'foto': colonna_foto, 'ID': colonna_foto + 1,
                'Descrizione': colonna_foto + 2, 'Marca': colonna_foto + 3,
                'Modello': colonna_foto + 4,
                'misure': colonne_sec[:3],
            }

        raise ValueError(
            f"Intestazione non riconosciuta in '{percorso}':\n"
            f"non trovo l'etichetta '{config.TESTO_INTESTAZIONE_MISURE}' insieme ad almeno "
            f"tre colonne '{config.TESTO_SEC_MISURE}.' (una per ogni MISURA n°) sulla stessa "
            f"riga. Controlla il layout del file."
        )

    # -------------------------------------------------------------------
    @staticmethod
    def _prima_riga_dati(df, riga_intestazione, colonna_id):
        """
        Individua la prima riga di dati di un file di misura: e' la prima riga
        successiva a quella di intestazione con l'ID misura popolato.
        """
        for i in range(riga_intestazione + 1, len(df)):
            if _testo(df.iat[i, colonna_id]) != '':
                return i
        return len(df)

    # -------------------------------------------------------------------
    @staticmethod
    def leggi_misure(percorso, tipo):
        """
        Legge misureHAV.xlsx o misureWBV.xlsx in un dataframe con una riga per
        misura e le colonne dei dati grezzi delle tre misure.

        INPUT:
            percorso = <str>, percorso del file excel
            tipo     = <str>, 'HAV' oppure 'WBV'
        OUTPUT:
            <pd.DataFrame> colonne: foto, ID, Descrizione, Marca, Modello,
            Tm1..3, X1..3, Y1..3, Z1..3 (+ VDVx/y/z 1..3 per WBV)
        """
        if not os.path.exists(percorso):
            log().warning(f"{os.path.basename(percorso)} non trovato: le misure {tipo} "
                          f"verranno cercate solo in datiCostr.xlsx")
            return pd.DataFrame()

        campi_misura = config.CAMPI_MISURA_HAV if tipo == 'HAV' else config.CAMPI_MISURA_WBV
        df_grezzo = files._leggi_grezzo(percorso)
        mappa = files._individua_colonne(df_grezzo, percorso)
        inizio = files._prima_riga_dati(df_grezzo, mappa['riga_intestazione'], mappa['ID'])

        righe = []
        for i in range(inizio, len(df_grezzo)):
            id_misura = _testo(df_grezzo.iat[i, mappa['ID']])
            if id_misura == '':
                continue

            riga = {
                'foto':        _testo(df_grezzo.iat[i, mappa['foto']]),
                'ID':          id_misura,
                'Descrizione': _testo(df_grezzo.iat[i, mappa['Descrizione']]),
                'Marca':       _testo(df_grezzo.iat[i, mappa['Marca']]),
                'Modello':     _testo(df_grezzo.iat[i, mappa['Modello']]),
            }
            for k, colonna_sec in enumerate(mappa['misure'], start=1):
                for offset, nome in enumerate(campi_misura):
                    indice = colonna_sec + offset
                    valore = df_grezzo.iat[i, indice] if indice < df_grezzo.shape[1] else None
                    riga[f'{nome}{k}'] = _num(valore)
            righe.append(riga)

        df = _normalizza(pd.DataFrame(righe))
        log().info(f"Lettura {os.path.basename(percorso)} ({tipo}): {len(df)} misure trovate")
        if len(df):
            log().info(f"   ID misure {tipo}: {', '.join(df['ID'].tolist())}")
        else:
            log().warning(f"   {os.path.basename(percorso)} non contiene misure")
        return df

    # -------------------------------------------------------------------
    @staticmethod
    def leggi_dati_costruttori(percorso):
        """
        Legge datiCostr.xlsx (dati da banche dati o da libretto del costruttore).

        La colonna "Valore di calcolo" viene RICALCOLATA dal codice:
            valore = HAV + K   se la colonna HAV e' popolata
            valore = WBV       altrimenti
        Il valore eventualmente presente nel file viene confrontato e, se
        diverso, segnalato a log (nel file originale la colonna contiene una
        formula, che pandas legge come NaN o come risultato non aggiornato).

        OUTPUT:
            <pd.DataFrame> colonne: ID, Categoria, Marca, Modello, HAV, WBV, K,
            Valore di calcolo, Tipo, Tmax Limite, Tmax Azione, Fonte
        """
        if not os.path.exists(percorso):
            log().warning(f"{os.path.basename(percorso)} non trovato: "
                          f"il fallback sui dati dei costruttori non sara' disponibile")
            return pd.DataFrame(columns=['ID', 'Categoria', 'Marca', 'Modello', 'HAV', 'WBV',
                                         'K', 'Valore di calcolo', 'Tipo',
                                         'Tmax Limite', 'Tmax Azione', 'Fonte'])

        df_grezzo = files._leggi_grezzo(percorso, foglio=config.FOGLIO_DATI_COSTR)
        mappa = config.IN_DATI_COSTR

        righe = []
        for i in range(config.RIGA_INIZIO_DATI_COSTR, len(df_grezzo)):
            id_dato = _testo(df_grezzo.iat[i, mappa['ID']])
            if id_dato == '':
                continue

            def cella(nome):
                indice = mappa[nome]
                return df_grezzo.iat[i, indice] if indice < df_grezzo.shape[1] else None

            valore_hav = _num(cella('HAV'))
            valore_wbv = _num(cella('WBV'))
            k = _num(cella('K'))

            # Tipo e valore di calcolo si determinano qui, sui valori letti:
            # dentro un dataframe i None diventerebbero NaN e la colonna HAV
            # risulterebbe popolata anche per le misure WBV.
            if valore_hav is not None:
                if valore_wbv is not None:
                    log().warning(f"{id_dato}: colonne HAV e WBV entrambe popolate in "
                                  f"{os.path.basename(percorso)}, si utilizza il valore HAV")
                tipo, valore_calcolo = 'HAV', valore_hav + (k or 0.0)
            elif valore_wbv is not None:
                tipo, valore_calcolo = 'WBV', valore_wbv
            else:
                tipo, valore_calcolo = '', None

            righe.append({
                'ID':        id_dato,
                'Categoria': _testo(cella('Categoria')),
                'Marca':     _testo(cella('Marca')),
                'Modello':   _testo(cella('Modello')),
                'HAV':       valore_hav,
                'WBV':       valore_wbv,
                'K':         k,
                'Tipo':      tipo,
                'Valore di calcolo': valore_calcolo,
                'Fonte':     _testo(cella('Fonte')),
            })

        df = _normalizza(pd.DataFrame(righe))
        if df.empty:
            log().info(f"Lettura {os.path.basename(percorso)}: nessun dato da banche dati")
            df = pd.DataFrame(columns=['ID', 'Categoria', 'Marca', 'Modello', 'HAV', 'WBV',
                                       'K', 'Valore di calcolo', 'Tipo',
                                       'Tmax Limite', 'Tmax Azione', 'Fonte'])
            return df

        log().info(f"Lettura {os.path.basename(percorso)}: {len(df)} dati da banche dati/costruttori")
        senza_valore = [riga['ID'] for _, riga in df.iterrows()
                        if not _valido(riga['Valore di calcolo'])]
        if senza_valore:
            log().warning(f"   ID senza valore di accelerazione in "
                          f"{os.path.basename(percorso)} (colonne HAV e WBV vuote), "
                          f"ignorati: {', '.join(senza_valore)}")
        return df

    # -------------------------------------------------------------------
    @staticmethod
    def leggi_scheda_gruppi(percorso):
        """
        Legge il foglio 'Scheda_mansioni' di scheda_gruppi_dpi.xlsx, che
        contiene i gruppi omogenei, i compiti, i tempi Ti e gli ID delle misure
        di vibrazione (colonne HAV e WBV).

        OUTPUT:
            <pd.DataFrame> con le colonne del foglio, stringhe come str e Ti float
        """
        if not os.path.exists(percorso):
            raise FileNotFoundError(
                f"File excel non trovato: '{percorso}'\n"
                f"Il file {config.SCHEDA_MANSIONI} deve trovarsi nella cartella "
                f"superiore alla main_directory."
            )

        df = pd.read_excel(percorso,
                           sheet_name=config.SCHEDA_MANSIONI,
                           header=config.RIGA_INTESTAZIONE_SCHEDA_MANSIONI,
                           dtype=object)

        # Tutte le stringhe come stringhe, i tempi come float
        for colonna in (config.COL_ID_GROM, config.COL_DESCR_GROM, config.COL_ID_REPARTO,
                        config.COL_DESCR_REPARTO, config.COL_DESCR_COMPITO,
                        config.COL_ID_MISURA, config.COL_HAV, config.COL_WBV):
            if colonna in df.columns:
                df[colonna] = df[colonna].map(_testo)
            else:
                log().warning(f"Colonna '{colonna}' assente in {os.path.basename(percorso)}")
                df[colonna] = ''
        df[config.COL_TI] = df[config.COL_TI].map(_num)

        # Righe senza gruppo omogeneo: non utilizzabili
        df = df[df[config.COL_ID_GROM] != ''].reset_index(drop=True)

        log().info(f"Lettura {os.path.basename(percorso)}: {len(df)} compiti, "
                   f"{df[config.COL_ID_GROM].nunique()} gruppi omogenei")
        return df


# ===========================================================================
# CLASSE analisi: calcoli
# ===========================================================================

class analisi:
    """
    Calcoli della valutazione del rischio vibrazioni.

    INPUT del costruttore:
        df_hav    = <pd.DataFrame>, misure HAV grezze (files.leggi_misure)
        df_wbv    = <pd.DataFrame>, misure WBV grezze (files.leggi_misure)
        df_costr  = <pd.DataFrame>, dati da banche dati (files.leggi_dati_costruttori)
        df_scheda = <pd.DataFrame>, schede mansioni (files.leggi_scheda_gruppi)
        par       = <module>, il modulo parameters con le costanti di calcolo
    """

    def __init__(self, df_hav, df_wbv, df_costr, df_scheda, par):
        self.df_hav_grezzo = df_hav
        self.df_wbv_grezzo = df_wbv
        self.df_costr = df_costr
        self.df_scheda = df_scheda
        self.par = par

        self.df_HAV = None      # misure HAV elaborate (Step 1)
        self.df_WBV = None      # misure WBV elaborate (Step 1)
        self.schede = []        # risultati per gruppo omogeneo (Step 2)

    # ===================================================================
    # STEP 1 — Elaborazione delle misure
    # ===================================================================

    def _dati_anagrafici(self, riga, mancanti):
        """
        Categoria, marca e modello di una misura. La categoria non e' presente
        nei file di misura: se l'ID compare anche in datiCostr.xlsx la si
        recupera da li', altrimenti si scrive '/'.
        Gli ID con campi mancanti vengono accumulati in `mancanti` per un unico
        warning non bloccante a fine step.
        """
        id_misura = riga['ID']
        categoria, marca, modello = '', riga['Marca'], riga['Modello']

        if not self.df_costr.empty:
            corrispondenze = self.df_costr[self.df_costr['ID'] == id_misura]
            if len(corrispondenze):
                dato = corrispondenze.iloc[0]
                categoria = dato['Categoria']
                marca = marca or dato['Marca']
                modello = modello or dato['Modello']

        anagrafica = {}
        for nome, valore in (('Categoria', categoria), ('Marca', marca), ('Modello', modello)):
            if valore == '':
                mancanti.setdefault(nome, []).append(id_misura)
                anagrafica[nome] = config.TESTO_DATO_ASSENTE
            else:
                anagrafica[nome] = valore
        return anagrafica

    # -------------------------------------------------------------------
    def calcola_misure_HAV(self):
        """
        Step 1 per le vibrazioni al sistema mano-braccio.

        Per ogni misura k = 1, 2, 3:
            Aw(sum),Tk = sqrt(X_k^2 + Y_k^2 + Z_k^2)

        Valore di calcolo dell'attrezzatura:
            Aw(sum),Tp = media dei Aw(sum),Tk disponibili

        Incertezze:
            UL      = Aw(sum),Tp * C_P_HAV
            US      = Aw(sum),Tp * C_S
            UA(HAV) = sqrt( SUM_k (Aw(sum),Tk - Aw(sum),Tp)^2 ) / 6
            U       = sqrt(UL^2 + US^2 + UA^2)
        UA e U valgono 0 quando e' disponibile una sola misura.

        Tempi massimi:
            Tmax Limite = 480 se Aw <= MAX_LIMIT_HAV,  altrimenti (MAX_LIMIT_HAV^2 * 480)/Aw^2
            Tmax Azione = 480 se Aw <= MAX_ACTION_HAV, altrimenti (MAX_ACTION_HAV^2 * 480)/Aw^2

        OUTPUT:
            <pd.DataFrame> misure HAV con i valori calcolati
        """
        config.titolo('STEP 1a — Calcolo delle misure HAV (mano-braccio)')
        par = self.par
        mancanti = {}
        righe = []

        for _, misura in self.df_hav_grezzo.iterrows():
            dati = {'foto': misura['foto'], 'ID': misura['ID'],
                    'Descrizione': misura['Descrizione']}
            dati.update(self._dati_anagrafici(misura, mancanti))

            awk = []
            for k in (1, 2, 3):
                x, y, z = misura[f'X{k}'], misura[f'Y{k}'], misura[f'Z{k}']
                valore = _radice_quadratica([x, y, z])
                awk.append(valore)
                dati[f'Tm{k}'] = misura[f'Tm{k}']
                dati[f'X{k}'], dati[f'Y{k}'], dati[f'Z{k}'] = x, y, z
                dati[f'Awk{k}'] = valore

            disponibili = [v for v in awk if v is not None]
            if not disponibili:
                log().error(f"   {misura['ID']}: nessun dato di accelerazione, misura ignorata")
                continue
            if len(disponibili) < 3:
                log().warning(f"   {misura['ID']}: disponibili {len(disponibili)} misure su 3, "
                              f"medie e incertezze calcolate sulle sole misure presenti")

            aw = _media(awk)

            ul = aw * par.C_P_HAV
            us = aw * par.C_S
            if len(disponibili) < 2:
                ua = 0.0
                u = 0.0
            else:
                ua = math.sqrt(sum((v - aw) ** 2 for v in disponibili)) / 6
                u = math.sqrt(ul ** 2 + us ** 2 + ua ** 2)

            dati['Aw'] = aw
            dati['UL'], dati['US'], dati['UA'], dati['U'] = ul, us, ua, u
            dati['Tmax Limite'] = _tempo_massimo(aw, par.MAX_LIMIT_HAV, par.T0)
            dati['Tmax Azione'] = _tempo_massimo(aw, par.MAX_ACTION_HAV, par.T0)
            dati['Brevi periodi'] = (config.TESTO_SUPERATO
                                     if (aw + u) > par.LIMITE_BREVI_HAV
                                     else config.TESTO_RISPETTATO)
            righe.append(dati)

            log().info(f"   {dati['ID']:<10} Aw(sum),Tk = "
                       f"[{', '.join('-' if v is None else format(v, '.4f') for v in awk)}]  ->  "
                       f"Aw(sum),Tp = {aw:.4f} m/s2 | UL = {ul:.4f} | US = {us:.4f} | "
                       f"UA = {ua:.4f} | U = {u:.4f} | "
                       f"Tmax lim = {dati['Tmax Limite']:.0f} min | "
                       f"Tmax az = {dati['Tmax Azione']:.0f} min | "
                       f"brevi periodi: {dati['Brevi periodi']}")

        self._avvisa_dati_mancanti(mancanti, 'HAV')
        self.df_HAV = _normalizza(pd.DataFrame(righe))
        log().info(f"Misure HAV elaborate: {len(self.df_HAV)}")
        return self.df_HAV

    # -------------------------------------------------------------------
    def calcola_misure_WBV(self):
        """
        Step 1 per le vibrazioni al corpo intero.

        Medie per asse sulle tre misure:
            Xmed, Ymed, Zmed
        Valore di calcolo dell'attrezzatura:
            Aw(max),Tp = MAX(1.4*Xmed, 1.4*Ymed, Zmed)
        L'asse che realizza il massimo e' l'asse maggiormente sollecitato.

        Incertezze:
            UL      = Aw(max),Tp * C_P_WBV
            US      = Aw(max),Tp * C_S
            Amax_k  = componente dell'asse dominante della misura k
                      (1.4*X_k, 1.4*Y_k oppure Z_k)
            UA(WBV) = sqrt( SUM_k (Amax_k - Aw(max),Tp)^2 / 6 )
            U       = sqrt(UL^2 + US^2 + UA^2)

        Caratteristiche impulsive:
            VDV_k  = VDV della componente dell'asse dominante
            FC     = max(VDV_k) / Aw(max),Tp   ->  impulsiva se FC >= 9

        OUTPUT:
            <pd.DataFrame> misure WBV con i valori calcolati
        """
        config.titolo('STEP 1b — Calcolo delle misure WBV (corpo intero)')
        par = self.par
        mancanti = {}
        righe = []

        for _, misura in self.df_wbv_grezzo.iterrows():
            dati = {'foto': misura['foto'], 'ID': misura['ID'],
                    'Descrizione': misura['Descrizione']}
            dati.update(self._dati_anagrafici(misura, mancanti))

            for k in (1, 2, 3):
                for nome in ('Tm', 'X', 'Y', 'Z', 'VDVx', 'VDVy', 'VDVz'):
                    dati[f'{nome}{k}'] = misura[f'{nome}{k}']

            medie = {asse: _media([misura[f'{asse}{k}'] for k in (1, 2, 3)])
                     for asse in ('X', 'Y', 'Z')}
            if all(v is None for v in medie.values()):
                log().error(f"   {misura['ID']}: nessun dato di accelerazione, misura ignorata")
                continue

            # Componenti pesate: X e Y moltiplicate per 1.4, Z invariata
            pesate = {'X': None if medie['X'] is None else medie['X'] * par.FATTORE_XY_WBV,
                      'Y': None if medie['Y'] is None else medie['Y'] * par.FATTORE_XY_WBV,
                      'Z': medie['Z']}
            asse = max((a for a in ('X', 'Y', 'Z') if pesate[a] is not None),
                       key=lambda a: pesate[a])
            aw = pesate[asse]

            dati['Xmed'], dati['Ymed'], dati['Zmed'] = medie['X'], medie['Y'], medie['Z']
            dati['Asse'] = asse
            dati['Aw'] = aw

            # Componente dell'asse dominante di ogni singola misura
            fattore = par.FATTORE_XY_WBV if asse in ('X', 'Y') else 1.0
            amax, vdv = [], []
            for k in (1, 2, 3):
                componente = misura[f'{asse}{k}']
                amax.append(None if componente is None else componente * fattore)
                vdv.append(misura[f'VDV{asse.lower()}{k}'])
                for nome_asse in ('X', 'Y', 'Z'):
                    valore = misura[f'{nome_asse}{k}']
                    peso = par.FATTORE_XY_WBV if nome_asse in ('X', 'Y') else 1.0
                    dati[f'pesata{nome_asse}{k}'] = None if valore is None else valore * peso
                dati[f'Amax{k}'] = amax[-1]
                dati[f'VDVmax{k}'] = vdv[-1]

            disponibili = [v for v in amax if v is not None]
            if len(disponibili) < 3:
                log().warning(f"   {misura['ID']}: disponibili {len(disponibili)} misure su 3, "
                              f"medie e incertezze calcolate sulle sole misure presenti")

            ul = aw * par.C_P_WBV
            us = aw * par.C_S
            if len(disponibili) < 2:
                ua = 0.0
            else:
                ua = math.sqrt(sum((v - aw) ** 2 for v in disponibili) / 6)
            u = math.sqrt(ul ** 2 + us ** 2 + ua ** 2)

            vdv_disponibili = [v for v in vdv if v is not None]
            max_vdv = max(vdv_disponibili) if vdv_disponibili else None
            fc = None if (max_vdv is None or aw == 0) else max_vdv / aw

            dati['UL'], dati['US'], dati['UA'], dati['U'] = ul, us, ua, u
            dati['MaxVDV'] = max_vdv
            dati['FC'] = fc
            dati['Impulsive'] = (config.TESTO_SI
                                 if (fc is not None and fc >= par.SOGLIA_FC_IMPULSIVO)
                                 else config.TESTO_NO)
            dati['Tmax Limite'] = _tempo_massimo(aw, par.MAX_LIMIT_WBV, par.T0)
            dati['Tmax Azione'] = _tempo_massimo(aw, par.MAX_ACTION_WBV, par.T0)
            dati['Brevi periodi'] = (config.TESTO_SUPERATO
                                     if (aw + u) > par.LIMITE_BREVI_WBV
                                     else config.TESTO_RISPETTATO)
            righe.append(dati)

            log().info(f"   {dati['ID']:<10} medie [X={_fmt(medie['X'])} Y={_fmt(medie['Y'])} "
                       f"Z={_fmt(medie['Z'])}]  ->  asse {asse}, Aw(max),Tp = {aw:.4f} m/s2 | "
                       f"UL = {ul:.4f} | US = {us:.4f} | UA = {ua:.4f} | U = {u:.4f} | "
                       f"MaxVDV = {_fmt(max_vdv)} | FC = {_fmt(fc)} -> impulsiva: "
                       f"{dati['Impulsive']} | Tmax lim = {dati['Tmax Limite']:.0f} min | "
                       f"Tmax az = {dati['Tmax Azione']:.0f} min | "
                       f"brevi periodi: {dati['Brevi periodi']}")

        self._avvisa_dati_mancanti(mancanti, 'WBV')
        self.df_WBV = _normalizza(pd.DataFrame(righe))
        log().info(f"Misure WBV elaborate: {len(self.df_WBV)}")
        return self.df_WBV

    # -------------------------------------------------------------------
    @staticmethod
    def _avvisa_dati_mancanti(mancanti, tipo):
        """Warning unico e non bloccante sui campi anagrafici assenti."""
        for campo, elenco in mancanti.items():
            log().warning(f"*** WARNING: {campo} non disponibile per le misure {tipo}: "
                          f"{', '.join(elenco)} -> scritto '{config.TESTO_DATO_ASSENTE}'")

    # ===================================================================
    # STEP 2 — Schede dei gruppi omogenei
    # ===================================================================

    def _registro_misure(self):
        """
        Costruisce il registro ID -> dati di calcolo, con la precedenza:
            1) misure elaborate (misureHAV.xlsx / misureWBV.xlsx)
            2) dati da banche dati o costruttori (datiCostr.xlsx)

        OUTPUT:
            <dict> ID -> {'Tipo', 'Aw', 'U', 'Categoria', 'Marca', 'Modello', 'Fonte'}
        """
        registro = {}

        for tipo, df in (('HAV', self.df_HAV), ('WBV', self.df_WBV)):
            if df is None or df.empty:
                continue
            for _, riga in df.iterrows():
                if riga['ID'] in registro:
                    log().warning(f"ID {riga['ID']} presente piu' volte nei file di misura: "
                                  f"si usa la prima occorrenza")
                    continue
                # nelle schede la colonna e' "Categoria-marca-modello": se la
                # categoria non e' disponibile si usa la descrizione della misura
                categoria = riga['Categoria']
                if categoria == config.TESTO_DATO_ASSENTE and riga['Descrizione']:
                    categoria = riga['Descrizione']
                registro[riga['ID']] = {
                    'Tipo': tipo, 'Aw': riga['Aw'], 'U': riga['U'],
                    'Categoria': categoria, 'Marca': riga['Marca'],
                    'Modello': riga['Modello'], 'Fonte': 'misure',
                }

        for _, riga in self.df_costr.iterrows():
            if not _valido(riga['Valore di calcolo']) or riga['Tipo'] == '':
                continue
            if riga['ID'] in registro:
                continue
            # Per l'HAV l'incertezza e' il valore K dichiarato in datiCostr
            # (colonna "K (solo per HAV)"); per il WBV non esiste un
            # equivalente, l'incertezza resta 0.
            if riga['Tipo'] == 'HAV' and riga['K'] is None:
                log().warning(f"{riga['ID']}: valore K assente in datiCostr, "
                              f"l'incertezza di misura non viene calcolata")
            incertezza = riga['K'] if (riga['Tipo'] == 'HAV' and riga['K'] is not None) else 0.0
            registro[riga['ID']] = {
                'Tipo': riga['Tipo'], 'Aw': riga['Valore di calcolo'], 'U': incertezza,
                'Categoria': riga['Categoria'] or config.TESTO_DATO_ASSENTE,
                'Marca': riga['Marca'] or config.TESTO_DATO_ASSENTE,
                'Modello': riga['Modello'] or config.TESTO_DATO_ASSENTE,
                'Fonte': 'costruttori',
            }

        return registro

    # -------------------------------------------------------------------
    def calcola_schede(self):
        """
        Step 2: per ogni gruppo omogeneo con almeno una misura di vibrazione
        associata calcola, separatamente per HAV e WBV:

            A(8)    = sqrt( SUM_i (Aw_i^2 * Ti) / T0 )
            A(8)_U  = sqrt( SUM_i ((Aw_i + U_i)^2 * Ti) / T0 )
            UA(8)   = A(8)_U - A(8)
            A(8)MAX = A(8) + UA(8)
            Dy      = 31.8 / A(8)MAX^1.06        (solo HAV)

        e la classe di rischio confrontando A(8)MAX con le soglie di
        parameters.py.

        OUTPUT:
            <list> di dizionari, uno per gruppo omogeneo
        """
        config.titolo('STEP 2 — Calcolo delle schede dei gruppi omogenei')
        par = self.par
        registro = self._registro_misure()
        log().info(f"Registro misure disponibili: {len(registro)} ID "
                   f"({', '.join(sorted(registro)) if registro else 'nessuno'})")

        incoerenze_segnalate = set()
        self.schede = []

        for id_grom in self.df_scheda[config.COL_ID_GROM].unique():
            compiti = self.df_scheda[self.df_scheda[config.COL_ID_GROM] == id_grom]

            # Solo i compiti con un ID misura di vibrazione dichiarato
            righe_vib = compiti[(compiti[config.COL_HAV] != '') |
                                (compiti[config.COL_WBV] != '')]
            if righe_vib.empty:
                continue

            descrizione = _primo_valore(compiti[config.COL_DESCR_GROM])
            scheda = {
                'ID_GrOm': id_grom,
                'Descrizione_GrOm': descrizione,
                'ID_reparto': _primo_valore(compiti[config.COL_ID_REPARTO]),
                'Descrizione_reparto': _primo_valore(compiti[config.COL_DESCR_REPARTO]),
                'HAV': {'righe': [], 'non_trovate': []},
                'WBV': {'righe': [], 'non_trovate': []},
            }

            log().info('')
            log().info(f"--- Gruppo omogeneo {id_grom} | {descrizione} ---")

            # ---- risoluzione delle misure dichiarate ----------------------
            for _, compito in righe_vib.iterrows():
                for colonna in (config.COL_HAV, config.COL_WBV):
                    id_misura = compito[colonna]
                    if id_misura == '':
                        continue
                    tempo = compito[config.COL_TI]
                    if tempo is None:
                        log().warning(f"   {id_misura}: tempo Ti mancante per il compito "
                                      f"'{compito[config.COL_DESCR_COMPITO]}', assunto 0 min")
                        tempo = 0.0

                    dato = registro.get(id_misura)
                    if dato is None:
                        scheda[colonna]['non_trovate'].append(id_misura)
                        log().warning(f"   *** WARNING: misura {id_misura} (colonna {colonna}) "
                                      f"non trovata ne' nei file di misura ne' in "
                                      f"{par.NOME_DATI_COSTR}")
                        continue

                    if dato['Tipo'] != colonna and id_misura not in incoerenze_segnalate:
                        incoerenze_segnalate.add(id_misura)
                        log().warning(f"   *** WARNING: la misura {id_misura} e' dichiarata "
                                      f"nella colonna {colonna} di "
                                      f"{par.NOME_SCHEDA_GRUPPI} ma e' una misura "
                                      f"{dato['Tipo']}: viene calcolata come {dato['Tipo']}")

                    scheda[dato['Tipo']]['righe'].append({
                        'ID': id_misura,
                        'Categoria': dato['Categoria'],
                        'Marca': dato['Marca'],
                        'Modello': dato['Modello'],
                        'Aw': dato['Aw'],
                        'U': dato['U'],
                        'Te': tempo,
                        'Fonte': dato['Fonte'],
                        'Compito': compito[config.COL_DESCR_COMPITO],
                    })

            # ---- aggregazione delle righe con lo stesso ID ----------------
            for tipo in ('HAV', 'WBV'):
                scheda[tipo]['righe'] = self._aggrega_per_id(scheda[tipo]['righe'], id_grom)

            # ---- calcolo di A(8) -----------------------------------------
            for tipo in ('HAV', 'WBV'):
                self._calcola_A8(scheda, tipo)

            self.schede.append(scheda)

        log().info('')
        log().info(f"Gruppi omogenei con esposizione a vibrazioni: {len(self.schede)}")
        return self.schede

    # -------------------------------------------------------------------
    @staticmethod
    def _aggrega_per_id(righe, id_grom):
        """
        Somma i tempi Te delle righe con lo stesso ID misura dentro lo stesso
        gruppo omogeneo: il risultato del calcolo e' identico
        (Aw^2*T1 + Aw^2*T2 = Aw^2*(T1+T2)) ma la tabella e' piu' leggibile.
        """
        aggregate = {}
        for riga in righe:
            if riga['ID'] in aggregate:
                aggregate[riga['ID']]['Te'] += riga['Te']
                log().info(f"   misura {riga['ID']}: tempi del compito "
                           f"'{riga['Compito']}' sommati (gruppo {id_grom}), "
                           f"Te totale = {aggregate[riga['ID']]['Te']:.0f} min")
            else:
                aggregate[riga['ID']] = dict(riga)
        return list(aggregate.values())

    # -------------------------------------------------------------------
    def _calcola_A8(self, scheda, tipo):
        """Calcola A(8), UA(8), A(8)MAX, Dy e classe di rischio per un lato della scheda."""
        par = self.par
        blocco = scheda[tipo]
        righe = blocco['righe']

        # Righe senza un valore di accelerazione utilizzabile: non entrano nel
        # calcolo e vengono segnalate come misure mancanti.
        non_calcolabili = [r['ID'] for r in righe if not _valido(r['Aw'])]
        if non_calcolabili:
            log().error(f"   {tipo}: valore di accelerazione non disponibile per "
                        f"{_elenco(non_calcolabili)}, misure escluse dal calcolo")
            blocco['non_trovate'].extend(non_calcolabili)
            righe = [r for r in righe if _valido(r['Aw'])]
            blocco['righe'] = righe

        blocco['Te_totale'] = sum(r['Te'] for r in righe) if righe else 0.0
        blocco['T0'] = par.T0

        if not righe:
            blocco['A8'] = None
            blocco['UA8'] = None
            blocco['A8max'] = None
            blocco['Dy'] = None
            blocco['Classe'] = ''
            if blocco['non_trovate']:
                blocco['Errore'] = (f"Valore A(8) assente per mancanza di dati delle misure "
                                    f"{_elenco(blocco['non_trovate'])}")
                log().error(f"   {tipo}: {blocco['Errore']}")
            else:
                blocco['Errore'] = None
            return

        somma = sum(r['Aw'] ** 2 * r['Te'] for r in righe)
        somma_u = sum((r['Aw'] + r['U']) ** 2 * r['Te'] for r in righe)
        a8 = math.sqrt(somma / par.T0)
        a8_u = math.sqrt(somma_u / par.T0)
        ua8 = a8_u - a8
        a8max = a8 + ua8

        blocco['A8'] = a8
        blocco['UA8'] = ua8
        blocco['A8max'] = a8max
        blocco['Dy'] = (config.DY_NUMERATORE / (a8max ** config.DY_ESPONENTE)
                        if (tipo == 'HAV' and a8max > 0) else None)
        blocco['Classe'] = self._classe_rischio(a8max, tipo)
        blocco['Errore'] = None

        if blocco['non_trovate']:
            blocco['Errore'] = (f"Valore A(8) calcolato solo parzialmente: misure non trovate "
                                f"{_elenco(blocco['non_trovate'])}")
            log().error(f"   {tipo}: {blocco['Errore']}")

        for riga in righe:
            log().info(f"   {tipo} {riga['ID']:<10} Aw = {riga['Aw']:.4f} m/s2 | "
                       f"U = {riga['U']:.4f} | Te = {riga['Te']:.0f} min | "
                       f"Aw^2*Te = {riga['Aw'] ** 2 * riga['Te']:.4f} | fonte: {riga['Fonte']}")
        log().info(f"   {tipo}: Te totale = {blocco['Te_totale']:.0f} min | "
                   f"A(8) = {a8:.4f} m/s2 | UA(8) = {ua8:.4f} | A(8)MAX = {a8max:.4f} m/s2"
                   + (f" | Dy = {blocco['Dy']:.1f} anni" if blocco['Dy'] is not None else '')
                   + f" | {blocco['Classe']}")

    # -------------------------------------------------------------------
    def _classe_rischio(self, a8max, tipo):
        """Classe di rischio a partire da A(8)MAX e dalle soglie di parameters.py."""
        par = self.par
        if not _valido(a8max):
            return ''
        soglia_media = par.SOGLIA_MEDIA_HAV if tipo == 'HAV' else par.SOGLIA_MEDIA_WBV
        soglia_alta = par.SOGLIA_ALTA_HAV if tipo == 'HAV' else par.SOGLIA_ALTA_WBV
        if a8max < soglia_media:
            return config.CLASSE_BASSA
        if a8max < soglia_alta:
            return config.CLASSE_MEDIA
        return config.CLASSE_ALTA

    # -------------------------------------------------------------------
    def riepilogo(self):
        """
        Riepilogo di tutti i gruppi omogenei calcolati.

        OUTPUT:
            <pd.DataFrame> una riga per gruppo omogeneo con A(8) e classe di
            rischio per HAV e WBV
        """
        righe = []
        for scheda in self.schede:
            righe.append({
                'ID_GrOm': scheda['ID_GrOm'],
                'Descrizione_GrOm': scheda['Descrizione_GrOm'],
                'A(8) HAV': scheda['HAV']['A8'],
                'A(8)MAX HAV': scheda['HAV']['A8max'],
                'Classe HAV': scheda['HAV']['Classe'],
                'A(8) WBV': scheda['WBV']['A8'],
                'A(8)MAX WBV': scheda['WBV']['A8max'],
                'Classe WBV': scheda['WBV']['Classe'],
            })
        return pd.DataFrame(righe)


# ===========================================================================
# Piccole utilita' di formattazione
# ===========================================================================

def _fmt(valore, decimali=4):
    """Formattazione compatta di un numero per il log ('-' se assente)."""
    return '-' if valore is None else format(valore, f'.{decimali}f')


def _elenco(elementi):
    """'A, B e C' — elenco leggibile per i messaggi di errore."""
    elementi = list(dict.fromkeys(elementi))
    if not elementi:
        return ''
    if len(elementi) == 1:
        return elementi[0]
    return ', '.join(elementi[:-1]) + ' e ' + elementi[-1]


def _primo_valore(serie):
    """Primo valore non vuoto di una colonna ('' se non ce ne sono)."""
    for valore in serie:
        if _testo(valore) != '':
            return _testo(valore)
    return ''
