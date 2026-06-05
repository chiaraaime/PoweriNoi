import os
import re
import pandas as pd

from openpyxl import load_workbook
from concurrent.futures import ThreadPoolExecutor
import ipywidgets as widgets
from IPython.display import display, clear_output

from tabulate import tabulate
# import matplotlib.pyplot as plt
# from datetime import datetime
# import shutil
# import tempfile
# import tkinter as tk
# from tkinter import messagebox



'''
Lettura di Nomi Giocatori, Nazioni e Carte Utilizzabili
'''
# -------------------------
# Individuazione file giocatori
# -------------------------

BASE_DIR = os.getcwd()
pattern = re.compile(r"Giocatore_(\d+)\.xlsx")

file_giocatori = []

for file in os.listdir(BASE_DIR):
    match = pattern.fullmatch(file)
    if match:
        file_giocatori.append((int(match.group(1)), file))

file_giocatori.sort(key=lambda x: x[0])

# Controllo se trova almeno un file
if len(file_giocatori) == 0:
    raise FileNotFoundError(
        "Errore: nessun file dei giocatori trovato!\n"
        "I file devono avere nel nome il formato 'Giocatore_<numero>.xlsx'"
    )

Num_Giocatori = len(file_giocatori)

#Nomi_Giocatori = []
Nazioni_Corrispondenti = []
Statistiche_Iniziali_Giocatori = {}
df_giocatori = {}
PATHFILE_giocatori = []

# colonne statistiche da controllare e impostare a 0 se mancanti o non numeriche
stat_cols = [
    "Budget iniziale",
    "CO2 iniziale",
    "Capitale per turno",
    "CO2 per turno",
    "Salute iniziale",
    "Istruzione iniziale",
    "Consenso iniziale"
]

for idx, filename in file_giocatori:
    path = os.path.join(BASE_DIR, filename)

    try:
        # skip delle prime 2 righe vuote
        df = pd.read_excel(path, sheet_name="Situazione iniziale", skiprows=0)
    except Exception as e:
        raise ValueError(f"Errore leggendo il file '{filename}': {e}")

    df = df.dropna(axis=1, how='all').dropna(axis=0, how='all')
    PATHFILE_giocatori.append(path)

    print(df)     # ok

    if df.empty:
        raise ValueError(f"Il file '{filename}' non contiene dati nella tabella 'Situazione Iniziale'.")

    # controllo colonne obbligatorie
    required_cols = ["Nome nazione"]
    for col in required_cols:
        if col not in df.columns:
            raise ValueError(f"Nel file '{filename}' manca la colonna obbligatoria '{col}'.")

    # prendo la prima riga effettiva
    prima_riga = df.iloc[0]

    #nome_giocatore = str(prima_riga["Nome Giocatore"]).strip()
    nazione_giocatore = str(prima_riga["Nome nazione"]).strip()

    if nazione_giocatore == "":
        raise ValueError(
            f"Errore nel file '{filename}': Nome Giocatore o Nome Nazione mancante.\n"
            f"Aggiungere il nome e la nazione prima di continuare."
        )

    #Nomi_Giocatori.append(nome_giocatore)
    Nazioni_Corrispondenti.append(nazione_giocatore)



    # leggo le statistiche, imposto 0 se mancanti o non numeriche
    stats = {}
    for col in stat_cols:
        val = prima_riga.get(col, 0)
        try:
            val = float(val)
        except (ValueError, TypeError):
            val = 0
        stats[col] = val

    Statistiche_Iniziali_Giocatori[idx] = stats
    df_giocatori[idx] = df
    

    
    
    
    
"""    
# -------------------------
# Lettura del foglio Carte
# -------------------------
"""

path_carte = os.path.join(BASE_DIR, "Carte.xlsx")
if not os.path.exists(path_carte):
    raise FileNotFoundError("Errore: non è stato trovato il file 'Carte.xlsx' nella cartella.")

df_carte = pd.read_excel(path_carte).fillna("")

# Controllo colonne principali
if "Sigla carta" not in df_carte.columns:
    raise ValueError("Errore: nel file 'Carte.xlsx' manca la colonna obbligatoria 'Sigla carta'.")

carte_Dictionary = {}
for _, row in df_carte.iterrows():
    sigla = str(row["Sigla carta"]).strip()
    if sigla == "":
        continue  # salto righe vuote
    stats = {col: row[col] for col in df_carte.columns if col not in ["Nome carta", "Sigla carta"]}
    carte_Dictionary[sigla] = stats

if not carte_Dictionary:
    raise ValueError("Errore: non sono state lette carte valide dal foglio 'Carte'.")

# print(f"Numero giocatori trovati: {Num_Giocatori}")
# print("Nazioni corrispondenti:", Nazioni_Corrispondenti)
#print("Statistiche iniziali dei giocatori:")
#for idx, stats in Statistiche_Iniziali_Giocatori.items():
#    print(f"Giocatore {idx}: {stats}")
# print("Carte_Dictionary:",carte_Dictionary)
# print("Si sta giocando con le seguenti carte:")
# for sigla in carte_Dictionary.keys():
    # print(sigla)
    

#### fin qui tutto ok

    
    
'''   
Lettura dei dataframe di partenza per controllare il numero di turni
'''

# Lista dei fogli che ci interessano
fogli_controllo = ["Gestione carte", "Effetto eventi", "Commercio"]

def conta_righe_excel(file_path, righe_intestazione=1):    ## questa funzione potrebbe non servire
    """
    Conta le righe non vuote nella prima colonna dei fogli specifici in file_path,
    ignorando eventuali altri fogli. Sottrae righe_intestazione per eliminare intestazioni.
    Funziona anche con fogli read-only.
    """
    wb = load_workbook(filename=file_path, read_only=True)
    result = {}
    for foglio in fogli_controllo:
        if foglio in wb.sheetnames:
            ws = wb[foglio]
            # Conta solo le celle non vuote nella prima colonna iterando sulle righe
            num_righe_non_vuote = sum(1 for row in ws.iter_rows(values_only=True) 
                                      if row[0] is not None)
            # Sottrai eventuali righe di intestazione
            num_righe_effettive = max(0, num_righe_non_vuote - righe_intestazione)
            result[foglio] = num_righe_effettive
        else:
            raise ValueError(f"Foglio '{foglio}' non trovato in '{file_path}'")
    wb.close()
    return file_path, result


# Lista dei file Excel dei giocatori
solo_file = [f for _, f in file_giocatori]

# Lettura parallela dei file
risultati = {}
with ThreadPoolExecutor() as executor:
    futures = [executor.submit(conta_righe_excel, f) for f in solo_file]
    for future in futures:
        file_name, conteggi = future.result()
        risultati[file_name] = conteggi

# Controllo congruenza tra i file
tutti_uguali = True
primo_file = next(iter(risultati))
riferimento = risultati[primo_file]
N_Turni = riferimento[fogli_controllo[0]]  # Numero turni basato sul primo file di riferimento

for file_name, conteggi in risultati.items():
    for foglio, num_righe in conteggi.items():
        if num_righe != riferimento[foglio]:
            tutti_uguali = False
            break
    if not tutti_uguali:
        break

# Output finale
if tutti_uguali:
    print(f"Numero turni impostati: {N_Turni}")
else:
    msg = "Incongruenze trovate tra i turni specificati nei file Excel:\n"
    for f, conteggi in risultati.items():
        msg += f"{f}: {conteggi}\n"
    raise RuntimeError(msg)
    

#### fin qui tutto ok
#### tutto un controllo per numero turni corretto nei vari file excel... eliminabile


'''   
Funzioni ausiliarie'''
'''
def parametri_carta(sigla, parametro):
    if sigla in carte_Dictionary:
        return int(carte_Dictionary[sigla][parametro])
    elif sigla is None:
        return 0
    elif isinstance(sigla, str) and sigla.strip() == "":
        return 0
    else:
        print("Attenzione! La sigla", str(sigla), "non è presente tra le carte disponibili!")
        return 0

#for p in lista_parametri: ## parametro deve essere "turni attivazione", "delta salute" ecc della colonna excel "carte"
    

def safe_float(x):
    if pd.isna(x) or x is None:
        return 0.0
    if isinstance(x, str) and x.strip() == '':
        return 0.0
    try:
        return float(x)
    except (ValueError, TypeError):
        return 0.0

def Debug_Function(Dictionary):
  print("Cash $")
  print(Dictionary["Soldi_Totale"])
  print("CO2")
  print(Dictionary["CO2_Totale"])
  print("Potenza")
  print(Dictionary["Potenza_Totale"])
  print("Salute")
  print(Dictionary["Salute_Totale"])
  print("Consenso")
  print(Dictionary["Consenso_Totale"])
  print("Istruzione")
  print(Dictionary["Istruzione_Totale"])
  print("Punteggio")
  print(Dictionary["Punteggio_Totale"])

'''
### Queste due funzioni non sappiamo a cosa servono poi vediamo (eliminare probabilmente)!!!


'''
Funzioni che occorrono per sincronizzare le pagine di Excel alle entrate del Dictionary
'''

# def Azzera_Excel(nomefile, sheetname):
#     foglio = pd.read_excel(nomefile, sheet_name=sheetname, skiprows=3, header=None)
#     foglio = foglio.iloc[:, 1:]  # ignora la prima colonna
#     foglio = foglio.fillna(0)    # sostituisce NaN con 0
#     foglio.loc[:, :] = 0
#     return(foglio)

# def Imposta_Carte_Attive_Iniziali(nomefile, sheetname):
#     lista_Carte_Giocatore = []
#     foglio = pd.read_excel(nomefile, sheet_name=sheetname, skiprows=3, header=None)
#     foglio = foglio.iloc[:, 1:]  # ignora la prima colonna
#     foglio = foglio.fillna(0)    # sostituisce NaN con 0

#     prima_riga = foglio.iloc[0]
#     Lista_Rozza = prima_riga.tolist()
#     for carta in Lista_Rozza:
#         if carta in carte_Dictionary:
#             lista_Carte_Giocatore.append(carta)
#     if lista_Carte_Giocatore:
#         return lista_Carte_Giocatore
#     else:
#         return 0


# def Inizializza_Carte_Attive(Dictionary, num_Giocatore, file_Excel):
#     Dictionary["Carte_Attive"][num_Giocatore] = Azzera_Excel(file_Excel, "Gestione Carte")
#     # Leggo le carte già attive in partenza per i vari giocatori le imposto di default
#     df = Dictionary["Carte_Attive"][num_Giocatore]
#     carte_iniziali = Imposta_Carte_Attive_Iniziali(file_Excel, "Gestione Carte")
#     if carte_iniziali!=0:
#         for NCard in range(0, len(carte_iniziali)):
#             df.iloc[:, NCard] = carte_iniziali[NCard]


def Inizializza_Statistiche(Dictionary, num_Giocatore, NMAX):
    calc_Punteggio_Iniziale = 0
    for n in range(0, NMAX):
        num_Eff = num_Giocatore+1
        Dictionary["Soldi_Totale"][num_Giocatore].append(float(Statistiche_Iniziali_Giocatori[num_Eff]["Budget iniziale"]))
        Dictionary["CO2_Totale"][num_Giocatore].append(float(Statistiche_Iniziali_Giocatori[num_Eff]["CO2 iniziale"]))
        Dictionary["Potenza_Totale"][num_Giocatore].append(0) # P iniz = 0 #(float(Statistiche_Iniziali_Giocatori[num_Eff]["Capitale per turno"]))
        Dictionary["Salute_Totale"][num_Giocatore].append(float(Statistiche_Iniziali_Giocatori[num_Eff]["Salute iniziale"]))
        Dictionary["Istruzione_Totale"][num_Giocatore].append(float(Statistiche_Iniziali_Giocatori[num_Eff]["Istruzione iniziale"]))
        Dictionary["Consenso_Totale"][num_Giocatore].append(float(Statistiche_Iniziali_Giocatori[num_Eff]["Consenso iniziale"]))
        Dictionary["Punteggio_Totale"][num_Giocatore].append(calc_Punteggio_Iniziale)

# def Leggi_Foglio_Excel(nomefile, sheetname):
#     foglio = pd.read_excel(nomefile, sheet_name=sheetname, skiprows=3, header=None)
#     foglio = foglio.iloc[:, 1:]  # ignora la prima colonna
#     foglio = foglio.fillna(0)    # sostituisce NaN con 0
#     return(foglio)

# def Sincronizza_Dictionary(Dictionary, num_Giocatore, file_Excel):
#     Dictionary["Gestione_Carte"][num_Giocatore] = Leggi_Foglio_Excel(file_Excel, "Gestione Carte")
#     Dictionary["Effetto_Eventi"][num_Giocatore] = Leggi_Foglio_Excel(file_Excel, "Effetto Eventi")
#     Dictionary["Commercio"][num_Giocatore] = Leggi_Foglio_Excel(file_Excel, "Commercio")


# def Mostra_Carte_Attive(Dati_giocatori, Array_Giocatori, Num_Turno):

#     print("Territorio occupato da carte attive:")

#     num_giocatori = len(Array_Giocatori)

#     max_carte = max(
#         Dati_giocatori["Gestione_Carte"][i].shape[1]
#         for i in range(num_giocatori)
#     )

#     # ----------------------------
#     # 1) Costruzione array temporanei per ogni giocatore
#     # ----------------------------

#     N_Turno = Num_Turno - 1

#     array_giocatori = []

#     for iG in range(num_giocatori):

#         df_gest = Dati_giocatori["Gestione_Carte"][iG]
#         df_att  = Dati_giocatori["Carte_Attive"][iG]

#         arr = []

#         if N_Turno < len(df_gest):
#             riga_gest = df_gest.iloc[N_Turno, :].tolist()
#         else:
#             riga_gest = [0]*df_gest.shape[1]

#         for i, val in enumerate(riga_gest):

#             if N_Turno < len(df_att):
#                 att_val = df_att.iloc[N_Turno, i]
#             else:
#                 att_val = 0

#             if att_val == val:
#                 if att_val==0:
#                     arr.append(" ")
#                 else:
#                     arr.append(val)
#             else:
#                 arr.append("...")

#         arr += [0]*(max_carte - len(arr))

#         array_giocatori.append(arr)

#     # ----------------------------
#     # 2) confronto colonna per colonna
#     # ----------------------------

#     array_finale = []

#     for c in range(max_carte):

#         valori = [array_giocatori[g][c] for g in range(num_giocatori)]
#         valori = [v for v in valori if v != 0]

#         if len(valori) == 0:
#             array_finale.append(0)
#         else:
#             array_finale.append(max(valori))

#     # ----------------------------
#     # 3) costruzione matrice per stampa
#     # ----------------------------

#     matrice = []

#     for iG, g in enumerate(Array_Giocatori):

#         riga = [g]

#         vals = [
#             "" if array_giocatori[iG][c] != array_finale[c] else str(array_finale[c])
#             for c in range(max_carte)
#         ]

#         riga.extend(vals)

#         matrice.append(riga)

#     # ----------------------------
#     # parte grafica (identica)
#     # ----------------------------

#     num_colonne = max_carte + 1

#     col_widths = []
#     for c in range(num_colonne):
#         max_len = max(len(matrice[i][c]) for i in range(num_giocatori))
#         col_widths.append(max_len + 2)

#     def linea_orizzontale():
#         line = "+"
#         for w in col_widths:
#             line += "-"*w + "+"
#         return line

#     print(linea_orizzontale())

#     for riga in matrice:
#         row_str = "|"
#         for c, val in enumerate(riga):
#             row_str += val.ljust(col_widths[c]) + "|"
#         print(row_str)
#         print(linea_orizzontale())
        

'''
'''

#===============================================================================
# Funzione per aggiornare SOLDI del giocatore turno per turno
#===============================================================================

# def Aggiorna_Soldi_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
#   Delta_Soldi_Carte_Comprate = 0
#   Delta_Soldi_Carte_Attive = 0
#   Delta_Soldi_Eventi = 0
#   Delta_Soldi_Commercio = 0
  

#   # -------------------------------------------
#   # Calcolo i soldi spesi per comprare carte
#   # -------------------------------------------

#   # Pesco le carte del turno precedente in "Gestione_Spese" come colonna, riga del turno
#   # Per ciascuna di essa guardo se alla riga precedente c'era scritto lo stesso nome
#   # Se non è vuota la riga precedente e c'è scritto un nome diverso: significa una conversione e posso scontare il prezzo
#   # Poi guardo tutte le altre righe precedenti in corrispondenza di quella carta: se il nome già compariva significa che già era stata pagata in precedenza.

#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Gestione_Carte"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       if SiglaPrec in Carte_Attive_Pre_Partita[Nomi_Giocatori[N_giocatore]]:
#         Delta_Soldi_Carte_Comprate += 0
#       else:
#         if N_turno >= 3:
#           Turno_2Prec = Turno_N - 2
#           Sigla2Prec =  Dictionary["Gestione_Carte"][N_giocatore][col][Turno_2Prec]
#           if Sigla2Prec in carte_Dictionary and Sigla2Prec != SiglaPrec:
#             Delta_Soldi_Carte_Comprate += sigla_to_Costo_Sconto(SiglaPrec)
#           else:
#             trovata = False
#             for t in range(0, Turno_Prec):
#               if Dictionary["Gestione_Carte"][N_giocatore][col][t] == SiglaPrec:
#                 trovata = True
#                 break
#             if not trovata:
#               Delta_Soldi_Carte_Comprate += sigla_to_Costo(SiglaPrec)
                
#   # ---------------------------------------------------------------------------------------
#   # Calcolo i soldi guadagnati dalle carte che rendono soldi quando sono attive "Ricchezza"
#   # ---------------------------------------------------------------------------------------

#   # Pesco le carte dle turno precedente in "Carte_Attive" come colonna, riga del turno
#   # Guardo la ricchezza di quella carta, che è quanto rende ad averla attiva
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Delta_Soldi_Carte_Attive += sigla_to_Ricchezza(SiglaPrec)
  
#   # -----------------------------------
#   # Calcolo i soldi dovuti agli eventi
#   # -----------------------------------
#   Delta_Soldi_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][1][Turno_Prec]

#   # -----------------------------------
#   # Calcolo i soldi dovuti al commercio
#   # -----------------------------------
#   Delta_Soldi_Commercio += Dictionary["Commercio"][N_giocatore][1][Turno_Prec]

#   # ---------------------------------------------------------------------------------
#   # Calcolo la somma dei soldi, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------
#   Delta_Soldi_Turno = - Delta_Soldi_Carte_Comprate \
#                       + Delta_Soldi_Carte_Attive \
#                       + Delta_Soldi_Eventi \
#                       + Delta_Soldi_Commercio

#   # ------------------------------------------------------------------------
#   # Aggiorno i soldi al turno N partendo da quelli che aveva ad inizio N-1
#   # ------------------------------------------------------------------------
#   for nturno in range(Turno_N, len(Dictionary["Soldi_Totale"][N_giocatore]) ):
#     Dictionary["Soldi_Totale"][N_giocatore][nturno]+=Delta_Soldi_Turno

# #===============================================================================
# # Funzione per aggiornare la CO2 del giocatore turno per turno
# #===============================================================================

# def Aggiorna_CO2_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Delta_CO2_Carte_Attive = 0
#   Delta_CO2_Eventi = 0
#   Delta_CO2_Commercio = 0

#   # -------------------------------------------------
#   # Calcolo CO2 emessa in atmosfera da carte attive
#   # -------------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Delta_CO2_Carte_Attive += sigla_to_CO2(SiglaPrec)
  
#   # --------------------------------
#   # Calcolo CO2 dovuta agli eventi
#   # --------------------------------
#   Delta_CO2_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][2][Turno_Prec]

#   # --------------------------------
#   # Calcolo CO2 dovuta al commercio
#   # --------------------------------
#   Delta_CO2_Commercio += Dictionary["Commercio"][N_giocatore][2][Turno_Prec]

#   # ---------------------------------------------------------------------------------
#   # Calcolo la somma della CO2, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------
#   Delta_CO2_Turno =   Delta_CO2_Carte_Attive \
#                     + Delta_CO2_Eventi \
#                     + Delta_CO2_Commercio

#   # ------------------------------------------------------------------------
#   # Aggiorno CO2 al turno N partendo da quella che aveva ad inizio N-1
#   # ------------------------------------------------------------------------
#   for nturno in range(Turno_N, len(Dictionary["CO2_Totale"][N_giocatore]) ):
#     Dictionary["CO2_Totale"][N_giocatore][nturno]+=Delta_CO2_Turno



# #===============================================================================
# # Funzione per aggiornare la POTENZA del giocatore turno per turno
# #===============================================================================

# def Aggiorna_Potenza_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Potenza_Carte_Attive = 0
#   Potenza_Eventi = 0
#   Potenza_Commercio = 0

#   # ------------------------------------------------------
#   # Calcolo Potenza generata o assorbita da carte attive
#   # ------------------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Potenza_Carte_Attive += sigla_to_Potenza(SiglaPrec)
  
#   # -----------------------------------
#   # Calcolo Potenza dovuta agli eventi
#   # -----------------------------------
#   Potenza_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][3][Turno_Prec]

#   # ------------------------------------
#   # Calcolo Potenza dovuta al commercio
#   # ------------------------------------
#   Potenza_Commercio += Dictionary["Commercio"][N_giocatore][3][Turno_Prec]

#   # ------------------------------------------------------------------------------------
#   # Calcolo la somma della Potenza, considerando dove è >/< 0, secondo istruzioni Excel
#   # ------------------------------------------------------------------------------------
#   Potenza_Turno =   Potenza_Carte_Attive \
#                     + Potenza_Eventi \
#                     + Potenza_Commercio

#   # ------------------------------------------------------------------------
#   # Aggiorno Potenza al turno N.
#   # A differenza dei Soldi e CO2 non è cumulativa ed è un malus se non è 0
#   # Turno per turno sommo la potenza alla potenza impostata pre partita 
#   # ------------------------------------------------------------------------
#   Dictionary["Potenza_Totale"][N_giocatore][Turno_N]+=Potenza_Turno
    


# #===============================================================================
# # Funzione per aggiornare la SALUTE del giocatore turno per turno
# #===============================================================================

# def Aggiorna_Salute_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Salute_Carte_Attive = 0
#   Salute_Eventi = 0

#   # -------------------------------------------
#   # Calcolo Salute garantita da carte attive
#   # -------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Salute_Carte_Attive += sigla_to_Delta_Cuori(SiglaPrec)

#   # ---------------------------------------------
#   # Calcolo Salute modificata a causa di eventi
#   # ---------------------------------------------
#   Salute_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][4][Turno_Prec]

#   # ------------------------------------------------------------------------------------
#   # Calcolo la somma della Salute, considerando dove è >/< 0, secondo istruzioni Excel
#   # ------------------------------------------------------------------------------------
#   Salute_Turno =   Salute_Carte_Attive \
#                    + Salute_Eventi

#   # ------------------------------------------------------------------------
#   # Aggiorno Salute al turno N.
#   # Non è cumulativa: turno per turno sommo rispetto al fondo iniziale 
#   # ------------------------------------------------------------------------
#   Dictionary["Salute_Totale"][N_giocatore][Turno_N]+=Salute_Turno

# #===============================================================================
# # Funzione per aggiornare l'ISTRUZIONE del giocatore turno per turno
# #===============================================================================

# def Aggiorna_Istruzione_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Istruzione_Carte_Attive = 0
#   Istruzione_Eventi = 0

#   # ----------------------------------------------
#   # Calcolo Istruzione garantita da carte attive
#   # ----------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Istruzione_Carte_Attive += sigla_to_Delta_Istruzione(SiglaPrec)

#   # ------------------------------------------------
#   # Calcolo Istruzione modificata a causa di eventi
#   # ------------------------------------------------
#   Istruzione_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][5][Turno_Prec]

#   # ---------------------------------------------------------------------------------------
#   # Calcolo la somma della Istruzione, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------------
#   Istruzione_Turno =   Istruzione_Carte_Attive \
#                        + Istruzione_Eventi

#   # --------------------------------------------------------------------------
#   # Aggiorno Istruzione al turno N.
#   # Non è cumulativa: turno per turno sommo rispetto al fondo iniziale 
#   # --------------------------------------------------------------------------
#   Dictionary["Istruzione_Totale"][N_giocatore][Turno_N]+=Istruzione_Turno


# #===============================================================================
# # Funzione per aggiornare il CONSENSO del giocatore turno per turno
# #===============================================================================

# def Aggiorna_Consenso_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1
#   Turno_Prec = Turno_N - 1

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Consenso_Carte_Attive = 0
#   Consenso_Eventi = 0

#   # ---------------------------------------------
#   # Calcolo Consenso garantito da carte attive
#   # ---------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Consenso_Carte_Attive += sigla_to_Delta_Smile(SiglaPrec)

#   # -----------------------------------------------
#   # Calcolo Consenso modificato a causa di eventi
#   # -----------------------------------------------
#   Consenso_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][6][Turno_Prec]

#   # ---------------------------------------------------------------------------------------
#   # Calcolo la somma del Consenso, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------------
#   Consenso_Turno =   Consenso_Carte_Attive \
#                      + Consenso_Eventi

#   # --------------------------------------------------------------------------
#   # Aggiorno Consenso al turno N.
#   # Non è cumulativo: turno per turno sommo rispetto al fondo iniziale 
#   # --------------------------------------------------------------------------
#   Dictionary["Consenso_Totale"][N_giocatore][Turno_N]+=Consenso_Turno

# #===============================================================================
# #     Funzione per aggiornare TUTTE LE STATISTICHE in una volta sola
# #===============================================================================
# def Aggiorna_Statistiche_Totale(Dictionary, N_giocatori, N_turno):
#   if N_turno >=2:
#     Aggiorna_Soldi_Totale(Dictionary, N_giocatori, N_turno)
#     Aggiorna_CO2_Totale(Dictionary, N_giocatori, N_turno)
#     Aggiorna_Potenza_Totale(Dictionary, N_giocatori, N_turno)
#     Aggiorna_Salute_Totale(Dictionary, N_giocatori, N_turno)
#     Aggiorna_Istruzione_Totale(Dictionary, N_giocatori, N_turno)
#     Aggiorna_Consenso_Totale(Dictionary, N_giocatori, N_turno)
    
    


# #===============================================================================
# # Funzione per aggiornare SOLDI all'ultimo turno
# #===============================================================================

# def Aggiorna_Soldi_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2
#   Turno_2Prec = N_turno - 3

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
#   Delta_Soldi_Carte_Comprate = 0
#   Delta_Soldi_Carte_Attive = 0
#   Delta_Soldi_Eventi = 0
#   Delta_Soldi_Commercio = 0
  

#   # -------------------------------------------
#   # Calcolo i soldi spesi per comprare carte
#   # -------------------------------------------

#   # Pesco le carte del turno precedente in "Gestione_Spese" come colonna, riga del turno
#   # Per ciascuna di essa guardo se alla riga precedente c'era scritto lo stesso nome
#   # Se non è vuota la riga precedente e c'è scritto un nome diverso: significa una conversione e posso scontare il prezzo
#   # Poi guardo tutte le altre righe precedenti in corrispondenza di quella carta: se il nome già compariva significa che già era stata pagata in precedenza.

#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Gestione_Carte"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       if SiglaPrec in Carte_Attive_Pre_Partita[Nomi_Giocatori[N_giocatore]]:
#         Delta_Soldi_Carte_Comprate += 0
#       else:
#         if N_turno >= 3:
#           Sigla2Prec =  Dictionary["Gestione_Carte"][N_giocatore][col][Turno_2Prec]
#           if Sigla2Prec in carte_Dictionary and Sigla2Prec != SiglaPrec:
#             Delta_Soldi_Carte_Comprate += sigla_to_Costo_Sconto(SiglaPrec)
#           else:
#             trovata = False
#             for t in range(0, Turno_Prec):
#               if Dictionary["Gestione_Carte"][N_giocatore][col][t] == SiglaPrec:
#                 trovata = True
#                 break
#             if not trovata:
#               Delta_Soldi_Carte_Comprate += sigla_to_Costo(SiglaPrec)
                
#   # ---------------------------------------------------------------------------------------
#   # Calcolo i soldi guadagnati dalle carte che rendono soldi quando sono attive "Ricchezza"
#   # ---------------------------------------------------------------------------------------

#   # Pesco le carte dle turno precedente in "Carte_Attive" come colonna, riga del turno
#   # Guardo la ricchezza di quella carta, che è quanto rende ad averla attiva
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Delta_Soldi_Carte_Attive += sigla_to_Ricchezza(SiglaPrec)
  
#   # -----------------------------------
#   # Calcolo i soldi dovuti agli eventi
#   # -----------------------------------
#   Delta_Soldi_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][1][Turno_Prec]

#   # -----------------------------------
#   # Calcolo i soldi dovuti al commercio
#   # -----------------------------------
#   Delta_Soldi_Commercio += Dictionary["Commercio"][N_giocatore][1][Turno_Prec]

#   # ---------------------------------------------------------------------------------
#   # Calcolo la somma dei soldi, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------
#   Delta_Soldi_Turno = - Delta_Soldi_Carte_Comprate \
#                       + Delta_Soldi_Carte_Attive \
#                       + Delta_Soldi_Eventi \
#                       + Delta_Soldi_Commercio \
#                       + Dictionary["Soldi_Totale"][N_giocatore][Turno_Prec]

#   # ------------------------------------------------------------------------
#   # Aggiorno i soldi al turno N partendo da quelli che aveva ad inizio N-1
#   # ------------------------------------------------------------------------
#   return Delta_Soldi_Turno

# #===============================================================================
# # Funzione per aggiornare la CO2 all'ultimo turno
# #===============================================================================

# def Aggiorna_CO2_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Delta_CO2_Carte_Attive = 0
#   Delta_CO2_Eventi = 0
#   Delta_CO2_Commercio = 0

#   # -------------------------------------------------
#   # Calcolo CO2 emessa in atmosfera da carte attive
#   # -------------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Delta_CO2_Carte_Attive += sigla_to_CO2(SiglaPrec)
  
#   # --------------------------------
#   # Calcolo CO2 dovuta agli eventi
#   # --------------------------------
#   Delta_CO2_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][2][Turno_Prec]

#   # --------------------------------
#   # Calcolo CO2 dovuta al commercio
#   # --------------------------------
#   Delta_CO2_Commercio += Dictionary["Commercio"][N_giocatore][2][Turno_Prec]

#   # ---------------------------------------------------------------------------------
#   # Calcolo la somma della CO2, considerando dove è >/< 0, secondo istruzioni Excel
#   # ---------------------------------------------------------------------------------
#   Delta_CO2_Turno =   Delta_CO2_Carte_Attive \
#                     + Delta_CO2_Eventi \
#                     + Delta_CO2_Commercio\
#                     + Dictionary["CO2_Totale"][N_giocatore][Turno_Prec]

#   # ------------------------------------------------------------------------
#   # Aggiorno CO2 al turno N partendo da quella che aveva ad inizio N-1
#   # ------------------------------------------------------------------------
#   return Delta_CO2_Turno



# #===============================================================================
# # Funzione per aggiornare la POTENZA all'ultimo turno
# #===============================================================================

# def Aggiorna_Potenza_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Potenza_Carte_Attive = 0
#   Potenza_Eventi = 0
#   Potenza_Commercio = 0

#   # ------------------------------------------------------
#   # Calcolo Potenza generata o assorbita da carte attive
#   # ------------------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Potenza_Carte_Attive += sigla_to_Potenza(SiglaPrec)
  
#   # -----------------------------------
#   # Calcolo Potenza dovuta agli eventi
#   # -----------------------------------
#   Potenza_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][3][Turno_Prec]

#   # ------------------------------------
#   # Calcolo Potenza dovuta al commercio
#   # ------------------------------------
#   Potenza_Commercio += Dictionary["Commercio"][N_giocatore][3][Turno_Prec]

#   # ------------------------------------------------------------------------------------
#   # Calcolo la somma della Potenza, considerando dove è >/< 0, secondo istruzioni Excel
#   # A differenza dei Soldi e CO2 non è cumulativa ed è un malus se non è 0
#   # Turno per turno sommo la potenza alla potenza impostata pre partita 
#   # ------------------------------------------------------------------------------------

#   num_Eff = N_giocatore + 1

#   Potenza_Turno =   Potenza_Carte_Attive \
#                     + Potenza_Eventi \
#                     + Potenza_Commercio \
#                     + float(Statistiche_Iniziali_Giocatori[num_Eff]["Potenza Iniziale"])

#   return Potenza_Turno

# #===============================================================================
# # Funzione per aggiornare la SALUTE all'ultimo turno
# #===============================================================================

# def Aggiorna_Salute_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Salute_Carte_Attive = 0
#   Salute_Eventi = 0

#   # -------------------------------------------
#   # Calcolo Salute garantita da carte attive
#   # -------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Salute_Carte_Attive += sigla_to_Delta_Cuori(SiglaPrec)

#   # ---------------------------------------------
#   # Calcolo Salute modificata a causa di eventi
#   # ---------------------------------------------
#   Salute_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][4][Turno_Prec]

#   # ------------------------------------------------------------------------------------
#   # Calcolo la somma della Salute, considerando dove è >/< 0, secondo istruzioni Excel
#   # Aggiorno Salute al turno N.
#   # Non è cumulativa: turno per turno sommo rispetto al fondo iniziale 
#   # ------------------------------------------------------------------------------------
#   num_Eff = N_giocatore + 1

#   Salute_Turno =   Salute_Carte_Attive \
#                    + Salute_Eventi \
#                    + float(Statistiche_Iniziali_Giocatori[num_Eff]["Salute Iniziale"])
  
#   return Salute_Turno

# #===============================================================================
# # Funzione per aggiornare l'ISTRUZIONE all'ultimo turno
# #===============================================================================

# def Aggiorna_Istruzione_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Istruzione_Carte_Attive = 0
#   Istruzione_Eventi = 0

#   # ----------------------------------------------
#   # Calcolo Istruzione garantita da carte attive
#   # ----------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Istruzione_Carte_Attive += sigla_to_Delta_Istruzione(SiglaPrec)

#   # ------------------------------------------------
#   # Calcolo Istruzione modificata a causa di eventi
#   # ------------------------------------------------
#   Istruzione_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][5][Turno_Prec]

#   # ---------------------------------------------------------------------------------------
#   # Calcolo la somma della Istruzione, considerando dove è >/< 0, secondo istruzioni Excel
#   # Aggiorno Istruzione al turno N.
#   # Non è cumulativa: turno per turno sommo rispetto al fondo iniziale 
#   # --------------------------------------------------------------------------

#   num_Eff = N_giocatore + 1

#   Istruzione_Turno =   Istruzione_Carte_Attive \
#                        + Istruzione_Eventi \
#                        + float(Statistiche_Iniziali_Giocatori[num_Eff]["Istruzione Iniziale"])
  
#   return Istruzione_Turno


# #===============================================================================
# # Funzione per aggiornare il CONSENSO all'ultimo turno
# #===============================================================================

# def Aggiorna_Consenso_Ultimo_Turno(Dictionary, N_giocatore, N_turno):
#   Turno_Prec = N_turno - 2

#   # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#   ColMin = 1
#   ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#   RawMin = 0
#   RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]
  
  
  
#   Consenso_Carte_Attive = 0
#   Consenso_Eventi = 0

#   # ---------------------------------------------
#   # Calcolo Consenso garantito da carte attive
#   # ---------------------------------------------
#   for col in range(ColMin, ColMax):
#     SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#     if SiglaPrec in carte_Dictionary:
#       Consenso_Carte_Attive += sigla_to_Delta_Smile(SiglaPrec)

#   # -----------------------------------------------
#   # Calcolo Consenso modificato a causa di eventi
#   # -----------------------------------------------
#   Consenso_Eventi += Dictionary["Effetto_Eventi"][N_giocatore][6][Turno_Prec]

#   # ---------------------------------------------------------------------------------------
#   # Calcolo la somma del Consenso, considerando dove è >/< 0, secondo istruzioni Excel
#   # Aggiorno Consenso al turno N.
#   # Non è cumulativo: turno per turno sommo rispetto al fondo iniziale 
#   # --------------------------------------------------------------------------------------
#   num_Eff = N_giocatore + 1

#   Consenso_Turno =   Consenso_Carte_Attive \
#                     + Consenso_Eventi \
#                     + float(Statistiche_Iniziali_Giocatori[num_Eff]["Consenso Iniziale"])

#   return Consenso_Turno


# #===============================================================================
# #     Funzione per aggiornare TUTTE LE STATISTICHE per l'ultimo turno
# #===============================================================================
# Soldi_Ultimo_Turno = []
# CO2_Ultimo_Turno = []
# Potenza_Ultimo_Turno = []
# Salute_Ultimo_Turno = []
# Istruzione_Ultimo_Turno = []
# Consenso_Ultimo_Turno = []

# def Aggiorna_Statistiche_Ultimo_Turno(Dictionary, N_giocatori, N_turno):
#     for NG in range(0, N_giocatori):
#         Soldi_Ultimo_Turno.append(Aggiorna_Soldi_Ultimo_Turno(Dictionary, NG, N_turno))
#         CO2_Ultimo_Turno.append(Aggiorna_CO2_Ultimo_Turno(Dictionary, NG, N_turno))
#         Potenza_Ultimo_Turno.append(Aggiorna_Potenza_Ultimo_Turno(Dictionary, NG, N_turno))
#         Salute_Ultimo_Turno.append(Aggiorna_Salute_Ultimo_Turno(Dictionary, NG, N_turno))
#         Istruzione_Ultimo_Turno.append(Aggiorna_Istruzione_Ultimo_Turno(Dictionary, NG, N_turno))
#         Consenso_Ultimo_Turno.append(Aggiorna_Consenso_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["Soldi_Totale"][NG].append(Aggiorna_Soldi_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["CO2_Totale"][NG].append(Aggiorna_CO2_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["Potenza_Totale"][NG].append(Aggiorna_Potenza_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["Salute_Totale"][NG].append(Aggiorna_Salute_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["Istruzione_Totale"][NG].append(Aggiorna_Istruzione_Ultimo_Turno(Dictionary, NG, N_turno))
#         Dictionary["Consenso_Totale"][NG].append(Aggiorna_Consenso_Ultimo_Turno(Dictionary, NG, N_turno))


# #===============================================================================
# # Funzione per aggiornare il Punteggio del giocatore turno per turno
# #===============================================================================
# Moltiplicatore_Soldi = 1
# Moltiplicatore_CO2 = -1     # Negativo perché è un malus se si ha CO2 positiva e bonus se CO2 ngativa
# Moltiplicatore_Potenza = -1 # Negativo perché è un malus averne extra o non averne abbastanza (ci sarà abs)
# Moltiplicatore_Salute = 400
# Moltiplicatore_Istruzione = 400
# Moltiplicatore_Consenso = 400

# def Aggiorna_Punteggio_Totale(Dictionary, N_giocatore, N_turno):
#   # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#   Turno_N = N_turno - 1

#   NG = N_giocatore

#   Punteggio_Soldi = Moltiplicatore_Soldi * Dictionary["Soldi_Totale"][NG][Turno_N]
#   Punteggio_CO2 = Moltiplicatore_CO2 * Dictionary["CO2_Totale"][NG][Turno_N]
#   Punteggio_Potenza = Moltiplicatore_Potenza * abs(Dictionary["Potenza_Totale"][NG][Turno_N])
#   Punteggio_Salute = Moltiplicatore_Salute * Dictionary["Salute_Totale"][NG][Turno_N]
#   Punteggio_Istruzione = Moltiplicatore_Istruzione * Dictionary["Istruzione_Totale"][NG][Turno_N]
#   Punteggio_Consenso= Moltiplicatore_Consenso * Dictionary["Consenso_Totale"][NG][Turno_N]
  
#   Punteggio_Tot = Punteggio_Soldi \
#                   + Punteggio_CO2 \
#                   + Punteggio_Potenza \
#                   + Punteggio_Salute \
#                   + Punteggio_Istruzione \
#                   + Punteggio_Consenso

#   Dictionary["Punteggio_Totale"][NG][Turno_N]*=0
#   Dictionary["Punteggio_Totale"][NG][Turno_N]+=Punteggio_Tot



# Punteggio_Ultimo_Turno = []

# def Aggiorna_Punteggio_Ultimo_Turno(Dictionary, N_giocatori):
#   if Soldi_Ultimo_Turno:
#     for NG in range(N_giocatori):
#       Punteggio_Soldi = Moltiplicatore_Soldi * Soldi_Ultimo_Turno[NG]
#       Punteggio_CO2 = Moltiplicatore_CO2 * CO2_Ultimo_Turno[NG]
#       Punteggio_Potenza = Moltiplicatore_Potenza * abs(Potenza_Ultimo_Turno[NG])
#       Punteggio_Salute = Moltiplicatore_Salute * Salute_Ultimo_Turno[NG]
#       Punteggio_Istruzione = Moltiplicatore_Istruzione * Istruzione_Ultimo_Turno[NG]
#       Punteggio_Consenso= Moltiplicatore_Consenso * Consenso_Ultimo_Turno[NG]
    
#       Punteggio_Tot =   Punteggio_Soldi \
#                       + Punteggio_CO2 \
#                       + Punteggio_Potenza \
#                       + Punteggio_Salute \
#                       + Punteggio_Istruzione \
#                       + Punteggio_Consenso
      
#       Punteggio_Ultimo_Turno.append(Punteggio_Tot)
#       Dictionary["Punteggio_Totale"][NG].append(Punteggio_Tot)
      
#     return Punteggio_Ultimo_Turno


# #===========================================
# # Funzione Controllo Statistiche e Potenza
# #===========================================
# def Controllo_Statistiche_E_Potenza(Dictionary, N_giocatore, N_turno):
#   if N_turno >= 2:
#     Nome_Giocatore=Nomi_Giocatori[N_giocatore]

#     # Per selezionare l'N esimo turno, nel Dictionary devo togliere 1
#     Turno_N = N_turno - 1
#     Turno_Prec = Turno_N - 1

#     # Numero di colonne vanno da 1 a Max; invece le righe da 0 a Max-1
#     ColMin = 1
#     ColMax = ColMin + Dictionary["Carte_Attive"][N_giocatore].shape[1]
#     RawMin = 0
#     RawMax = RawMin + Dictionary["Carte_Attive"][N_giocatore].shape[0]

#     #### CONTROLLO DELLE STATISTICHE ####

#     Salute_Carte_Attive = []
#     Istruzione_Carte_Attive = []
#     Consenso_Carte_Attive = []
#     Lista_Carte_Attive = []

#     for col in range(ColMin, ColMax):
#       SiglaPrec = Dictionary["Carte_Attive"][N_giocatore][col][Turno_Prec]
#       if SiglaPrec in carte_Dictionary:
#         Salute_Carte_Attive.append(sigla_to_Delta_Cuori(SiglaPrec))
#         Istruzione_Carte_Attive.append(sigla_to_Delta_Istruzione(SiglaPrec))
#         Consenso_Carte_Attive.append(sigla_to_Delta_Smile(SiglaPrec))
#         Lista_Carte_Attive.append(SiglaPrec)

#     Salute_Giocatore = Dictionary["Salute_Totale"][N_giocatore][Turno_N]
#     Istruzione_Giocatore = Dictionary["Istruzione_Totale"][N_giocatore][Turno_N]
#     Consenso_Giocatore = Dictionary["Consenso_Totale"][N_giocatore][Turno_N]

#     Lista_Dis_Stat = []
#     for i in range(0, len(Lista_Carte_Attive)):

#       if Salute_Carte_Attive[i] > Salute_Giocatore:
#         Lista_Dis_Stat.append(Lista_Carte_Attive[i])

#       if Istruzione_Carte_Attive[i] > Istruzione_Giocatore:
#         Lista_Dis_Stat.append(Lista_Carte_Attive[i])

#       if Consenso_Carte_Attive[i] > Consenso_Giocatore:
#         Lista_Dis_Stat.append(Lista_Carte_Attive[i])

#     Lista_Dis_Stat_No_Doubles = list(set(Lista_Dis_Stat))
#     if Lista_Dis_Stat_No_Doubles:
#       print("⚠️ WARNING ❤️‍🩹🎓😊: ", Nome_Giocatore,  "deve disattivare per statistiche insufficienti:\n", Lista_Dis_Stat_No_Doubles)


#     #### CONTROLLO DELLA POTENZA ####
#     Potenza_Giocatore = Dictionary["Potenza_Totale"][N_giocatore][Turno_N]
#     if Potenza_Giocatore > 0:
#       print("⚠️ WARNING 🔋: ", Nome_Giocatore, "sta sprecando energia.")
#     elif Potenza_Giocatore < 0:
#       print("⚠️ WARNING 🔋: ", Nome_Giocatore, "necessita energia.")




# # ================================================================
# # TABELLA PER SITUAZIONE INIZIALE CON ANCHE PRINT DI CARTE ATTIVE
# # ================================================================

def Mostra_Tabella_Statistiche_Iniziali(out, avvia_primo_turno, Nazioni):
    
    with out:

        columns = ( "Nazione", "Soldi Totale", "CO2 Totale", "Potenza Totale",\
                        "Salute Totale", "Istruzione Totale", "Consenso Totale")
        
        data = []

        for NG in range(0, len(Nazioni)):
            num_Eff = NG+1
            # Valori attuali
            soldi = float(Statistiche_Iniziali_Giocatori[num_Eff]["Budget iniziale"])
            co2 = float(Statistiche_Iniziali_Giocatori[num_Eff]["CO2 iniziale"])
            potenza = 0 #float(Statistiche_Iniziali_Giocatori[num_Eff]["Potenza iniziale"])
            salute = float(Statistiche_Iniziali_Giocatori[num_Eff]["Salute iniziale"])
            istruzione = float(Statistiche_Iniziali_Giocatori[num_Eff]["Istruzione iniziale"])
            consenso = float(Statistiche_Iniziali_Giocatori[num_Eff]["Consenso iniziale"])

            data.append([ Nazioni[NG], f"{soldi:.2f}", f"{co2:.2f}", f"{potenza:.2f}",\
                            f"{salute:.2f}", f"{istruzione:.2f}", f"{consenso:.2f}", ])

        table = tabulate(data, headers=columns, tablefmt="pretty")
        COLOR = "\033[94m"
        RESET = "\033[0m" 
        print(COLOR + "\n" + "="*27 + RESET)
        print(COLOR + f"   STATISTICHE INIZIALI " + RESET)
        print(COLOR + "="*27 + "\n" + RESET)
        for line in table.split("\n"): 
            print(COLOR + line + RESET) 
        print("\n")


        button = widgets.Button(
        description="Sincronizza situazione iniziale",
        button_style='',
        layout=widgets.Layout(width='300px', height='50px', margin='10px 0px 10px 0px'),
        style={'button_color': 'yellow', 'font_weight': 'bold'})

        button.on_click(avvia_primo_turno)
        display(button)




# # ======================================
# # TABELLA PER QUALUNQUE TURNO DI GIOCO 
# # ======================================

# # Mostra la tabella di inizio turno.
# # Se il turno è l'ultimo, dopo aver mostrato la tabella si deve fermare tutto;
# # mostro quindi una frase, del tipo "dopo aver giocato questo turno verranno mostrati i punteggi finali"
# # "Continuare? (Digita qualcosa quando online è stato aggiornato tutto...)"
# # Faccio giocare il turno dai giocatori aggiornando i google sheets.
# # Digito qualcosa e solo a quel punto devo chiamare le funzioni che aggiornano tutto,
# # ma questa volta passando come argomento "Turno_Max+1" in modo che si aggiorni anche l'ultimo turno.

# def Mostra_Tabella_Inizio_Turno(out, Dictionary, Giocatori, Nazioni, N_turno, N_Max_Turni):
#     global estinzione

#     with out:

#         columns = ( "Giocatore", "Nazione", "Soldi Totale", "CO2 Totale", "Potenza Totale",\
#                     "Salute Totale", "Istruzione Totale", "Consenso Totale")
#         data = []

#         CO2_global = 0

#         for NG in range(0, len(Giocatori)):
#             # Valori attuali
#             soldi = Dictionary["Soldi_Totale"][NG][N_turno-1]
#             co2 = Dictionary["CO2_Totale"][NG][N_turno-1]
#             potenza = Dictionary["Potenza_Totale"][NG][N_turno-1]
#             salute = Dictionary["Salute_Totale"][NG][N_turno-1]
#             istruzione = Dictionary["Istruzione_Totale"][NG][N_turno-1]
#             consenso = Dictionary["Consenso_Totale"][NG][N_turno-1]

#             # Riga stato attuale
#             data.append([ Giocatori[NG], Nazioni[NG], f"{soldi:.2f}", f"{co2:.2f}", f"{potenza:.2f}",\
#                         f"{salute:.2f}", f"{istruzione:.2f}", f"{consenso:.2f}", ])
            
#             # Calcolo la CO2 globale
#             CO2_global += co2
         

#         # --- Stampa tabelle (stile pretty) ---
#         table = tabulate(data, headers=columns, tablefmt="pretty")
        
#         # Mostra tabella turno precedente
#         if N_turno == 1:
#             prev_data = []
#             for NG in range(0, len(Giocatori)):
#                 num_Eff = NG+1
#                 soldi_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["Soldi Iniziali"])
#                 co2_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["CO2 Iniziale"])
#                 potenza_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["Potenza Iniziale"])
#                 salute_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["Salute Iniziale"])
#                 istruzione_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["Istruzione Iniziale"])
#                 consenso_prev = float(Statistiche_Iniziali_Giocatori[num_Eff]["Consenso Iniziale"])

#                 prev_data.append([Giocatori[NG], Nazioni[NG], f"{soldi_prev:.2f}", f"{co2_prev:.2f}", 
#                                     f"{potenza_prev:.2f}", f"{salute_prev:.2f}", 
#                                     f"{istruzione_prev:.2f}", f"{consenso_prev:.2f}"])
            
#             prev_table = tabulate(prev_data, headers=columns, tablefmt="pretty") 
#             COLOR = "\033[37m\033[2m"
#             RESET = "\033[0m" 
#             print(COLOR + "(Situazione iniziale)\n" + RESET)
#             for line in prev_table.split("\n"): 
#                 print(COLOR + line + RESET) 
#             print("\n")

#         if N_turno > 1:
#             prev_data = []
#             for NG in range(len(Giocatori)):
#                 soldi_prev = Dictionary["Soldi_Totale"][NG][N_turno-2]
#                 co2_prev = Dictionary["CO2_Totale"][NG][N_turno-2]
#                 potenza_prev = Dictionary["Potenza_Totale"][NG][N_turno-2]
#                 salute_prev = Dictionary["Salute_Totale"][NG][N_turno-2]
#                 istruzione_prev = Dictionary["Istruzione_Totale"][NG][N_turno-2]
#                 consenso_prev = Dictionary["Consenso_Totale"][NG][N_turno-2]

#                 prev_data.append([Giocatori[NG], Nazioni[NG], f"{soldi_prev:.2f}", f"{co2_prev:.2f}", 
#                                     f"{potenza_prev:.2f}", f"{salute_prev:.2f}", 
#                                     f"{istruzione_prev:.2f}", f"{consenso_prev:.2f}"])
            
#             prev_table = tabulate(prev_data, headers=columns, tablefmt="pretty") 
#             COLOR = "\033[37m\033[2m"
#             RESET = "\033[0m" 
#             print(COLOR + "(Turno precedente)\n" + RESET)
#             for line in prev_table.split("\n"): 
#                 print(COLOR + line + RESET) 
#             print("\n")

#         print(f"Tabella turno {N_turno}:\n")
#         print(table, "\n")
#         Mostra_Carte_Attive(Dictionary,Giocatori, N_turno)

#         if N_turno == N_Max_Turni:
#             print("Dopo aver giocato questo turno verranno mostrati i punteggi finali")
#             print("Dopo che i giocatori hanno giocato l'ultimo turno: PREMERE il pulsante per aggiornare i punteggi.")
            
#             button = widgets.Button(
#             description="Aggiorna punteggi ultimo turno",
#             button_style='',
#             layout=widgets.Layout(width='300px', height='50px', margin='10px 0px 10px 0px'),
#             style={'button_color': 'blue', 'font_weight': 'bold'})

#             # Funzione da eseguire al click
#             def on_button_click(b):
#                 with out:
#                     Aggiorna_Statistiche_Ultimo_Turno(Dictionary, len(Giocatori), N_Max_Turni+1)
#                     Aggiorna_Punteggio_Ultimo_Turno(Dictionary, len(Giocatori))
#                     print("Ho aggiornato i punteggi finali.")
#                     print("PREMERE il pulsante per concludere la partita.")

#             button.on_click(on_button_click)
#             display(button)

#         # Mostro pop-up della situazione globale di CO2
#         morte_globale = mostra_popup_condizionato(CO2_global, N_turno,N_Max_Turni)
#         if morte_globale:
#             estinzione = True
#             COLOR = "\033[91m"
#             RESET = "\033[0m" 
#             print(COLOR + "\n" + "X"*45 + RESET)
#             print("☠️ PARTITA conclusa per estinzione di massa")
#             print(COLOR + "X"*45 + "\n" + RESET)                
#             return True # notifica che il gioco deve arrestarsi


'''
Gioco vero e proprio
'''
# ============================================================ 
# CONTENITORE UNICO PER L'OUTPUT DEL GIOCO 
# ============================================================ 

output_grafica = widgets.Output()   #?

# Flag di interruzione partita a causa di superamento livello respirabile CO2
#estinzione = False

# ============================================================ 
# INIZIALIZZAZIONE DATI GIOCATORI 
# ============================================================ 

# Definisco un dictionary dei dati dei giocatori contenente tutto lo storico dei turni
Dati_giocatori = {
    "Gestione_carte": [],
    "Effetto_eventi": [],
    "Commercio": [],
    "Carte_Attive": [],
    "Soldi_Totale": [],
    "CO2_Totale": [],
    "Potenza_Totale": [],
    "Salute_Totale": [],
    "Istruzione_Totale": [],
    "Consenso_Totale" : [],
    "Punteggio_Totale" : []
}
#### ottimizzabile perchè riempimento dizionario senza senso

# print('1',Dati_giocatori)


# Inizializzo il dictionary e le carte attive dei giocatori

for key in Dati_giocatori: 
    Dati_giocatori[key] = [[] for _ in range(Num_Giocatori)]

for nG in range(Num_Giocatori):
    READ_file = PATHFILE_giocatori[nG]
    Inizializza_Statistiche(Dati_giocatori, nG, N_Turni)

# print('2',Dati_giocatori)

###Inizializzazione Tabelle e avvio primo turno
def avvia_primo_turno(b): 
    with output_grafica: 
        clear_output() 
        #esegui_turno(turno) 
        #mostra_pulsanti_fine_turno()

# ===============================================================================================================
# Struttura codice:
# Ciclo sui turni (gestione mediante pulsanti)
# Ad ogni turno ciclo sui giocatori e aggiorno i punti mediante funzioni specifiche.
# ============================================================================================================== 
# Per tutti i turni tranne il primo:
# 1) Sincronizzo il Dictionary per tutti i giocatori
# 2) Aggiorno statistiche dei giocatori calcolando statistiche e punteggi
# 3) Mostro tabella con statistiche di inizio turno
# 4) Faccio giocare i giocatori nel mondo reale
# 5) Clicco pulsante per passare a turno successivo: se è l'ultimo turno Aggiorno le statistiche.
# Oss: supponiamo che si interrompa una partita. I dati saranno cmq salvati online nei google sheet.
#       Quindi, facendo ripartire da capo questo Notebook e continuando a premere il pulsante "Turno Successivo"
#       fino a dove si era interrotto, sono in grado di ripercorrere la partita fino ad allora giocata
# ===============================================================================================================

# =========================
# PARAMETRI DEL GIOCO
# =========================

MAX_TURNI = N_Turni
turno = 1

# =========================
# LOGICA DEL TURNO
# =========================

# def esegui_turno(turno):

#     # Mostro numero di turno
#     print("\n" + "="*20)
#     print(f"   TURNO {turno}")
#     print("="*20 + "\n")

#     # Sincronizzo il Dictionary per tutti i giocatori
#     for nG in range(Num_Giocatori):
#         READ_file = PATHFILE_giocatori[nG]
#         Sincronizza_Dictionary(Dati_giocatori, nG, READ_file)
#         Sincronizza_Carte_Attive(Dati_giocatori, nG)
        
#     for nG in range(Num_Giocatori):
#         Aggiorna_Statistiche_Totale(Dati_giocatori, nG, turno)
#         Aggiorna_Punteggio_Totale(Dati_giocatori, nG, turno)
#         Controllo_Statistiche_E_Potenza(Dati_giocatori, nG, turno)
#     #print(Dati_giocatori["Soldi_Totale"][0])
    
#     morte = Mostra_Tabella_Inizio_Turno(out, Dati_giocatori, Nomi_Giocatori, Nazioni_Corrispondenti, turno, MAX_TURNI)
#     if morte:
#         return
    
# # =========================
# # AZIONI DEI PULSANTI
# # =========================
# def turno_successivo(b):
#     global turno
#     turno += 1

#     with out:
#         clear_output()

#         if turno > MAX_TURNI:
#             print("🏁 Partita di Poweri Noi! terminata. \nGrazie per aver giocato!")
#             return

#         esegui_turno(turno)
#         mostra_pulsanti_fine_turno()

# def chiedi_uscita(b):
#     with out:

#         testo = widgets.HTML("<b>Sei sicuro di voler uscire dalla partita?</b>")

#         btn_si = widgets.Button(description="Sì", button_style="danger")
#         btn_no = widgets.Button(description="No", button_style="success")

#         btn_si.on_click(esci_partita)
#         btn_no.on_click(annulla_uscita)

#         display(widgets.VBox([testo, widgets.HBox([btn_si, btn_no])]))

# def esci_partita(b):
#     with out:
#         clear_output()
#         print("❌ Partita terminata manualmente.")

# def annulla_uscita(b):
#     with out:
#         clear_output()
#         esegui_turno(turno)
#         mostra_pulsanti_fine_turno()

# # =========================
# # GUI FINE TURNO
# # =========================
# def mostra_pulsanti_fine_turno():
#     global turno, estinzione

#     if estinzione:
#         print("Faber est suae quisque fortunae.")
#         return

#     # Cambia testo se siamo all'ultimo turno
#     if turno == MAX_TURNI:
#         btn_next = widgets.Button(
#             description="Concludi",
#             button_style="success"
#         )
#     else:
#         btn_next = widgets.Button(
#             description="Turno successivo",
#             button_style="success"
#         )

#     btn_exit = widgets.Button(
#         description="Esci dalla partita",
#         button_style="danger"
#     )

#     btn_next.on_click(turno_successivo)
#     btn_exit.on_click(chiedi_uscita)

#     display(widgets.HBox([btn_next, btn_exit]))

# # =========================
# # AVVIO DEL GIOCO
# # =========================
display(output_grafica)

with output_grafica:
    clear_output()
    Mostra_Tabella_Statistiche_Iniziali(output_grafica, avvia_primo_turno, Nazioni_Corrispondenti)

