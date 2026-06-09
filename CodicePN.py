import os
import re
import funzioni
import pandas as pd

#from openpyxl import load_workbook #messo in funzioni
from concurrent.futures import ThreadPoolExecutor
#import ipywidgets as widgets
#from IPython.display import display, clear_output
import tkinter as tk
from tkinter import messagebox
#from tabulate import tabulate #messo in funzioni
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

    nazione_giocatore = str(prima_riga["Nome nazione"]).strip()

    if nazione_giocatore == "":
        raise ValueError(
            f"Errore nel file '{filename}': Nome Giocatore o Nome Nazione mancante.\n"
            f"Aggiungere il nome e la nazione prima di continuare."
        )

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
  

#### fin qui tutto ok
    
'''   
Lettura dei dataframe di partenza per controllare il numero di turni
'''

# Lista dei fogli che ci interessano
fogli_controllo = ["Gestione carte", "Effetto eventi", "Commercio"]

# Lista dei file Excel dei giocatori
solo_file = [f for _, f in file_giocatori]

# Lettura parallela dei file
risultati = {}
with ThreadPoolExecutor() as executor:
    futures = [executor.submit(funzioni.conta_righe_excel, f, 1, fogli_controllo) for f in solo_file]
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

'''
Gioco vero e proprio
'''
# ============================================================ 
# CONTENITORE UNICO PER L'OUTPUT DEL GIOCO 
# ============================================================ 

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

print(Statistiche_Iniziali_Giocatori)
# Inizializzo il dictionary e le carte attive dei giocatori

for key in Dati_giocatori: 
    Dati_giocatori[key] = [[] for _ in range(Num_Giocatori)]

for nG in range(Num_Giocatori):
    READ_file = PATHFILE_giocatori[nG]
    funzioni.Inizializza_Statistiche(Dati_giocatori, nG, N_Turni, Statistiche_Iniziali_Giocatori)

MAX_TURNI = N_Turni
turno = 1

root = tk.Tk()
root.title("Gestione partita - Poweri Noi")
root.geometry("850x400")
    
def avvia_primo_turno(): 
    for widget in root.winfo_children():
        widget.destroy()
    label_turno = tk.Label(root, text=f"Turno {turno} avviato!", font=("Arial", 18, "bold"))
    label_turno.pack(pady=50)
    
    #esegui_turno(turno) 
    #mostra_pulsanti_fine_turno()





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

funzioni.Mostra_Tabella_Statistiche_Iniziali(root, avvia_primo_turno, Nazioni_Corrispondenti, Statistiche_Iniziali_Giocatori)

root.mainloop()
