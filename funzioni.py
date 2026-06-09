from openpyxl import load_workbook
from tabulate import tabulate
#import ipywidgets as widgets #non si usano più da terminale
#from IPython.display import display
import tkinter as tk

def conta_righe_excel(file_path, righe_intestazione, fogli_controllo):    ## questa funzione potrebbe non servire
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

#------------------------------------------------------------------------

def Inizializza_Statistiche(Dictionary, num_Giocatore, NMAX, Statistiche_Iniziali_Giocatori):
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

#------------------------------------------------------------------------
def Mostra_Tabella_Statistiche_Iniziali(finestra, avvia_primo_turno, Nazioni, Statistiche_Iniziali_Giocatori):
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

    table_str = tabulate(data, headers=columns, tablefmt="pretty")

    titolo = tk.Label(finestra, text="STATISTICHE INIZIALI", font=("TkHeadingFont", 16, "bold"), fg="blue")
    titolo.pack(pady=15)
    text_area = tk.Text(finestra, height=12, width=150, font=("TkFixedFont", 10))
    text_area.insert(tk.END, table_str)
    text_area.config(state=tk.DISABLED)
    text_area.pack(padx=20, pady=10)
    button = tk.Button(finestra, text="Sincronizza situazione attuale", bg="yellow", font=("Arial", 12, "bold"), command = avvia_primo_turno)
    button.pack(pady=20)
   
