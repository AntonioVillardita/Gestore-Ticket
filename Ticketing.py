from customtkinter import *
from CTkMessagebox import *
from CTkTable import *
import fitz  # PyMuPDF
import win32com.client # Convertire Excel in PDF
import win32api
import win32print
from openpyxl import load_workbook, Workbook
import sqlite3
from datetime import datetime
from PIL import Image
import os
import shutil
import traceback
# from spellchecker import SpellChecker
# import re
# import random
# from faker import Faker

app1 = CTk()
app1.title("Gestore Ticket")
set_appearance_mode("dark")

# Inserisci quì il percorso della tua icona/Logo per la finestra
# app1.iconbitmap("media/favicon.ico")

# Centramento Finestra #
w, h = 600, 810 # 740 iniziale
ws = app1.winfo_screenwidth()
hs = app1.winfo_screenheight()
x, y = (ws/2 - w/2), (hs/2 - h/2)
app1.geometry(f"{w}x{h}+{int(x)}+{int(y)}")

#################### SCRIPT ####################

# falso = Faker("it_IT")

# Inizializziamo il correttore con Italiano e Inglese insieme
# correttore = SpellChecker(language=['it', 'en'])

##### ----- CONFIGURAZIONE BACKUP DINAMICA ----- #####
# Trova automaticamente la cartella dell'utente corrente
HOME_UTENTE = os.path.expanduser("~") 
PERCORSO_BACKUP = os.path.join(HOME_UTENTE, "Music")

counter_TKT = "counter_TKT.txt"
file_excel = "Tutti_i_Ticket.xlsx"
CARTELLA_DATI = "files"

# Crea la cartella "files" se non esiste
if not os.path.exists(CARTELLA_DATI):
    os.makedirs(CARTELLA_DATI)
    CTkMessagebox(title="Conferma", icon="check", message=f"Cartella '{CARTELLA_DATI}' creata!")

# Percorsi completi dei file dentro le loro cartelle
db_clienti = os.path.join(CARTELLA_DATI, "clienti.db")
db_ticket = os.path.join(CARTELLA_DATI, "ticket.db")
counter_TKT_path = os.path.join(CARTELLA_DATI, "counter_TKT.txt")
file_excel_path = os.path.join(CARTELLA_DATI, "Tutti_i_Ticket.xlsx")
ticket_template_excel = os.path.join(CARTELLA_DATI, "ticket_template.xlsx")

# Creazione inizializzazione di entrambi i DB
conn_clie = sqlite3.connect(db_clienti)
curs_clie = conn_clie.cursor()
conn_ticket = sqlite3.connect(db_ticket)
curs_ticket = conn_ticket.cursor()

# Apertura della Tabella "clienti" da "clienti.db"
curs_clie.execute('''CREATE TABLE IF NOT EXISTS clienti (
    id INTEGER PRIMARY KEY, 
    cliente TEXT, 
    cellulare TEXT, 
    email TEXT, 
    pIva TEXT, 
    indirizzo TEXT)''')

# Apertura della Tabella "ticket" da "ticket.db"
curs_ticket.execute('''CREATE TABLE IF NOT EXISTS ticket (
        id INTEGER PRIMARY KEY, 
        oggetto TEXT, 
        data_ TEXT, 
        cliente TEXT, 
        assegnatario TEXT, 
        tkt_richiesta TEXT,
        stato TEXT,
        box_richiesta TEXT,
        lavoro TEXT,
        acconto TEXT,
        totale TEXT)''')

#  Creazione iniziale del file "Tutti_i_Ticket.xlsx" SE NON esiste + Header
if os.path.exists(file_excel_path):
    wB_all_fatt = load_workbook(file_excel_path)
    wS_all_fatt = wB_all_fatt.active
else:
    wB_all_fatt = Workbook()
    wS_all_fatt = wB_all_fatt.active
    wS_all_fatt.append(["OGGETTO", "DATA", "CLIENTE", "ASSEGNATARIO", "N° RICHIESTA", "STATO", "RICHIESTA", "LAVORO", "ACCONTO", "TOTALE"])
    wB_all_fatt.save(file_excel_path)
    CTkMessagebox(title="Conferma", icon="check", message=f"File '{file_excel}' creato!")
    
# Creazione iniziale del file "counter_TKT.txt" SE NON esiste + inserimento valore "0"
if not os.path.exists(counter_TKT_path):
    with open(counter_TKT_path, "w") as f:
        f.write("0")
    CTkMessagebox(title="Conferma", icon="check", message=f"File '{counter_TKT}' creato!")

# Globale Memorizzazione degli Stati Iniziali
ritardo_ricerca_clienti = None
ritardo_ricerca_Ticket = None
nome_cliente_originale = None  # Memorizza il nome prima della modifica
id_ticket_in_modifica = None # Memorizza l'ID RICHIESTA del ticket da modificare
tabella = None # Memorizza lo stato iniziale della tabella Storico Ticket
pagina_attuale = 0

def backup_automatico_settimanale():
    # Percorso del file .txt che funge da memoria
    percorso_log_backup = os.path.join(CARTELLA_DATI, "ultimo_backup.txt")
    # Nome della NUOVA cartella da creare
    nome_nuova_cartella = "Backup_DB"
    # Unione del percorso iniziale con la nuova cartella
    percorso_finale = os.path.join(PERCORSO_BACKUP, nome_nuova_cartella)

    oggi = datetime.now()
    data_oggi = oggi.strftime("%d-%m-%Y")
    
    if oggi.weekday() == 1: # Martedi
        
        # 2. Controllo della data di backup nel .txt
        if os.path.exists(percorso_log_backup):
            with open(percorso_log_backup, "r") as f:
                ultima_data_registrata = f.read().strip()
                if ultima_data_registrata == data_oggi:
                    # Se le date coincidono, salta il backup
                    return
        # 3. Altrimenti procede al backup
        try:
            # Creazione cartella (se non esiste)
            if not os.path.exists(percorso_finale):
                # Percorso della cartella finale
                os.makedirs(percorso_finale, exist_ok=True)

            file_da_salvare = [db_ticket, db_clienti, file_excel_path, counter_TKT_path]

            for percorso_file in file_da_salvare:
                if os.path.exists(percorso_file):
                    # PRENDO SOLO IL NOME DEL FILE
                    nome_file_solo = os.path.basename(percorso_file)
                    # UNISCO IL PERCORSO DI DESTINAZIONE
                    punto_di_arrivo = os.path.join(percorso_finale, nome_file_solo)
                    shutil.copy2(percorso_file, punto_di_arrivo)
                    
            # 4. AGGIORNIAMO LA MEMORIA: Scriviamo la data di oggi nel file
            with open(percorso_log_backup, "w") as f:
                f.write(data_oggi)
                    
            CTkMessagebox(title="Conferma", icon="check", message=f"Backup Automatico eseguito con successo in: {percorso_finale}")
        except Exception as e:
            CTkMessagebox(title="Errore", icon="cancel", message=f"Errore durante il Backup Automatico: {e}")

# Chiamata automatica all'avvio del programma
backup_automatico_settimanale()

def backup_manuale():
    # Nome della NUOVA cartella da creare
    nome_nuova_cartella = "Backup_DB"
    
    # Unione del percorso iniziale con la nuova cartella
    percorso_finale = os.path.join(PERCORSO_BACKUP, nome_nuova_cartella)
    
    try:
        # Creazione cartella (se non esiste)
        if not os.path.exists(percorso_finale):
            # Percorso della cartella finale
            os.makedirs(percorso_finale, exist_ok=True)

        # Usa le variabili che contengono i percorsi completi
        file_da_salvare = [db_ticket, db_clienti, file_excel_path, counter_TKT_path]

        for percorso_file in file_da_salvare:
            if os.path.exists(percorso_file):
                # Estraggo solo il nome del file dal percorso completo
                nome_file_solo = os.path.basename(percorso_file)
                # UNISCO IL PERCORSO DI DESTINAZIONE
                punto_di_arrivo = os.path.join(percorso_finale, nome_file_solo)
                shutil.copy2(percorso_file, punto_di_arrivo)
                
        CTkMessagebox(title="Conferma", icon="check", message=f"Backup Manuale eseguito correttamente in: {percorso_finale}")
    except Exception as e:
        CTkMessagebox(title="Errore", icon="cancel", message=f"Errore durante il Backup Manuale: {e}")

def controlla_formato_campi():
    nome = brr_Cliente.get().strip()
    cell = brr_Cellulare.get().strip()
    acconto = barra_accontoCliente.get().strip()
    totale = barra_TotPagare.get().strip()

    # 1. Verifica che il campo Cliente contenga solo lettere, numeri, spazi e apostrofi
    stringa_pulita = nome.replace(" ", "").replace("'", "")
    if not stringa_pulita or not stringa_pulita.isalnum():
        CTkMessagebox(
            title="Errore",
            message="Il campo 'Cliente' può contenere solo lettere, numeri, spazi e apostrofi.",
            icon="cancel"
        )
        return False

    # 2. Verifica Cellulare (solo se compilato)
    if cell and not cell.isdigit():
        CTkMessagebox(
            title="Errore",
            message="Il campo 'Cellulare' deve contenere solo numeri.",
            icon="cancel"
        )
        return False

    # 3. Verifica Prezzi (solo numerici se presenti)
    for etichetta, valore in [("Acconto", acconto), ("Totale", totale)]:
        if valore and not valore.replace(".", "", 1).isdigit():
            CTkMessagebox(
                title="Errore",
                message=f"Il campo '{etichetta}' deve essere numerico.",
                icon="cancel"
            )
            return False

    return True

def valida_campi(*args):
    # Gestisce l'abilitazione dei tasti distinguendo nettamente tra Modifica e Creazione
    global nome_cliente_originale
    
    # --- BLOCCO PROTEZIONE ANAGRAFICA IN MODIFICA ---
    if id_ticket_in_modifica:
        # Controlla se i campi anagrafici sono diversi dallo stato di validazione consentito
        tentativo_modifica_cliente = brr_Cliente.get() != nome_cliente_originale
        tentativo_altri_campi = any([
            brr_Cellulare.get() != "",
            brr_eMail.get() != "",
            brr_pIva.get() != "",
            brr_indirizzo.get() != ""
        ])

        if tentativo_modifica_cliente or tentativo_altri_campi:
            CTkMessagebox(title="Azione non consentita", 
                          message="Durante la modifica di un ticket non è possibile modificare i dati anagrafici", 
                          icon="warning")
            
            # Pulizia e ripristino barra cliente
            brr_Cliente.delete(0, END)
            brr_Cliente.insert(0, nome_cliente_originale)
            
            # Svuota gli altri campi anagrafici
            for widget in [brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo]:
                widget.delete(0, END)
            return # Interrompo l'esecuzione per evitare loop di validazione
    
    cliente = brr_Cliente.get().strip()
    ogg = brr_oggetto.get().strip()
    assegnatario = box_Assegnatario.get()
    stato = box_Stato.get()
    richiesta = box_Richiesta.get("1.0", "end-1c").strip()
    acconto = barra_accontoCliente.get().strip()
    totale = barra_TotPagare.get().strip()
    lavoro = box_lavoroSvolto.get("1.0", "end-1c").strip()

    # --- LOGICA MODIFICA TICKET ---
    if id_ticket_in_modifica:
        if btn_Ticket.cget("state") != "disabled":
            btn_Ticket.configure(state="disabled", fg_color="#434343")

        modifica_valida = all([cliente, ogg, assegnatario, stato, richiesta]) and (acconto or totale)
        nuovo_stato_mod = "normal" if modifica_valida else "disabled"
        nuovo_colore_mod = "green" if modifica_valida else "transparent"
        
        if btn_modifica_ticket.cget("state") != nuovo_stato_mod:
            btn_modifica_ticket.configure(state=nuovo_stato_mod, fg_color=nuovo_colore_mod)
            
        # [PUNTO 4] Il ticket è caricato dallo storico pronto alla modifica
        lbl_modalitaCorrente.configure(text="Modifica Dati Ticket")

    # --- LOGICA CREAZIONE STANDARD (Nuovo Ticket / Nuovo Cliente) ---
    else:
        scrivendo_ticket = any([ogg, richiesta, lavoro, acconto, totale])
        stato_utente = "normal" if (cliente and not scrivendo_ticket) else "disabled"
        colore_utente = "#1f538d" if stato_utente == "normal" else "transparent"
        
        if btn_utente.cget("state") != stato_utente:
            btn_utente.configure(state=stato_utente, fg_color=colore_utente)

        ticket_valido = all([cliente, ogg, richiesta]) and (acconto or totale)
        nuovo_stato_tkt = "normal" if ticket_valido else "disabled"
        
        if btn_Ticket.cget("state") != nuovo_stato_tkt:
            btn_Ticket.configure(state=nuovo_stato_tkt, fg_color="#004BFF" if ticket_valido else "#434343")
            btn_anteprima.configure(state=nuovo_stato_tkt)

        # --- GESTIONE DINAMICA TEXT LABEL MODALITÀ ---
        # Controlliamo in ordine di priorità quale modalità mostrare basandoci sullo stato attuale
        if btn_Ticket.cget("state") == "normal" or btn_anteprima.cget("state") == "normal":
            # [PUNTO 3] I campi per emettere il ticket sono pronti
            lbl_modalitaCorrente.configure(text="Emissione Nuovo Ticket")
        elif btn_utente.cget("state") == "normal":
            # [PUNTO 1 & 2] Verifichiamo se il cliente proviene da una ricerca a DB o da una digitazione manuale
            if brr_ricercaCliente.get().strip() == "" and nome_cliente_originale is not None:
                lbl_modalitaCorrente.configure(text="Modifica Dati Cliente")
            else:
                lbl_modalitaCorrente.configure(text="Registrazione Dati Nuovo Cliente")
        else:
            # Se tutti i campi principali vengono cancellati, resetta la voce
            lbl_modalitaCorrente.configure(text="Nessuna Modalità in Corso...")

def mostra_anteprima_storico_ticket(num_ticket):
    # 1. Recupero dati dal Database "ticket.db"
    conn = sqlite3.connect(db_ticket)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM ticket WHERE tkt_richiesta = ?", (num_ticket,))
    tkt = cursor.fetchone()
    conn.close()

    if not tkt: return
    
    # Recuperiamo il nome del cliente dal ticket (indice 2 nel database ticket)
    nome_cliente_ticket = str(tkt[3]).strip()

    # 2. Recupero dati dal Database CLIENTI (per cellulare, email, pIva, indirizzo)
    conn_c = sqlite3.connect(db_clienti) 
    cursor_c = conn_c.cursor()
    
    # UPPER() per confrontare tutto in maiuscolo
    cursor_c.execute("SELECT id, cellulare, email, pIva, indirizzo FROM clienti WHERE cliente = ?", (nome_cliente_ticket,))
    clie = cursor_c.fetchone()
    conn_c.close()

    # Se il cliente non viene trovato nel DB clienti, usiamo stringhe vuote per evitare errori
    if clie:
        id_c, cell, mail, piva, ind = clie
    else:
        cell, mail, piva, ind = "N.D.", "N.D.", "N.D.", "N.D."

    # 2. Caricamento e Riempimento Template Excel
    template_path = ticket_template_excel
    temp_excel = os.path.join(CARTELLA_DATI, f"temp_preview_{num_ticket}.xlsx")
    temp_pdf = temp_excel.replace(".xlsx", ".pdf")

    try:
        wb = load_workbook(template_path)
        ws = wb.active
        
        # Inserimento dati (usa le stesse celle della tua def "salvataggio_dati")
        ws["H5"] = str(tkt[3]) # Cliente
        ws["H6"] = str(cell) # dal "clienti.db"
        ws["H7"] = str(mail) # dal "clienti.db"
        ws["H8"] = str(piva) # dal "clienti.db"
        ws["H9"] = str(ind) # dal "clienti.db"

        ws["F19"] = str(tkt[4]) # Assegnatario
        ws["H19"] = str(tkt[6]) # Stato
    
        ws["A29"] = str(tkt[7]) # Richiesta
        ws["A43"] = str(tkt[8]) # Lavoro Svolto
        
        ws["A61"] = f"€ {tkt[9]}" # Acconto
        ws["D61"] = f"€ {tkt[10]}" # Totale

        ws["B19"] = str(tkt[5]) # tkt_richiesta
        ws["D19"] = str(tkt[2]) # data
        
        # Mi assicuro che il percorso sia assoluto
        percorso_excel_assoluto = os.path.abspath(temp_excel)
        percorso_pdf_assoluto = os.path.abspath(temp_pdf)
        
        wb.save(temp_excel)
        
        # 4. Conversione (Excel -> PDF)
        excel_to_pdf(percorso_excel_assoluto, percorso_pdf_assoluto)
        # 5. Generazione Anteprima (PDF -> Immagini)
        pagine = genera_immagini_anteprima(percorso_pdf_assoluto)
        
        # 3. Creazione Finestra Anteprima
        win_preview = CTkToplevel(app1)
        win_preview.title(f"Anteprima Ticket {num_ticket}")
        win_preview.attributes("-topmost", True)
        win_preview.resizable(False, False)
        w, h = 1150, 960
        x, y = 400, 20
        win_preview.geometry(f"{w}x{h}+{x}+{y}")
        
        # 5. Pulizia file temporanei alla chiusura
        def on_close():
            try:
                if os.path.exists(temp_excel): os.remove(temp_excel)
                if os.path.exists(temp_pdf): os.remove(temp_pdf)
            except: pass
            win_preview.destroy()

        def stampa_e_chiudi():
            stampa_file(temp_excel) # Invia l'input alla stampante
            win_preview.withdraw()   # Nasconde la finestra all'istante
            win_preview.after(2000, on_close) # Chiude davvero e cancella i file dopo 2 secondi
            
        win_preview.protocol("WM_DELETE_WINDOW", on_close)
        
        # --- SIDEBAR A DESTRA ---
        sidebar = CTkFrame(win_preview, width=150, corner_radius=0, fg_color="#2B2B2B")
        sidebar.pack(side=RIGHT, fill=Y, padx=(5, 0))
        
        # --- Tasto STAMPA ---
        btn_stampa = CTkButton(sidebar, 
                               text="STAMPA", 
                               text_color="white", 
                               fg_color="#28a745", 
                               hover_color="#006400", 
                               height=40, 
                               corner_radius=50, 
                               command=stampa_e_chiudi)
        btn_stampa.pack(side=BOTTOM, pady=30, padx=10)
        
        area_scroll = CTkScrollableFrame(win_preview, fg_color="#333333")
        area_scroll.pack(expand=True, fill="both", padx=10, pady=10)

        for img in pagine:
            CTkLabel(area_scroll, image=img, text="").pack(pady=10)
        
    except Exception as e:
        traceback.print_exc()

        CTkMessagebox(
            title="Errore",
            message=f"Impossibile generare anteprima:\n{e}",
            icon="cancel"
        )

def excel_to_pdf(percorso_excel, percorso_pdf):
    excel = None
    wb = None

    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        percorso_excel = os.path.abspath(percorso_excel)
        percorso_pdf = os.path.abspath(percorso_pdf)

        wb = excel.Workbooks.Open(percorso_excel)

        wb.ExportAsFixedFormat(
            Type=0,
            Filename=percorso_pdf
        )

    finally:
        if wb is not None:
            wb.Close(False)

        if excel is not None:
            excel.Quit()

def genera_immagini_anteprima(percorso_pdf):
    doc = fitz.open(percorso_pdf)
    lista_immagini = []
    matrice = fitz.Matrix(3, 3) # Alta qualità
    for i in range(len(doc)):
        pagina = doc.load_page(i)
        pix = pagina.get_pixmap(matrix=matrice)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        ctk_img = CTkImage(light_image=img, dark_image=img, size=(800, int(800 * (pix.height / pix.width))))
        lista_immagini.append(ctk_img)
    doc.close()
    return lista_immagini

def stampa_file(file):
    try:
        # Trasformo in percorso assoluto per non far confondere Windows
        percorso_assoluto = os.path.abspath(file)
        stampante = win32print.GetDefaultPrinter()

        # Stampa il file
        win32api.ShellExecute(0, "print", percorso_assoluto, f'/d:"{stampante}"', ".", 0)
        
        CTkMessagebox(title="Conferma", message="Stampa avviata correttamente.", icon="check")
    except Exception as e:
        CTkMessagebox(title="Errore", message=f"Errore durante la stampa: {e}", icon="cancel")

def seleziona_ticket_da_storico(cella):
    global id_ticket_in_modifica, appDue_globale, nome_cliente_originale
    # La cella "row" ci da l'indice della riga. Saltiamo l'header (riga 0)
    if cella["row"] == 0: return 
    
    # Prende il numero ticket dalla colonna corretta
    riga_cliccata = tabella.get_row(cella["row"])
    # Recuperiamo il N° RICHIESTA dalla colonna indice 4 della riga cliccata
    num_ticket = riga_cliccata[4]
    
    # CONTROLLO COLONNA:
    # --- CASO A: Se clicca sulla colonna 6 (AZIONI) ---> Apri Anteprima Office
    if cella["column"] == 6:
        mostra_anteprima_storico_ticket(num_ticket)
        
        # --- CASO B: Click su qualsiasi altra colonna ---> Carica i dati
    else:
        try:
            conn = sqlite3.connect(db_ticket)
            cursor = conn.cursor()
            cursor.execute("SELECT * FROM ticket WHERE tkt_richiesta = ?", (num_ticket,))
            t = cursor.fetchone()
            conn.close()

            if t:
                # Imposto lo stato di modifica
                id_ticket_in_modifica = t[5] # Salva N° RICHIESTA (tkt_richiesta è all'indice 5 nel DB)
                # Svuota e Riempie i widget
                brr_oggetto.delete(0, END); brr_oggetto.insert(0, t[1])
                brr_Cliente.delete(0, END); brr_Cliente.insert(0, t[3])
                nome_cliente_originale = t[3] # <--- Fondamentale per il ripristino
                box_Assegnatario.set(t[4])
                box_Stato.set(t[6])
                box_Richiesta.delete("1.0", END); box_Richiesta.insert("1.0", t[7])
                box_lavoroSvolto.delete("1.0", END); box_lavoroSvolto.insert("1.0", t[8])
                barra_accontoCliente.delete(0, END); barra_accontoCliente.insert(0, t[9])
                barra_TotPagare.delete(0, END); barra_TotPagare.insert(0, t[10])
                
                # AGGIORNA INTERFACCIA E CHIUDI STORICO
                valida_campi() # Riattiva i tasti corretti
                
                if appDue_globale:
                    appDue_globale.destroy()
                    appDue_globale = None # Pulisce il riferimento alla finestra chiusa
        except Exception as e:
            CTkMessagebox(title="Errore", message=f"Errore caricamento ticket: {e}", icon="cancel")

def cerca_clienti_db(event=None):
    global ritardo_ricerca_clienti
    
    # Cancella il timer precedente se l'utente continua a scrivere
    if ritardo_ricerca_clienti:
        app1.after_cancel(ritardo_ricerca_clienti)
    
    # Avvia la ricerca dopo 700ms dall'ultimo tasto premuto
    ritardo_ricerca_clienti = app1.after(700, esegui_ricerca_clienti)

def esegui_ricerca_clienti():
    testo = brr_ricercaCliente.get().strip()
    
    if len(testo) < 2:  # Inizia a cercare dopo 2 caratteri
        menuTendinaRicerca.configure(values=["Nessun Risultato"])
        menuTendinaRicerca.set("Nessun Risultato")
        return

    try:
        conn = sqlite3.connect(db_clienti)
        cursor = conn.cursor()
        
        cursor.execute('''CREATE TABLE IF NOT EXISTS clienti (
        id INTEGER PRIMARY KEY, 
        cliente TEXT, 
        cellulare TEXT, 
        email TEXT, 
        pIva TEXT, 
        indirizzo TEXT)''')
        
        # ricerca nome nel database (colonna => 'cliente')
        cursor.execute("SELECT cliente FROM clienti WHERE cliente LIKE ? LIMIT 10", (f'%{testo}%',))
        righe = cursor.fetchall()
        risultati = [riga[0] for riga in righe]
        conn.close()

        if risultati:
            menuTendinaRicerca.configure(values=risultati)
            menuTendinaRicerca.set(risultati[0]) # Imposta il primo risultato come visibile
        else:
            menuTendinaRicerca.configure(values=["Nessun Risultato"])
            menuTendinaRicerca.set("Nessun Risultato")
            
    except sqlite3.Error as e:
        CTkMessagebox(title="Errore", message=f"Errore ricerca cliente: {e}", icon="cancel")

def autocompila_campi_cliente(scelta):
    global nome_cliente_originale
    
    if scelta == "Nessun Risultato":
        return

    try:
        conn = sqlite3.connect(db_clienti)
        cursor = conn.cursor()
        cursor.execute("SELECT cliente, cellulare, email, pIva, indirizzo FROM clienti WHERE cliente = ?", (scelta,))
        cliente = cursor.fetchone()
        conn.close()

        if cliente:
            nome_cliente_originale = cliente[0]
            widgets = [brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo]
            for i, widget in enumerate(widgets):
                widget.delete(0, END)
                widget.insert(0, str(cliente[i]))
            brr_ricercaCliente.delete(0, END)
            
            # [PUNTO 2] Forza la validazione e imposta il testo corretto
            valida_campi()
            lbl_modalitaCorrente.configure(text="Modifica Dati Cliente")
            
    except sqlite3.Error as e:
        CTkMessagebox(title="Errore", message=f"Errore caricamento dati cliente: {e}", icon="cancel")

def sovrascrivi_cliente():
    global nome_cliente_originale
    
    # --- NUOVA VERIFICA FORMATO della SOVRASCRITTURA ---
    if not controlla_formato_campi():
        return # Interrompe l'esecuzione se i dati sono errati
    
    nuovo_nome = brr_Cliente.get().strip()
    cell = brr_Cellulare.get().strip()
    mail = brr_eMail.get().strip()
    piva = brr_pIva.get().strip()
    ind = brr_indirizzo.get().strip()
    
    # Controllo di sicurezza (anche se il tasto dovrebbe essere disabilitato)
    if nuovo_nome == "":
        return

    try:
        conn = sqlite3.connect(db_clienti)
        cursor = conn.cursor()
        
        if nome_cliente_originale:
            # --- CASO A: MODIFICA CLIENTE ESISTENTE ---
            cursor.execute("""
                UPDATE clienti 
                SET cliente = ?, cellulare = ?, email = ?, pIva = ?, indirizzo = ? 
                WHERE cliente = ?
            """, (nuovo_nome, cell, mail, piva, ind, nome_cliente_originale))
            messaggio = f"Dati cliente {nuovo_nome} aggiornati!"
        else:
            # --- CASO B: REGISTRAZIONE NUOVO CLIENTE ---
            # Verifichiamo prima che non esista già un cliente con lo stesso nome
            cursor.execute("SELECT cliente FROM clienti WHERE cliente = ?", (nuovo_nome,))
            if cursor.fetchone():
                CTkMessagebox(title="Attenzione", icon="warning", message="Un cliente con questo nome esiste già.")
                conn.close()
                return
                
            cursor.execute("""
                INSERT INTO clienti (cliente, cellulare, email, pIva, indirizzo) 
                VALUES (?, ?, ?, ?, ?)
            """, (nuovo_nome, cell, mail, piva, ind))
            messaggio = f"Nuovo cliente {nuovo_nome} registrato con successo!"
        
        conn.commit()
        conn.close()
        
        # --- PULIZIA DEI CAMPI ---
        for widget in [brr_ricercaCliente, brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo]:
            widget.delete(0, END)
        
        menuTendinaRicerca.configure(values=["Nessun Risultato"]) # Reset della lista
        menuTendinaRicerca.set("Nessun Risultato") # Reset del testo visibile
        
        # Ripristina il Valore della Variabile del Nome Originale del Cliente
        nome_cliente_originale = None # Reset fondamentale
        
        # Forza il ricalcolo dello stato dei tasti
        valida_campi()
        
        lbl_modalitaCorrente.configure(text="Nessuna Modalità in Corso...")
        
        CTkMessagebox(title="Conferma", message=messaggio, icon="check")
    except sqlite3.Error as e:
        CTkMessagebox(title="Errore", message=f"Errore database: {e}", icon="cancel")

def esegui_modifica_ticket():
    global id_ticket_in_modifica
    
    cliente_Get = brr_Cliente.get()
    
    if not controlla_formato_campi(): return

    try:
        conn = sqlite3.connect(db_ticket)
        cursor = conn.cursor()
        
        # 1. Aggiornamento Database
        cursor.execute("""
            UPDATE ticket SET 
            oggetto=?, assegnatario=?, stato=?, box_richiesta=?, lavoro=?, acconto=?, totale=?
            WHERE tkt_richiesta=?
        """, (brr_oggetto.get(), box_Assegnatario.get(), box_Stato.get(),
              box_Richiesta.get("1.0", END).strip(), box_lavoroSvolto.get("1.0", END).strip(),
              barra_accontoCliente.get(), barra_TotPagare.get(), id_ticket_in_modifica))
        
        conn.commit()
        
        # 2. Aggiornamento file Excel (Sovrascrive tutti i dati dal DB per applicare la modifica)
        cursor.execute("SELECT oggetto, data_, cliente, assegnatario, tkt_richiesta, stato, box_richiesta, lavoro, acconto, totale FROM ticket")
        righe = cursor.fetchall()
        conn.close()

        if os.path.exists(file_excel_path):
            wB = load_workbook(file_excel_path)
            wS = wB.active
            if wS.max_row > 1:
                wS.delete_rows(2, wS.max_row)
            for r in righe:
                wS.append(list(r))
            wB.save(file_excel_path)

        # 3. Pulizia dei campi
        for w in [brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo, brr_oggetto, barra_accontoCliente, barra_TotPagare, brr_ricercaCliente]:
            w.delete(0, END)
        box_Richiesta.delete("1.0", END); box_lavoroSvolto.delete("1.0", END)
        menuTendinaRicerca.configure(values=["Nessun Risultato"])
        menuTendinaRicerca.set("Nessun Risultato")
        
        # FORZA LO SPEGNIMENTO DEL TASTO MODIFICA
        id_ticket_in_modifica = None
        btn_modifica_ticket.configure(state="disabled", fg_color="transparent")
        
        # Ora la chiamata che aggiornerà tutto il resto correttamente
        valida_campi()
        
        lbl_modalitaCorrente.configure(text="Nessuna Modalità in Corso...")
        
        CTkMessagebox(title="Successo", message=f"Ticket per {cliente_Get} modificato con successo!", icon="check")
    except Exception as e:
        CTkMessagebox(title="Errore", message=f"Errore modifica Ticket: {e}", icon="cancel")

def finestra_Ticket():
    global pagina_attuale, tabella
    global appDue_globale
    
    pagina_attuale = 0  # Reset pagina all'apertura
    
    appDue_globale = CTkToplevel(master=app1)
    appDue_globale.title("Storico Ticket")
    appDue_globale.geometry("1050x450")
    appDue_globale.attributes("-topmost", True)
    appDue_globale.resizable(False, False)
    
    header = [["OGGETTO", "DATA", "CLIENTE", "ASSEGNATARIO", "N° RICHIESTA", "STATO", "AZIONI"]]
    
    # --- LOGICA DATI (Caricamento da DB) ---
    def carica_dati(filtro_nome, filtro_stato):
        
        if not filtro_nome.strip():
            return header
        
        try:
            conn = sqlite3.connect(db_ticket)
            cursor = conn.cursor()
            
            offset = pagina_attuale * 10 # righe MAX per pagina
            
            # Query con filtro nome, stato e ordinamento per data (decrescente)
            query = """
                SELECT oggetto, data_, cliente, assegnatario, tkt_richiesta, stato 
                FROM ticket 
                WHERE cliente LIKE ? AND stato = ? COLLATE NOCASE
                ORDER BY 
                    substr(data_, 7, 4) DESC, 
                    substr(data_, 4, 2) DESC, 
                    substr(data_, 1, 2) DESC
                LIMIT 10 OFFSET ?
            """
            cursor.execute(query, (f'%{filtro_nome}%', filtro_stato, offset))
            rows = cursor.fetchall()
            conn.close()
            
            dati_con_icona = []
            
            for row in rows:
                riga_lista = list(row)
                riga_lista.append("👁️ Anteprima") # Colonna Azioni
                dati_con_icona.append(riga_lista)

            return header + dati_con_icona
        
        except sqlite3.Error as e:
            CTkMessagebox(title="Errore", message=f"Errore caricamento Ticket: {e}", icon="cancel")
            return header
    
    def abilita_hover_riga(tabella, colore_hover, colore_originale="#2b2b2b"):
        # Associa l'evento Enter/Leave a ogni cella per colorare l'intera riga
        def evidenzia_riga(riga_idx):
            if riga_idx == 0: return  # Salta l'header
            tabella.edit_row(riga_idx, fg_color=colore_hover)

        def ripristina_riga(riga_idx):
            if riga_idx == 0: return
            tabella.edit_row(riga_idx, fg_color=colore_originale)

        # Applichiamo i bind a ogni cella (widget) della tabella
        for (r, c), widget in tabella.frame.items():
            widget.bind("<Enter>", lambda e, r=r: evidenzia_riga(r))
            widget.bind("<Leave>", lambda e, r=r: ripristina_riga(r))
    
    # --- LOGICA INTERFACCIA (Aggiornamento Tabella) ---
    def esegui_aggiornamento():
        global tabella
        
        nome = entry_ricerca.get()
        stato = menu_stato.get()
        nuovi_valori = carica_dati(nome, stato)
        
        # Rimuove la vecchia tabella se esiste
        if tabella is not None:
            tabella.destroy()
        
        # Crea la tabella con i dati
        tabella = CTkTable(
            master=frame_tabella, 
            row=len(nuovi_valori), 
            column=len(nuovi_valori[0]), 
            values=nuovi_valori,
            header_color="#1f538d",
            hover_color="#2b2b2b",  # <--- COLORE AL PASSAGGIO DEL MOUSE
            hover=True,               # <--- ABILITA L'EFFETTO HOVER
            height=30, 
            corner_radius=20,
            command=seleziona_ticket_da_storico
        )
        tabella.pack(fill="both", padx=10, pady=10)
        
        abilita_hover_riga(tabella, colore_hover="#0064AF", colore_originale="#2b2b2b")
        
        # Aggiorna il testo della pagina nel footer
        label_pagina.configure(text=f"Pagina {pagina_attuale + 1}")
        
    # --- GESTIONE EVENTI ---
    def gestisci_ricerca_ticket(event=None):
        global ritardo_ricerca_Ticket, pagina_attuale
        pagina_attuale = 0  # Torna alla prima pagina se l'utente cerca qualcosa
        if ritardo_ricerca_Ticket:
            appDue_globale.after_cancel(ritardo_ricerca_Ticket)
        ritardo_ricerca_Ticket = appDue_globale.after(700, esegui_aggiornamento)

    def cambia_stato(scelta):
        global pagina_attuale
        pagina_attuale = 0
        esegui_aggiornamento()

    def pagina_successiva():
        global pagina_attuale
        pagina_attuale += 1
        esegui_aggiornamento()

    def pagina_precedente():
        global pagina_attuale
        if pagina_attuale > 0:
            pagina_attuale -= 1
            esegui_aggiornamento()
    
    # Usiamo un frame per allineare orizzontalmente i due widget
    frame_ricerca = CTkFrame(appDue_globale, fg_color="transparent")
    frame_ricerca.pack(pady=15)
    
    entry_ricerca = CTkEntry(
    frame_ricerca, 
    corner_radius=50, 
    placeholder_text="Cerca Ticket...",
    width=200)
    entry_ricerca.pack(padx=15, side=LEFT)
    entry_ricerca.bind("<KeyRelease>", gestisci_ricerca_ticket)
    
    menu_stato = CTkOptionMenu(
    frame_ricerca, 
    corner_radius=20, 
    values=["In Corso", "In Pausa", "Chiusa"],
    command=cambia_stato)
    menu_stato.pack(padx=15, side=RIGHT)
    menu_stato.set("In Corso") # Valore predefinito
    
    # --- CORPO: Tabella ---
    frame_tabella = CTkFrame(appDue_globale, corner_radius=50, fg_color="transparent", height=320)
    frame_tabella.pack(fill="both")
    frame_tabella.pack_propagate(False)
    
    # INIZIALIZZAZZIONE TABELLA VUOTA
    tabella = CTkTable(
            master=frame_tabella, 
            row=1, 
            column=6, 
            values=header,
            header_color="#1f538d",
            height=30, 
            corner_radius=20
        )
    tabella.pack(fill="both", padx=10, pady=10)
    
    abilita_hover_riga(tabella, colore_hover="#1f538d", colore_originale="#2b2b2b")
    
    # --- FOOTER: Paginazione ---
    frame_controlli = CTkFrame(appDue_globale, fg_color="transparent")
    frame_controlli.pack(pady=15)

    btn_indietro = CTkButton(frame_controlli, corner_radius=50, text="<", width=40, command=pagina_precedente)
    btn_indietro.pack(padx=10, side="left")

    label_pagina = CTkLabel(frame_controlli, text="Pagina 1")
    label_pagina.pack(padx=25, side="left")

    # command=pagina_successiva
    btn_avanti = CTkButton(frame_controlli, corner_radius=50, text=">", width=40, command=pagina_successiva)
    btn_avanti.pack(padx=10, side="left")

def mostra_anteprima_nuovo_ticket():
    cliente_Get = brr_Cliente.get().strip()
    cell_Get = brr_Cellulare.get().strip()
    eMail_Get = brr_eMail.get().strip()
    pIva_Get = brr_pIva.get().strip()
    indirizz_Get = brr_indirizzo.get().strip()
    assegnatario_Get = box_Assegnatario.get()
    stato_Get = box_Stato.get()
    richiesta_Get = box_Richiesta.get("1.0", "end-1c").strip()
    lavoro_Get = box_lavoroSvolto.get("1.0", "end-1c").strip()
    acconto_Get = barra_accontoCliente.get().strip()
    totale_Get = barra_TotPagare.get().strip()

    # 2. Generazione del prossimo numero Ticket ipotetico leggendo il counter
    try:
        with open(counter_TKT_path, "r") as f:
            conteggio = int(f.read())
        ticket_finto = f"TKT-{(conteggio + 1):09d}"
    except Exception as e:
        traceback.print_exc()
        
        CTkMessagebox(
            title="Errore",
            message=f"Impossibile generare anteprima:\n{e}",
            icon="cancel"
        )

    oggi_data = datetime.now().strftime("%d/%m/%Y")

    # 3. File temporanei dedicati alla nuova anteprima del ticket in lettura
    template_path = ticket_template_excel
    temp_excel = os.path.join(CARTELLA_DATI, "temp_preview_nuovo.xlsx")
    temp_pdf = temp_excel.replace(".xlsx", ".pdf")

    try:
        wb = load_workbook(template_path)
        ws = wb.active
        
        ws["H5"] = cliente_Get
        ws["H6"] = cell_Get
        ws["H7"] = eMail_Get
        ws["H8"] = pIva_Get
        ws["H9"] = indirizz_Get

        ws["F19"] = assegnatario_Get
        ws["H19"] = stato_Get
    
        ws["A29"] = richiesta_Get
        ws["A43"] = lavoro_Get
        
        ws["A61"] = f"€ {acconto_Get}" if acconto_Get else "€ 0"
        ws["D61"] = f"€ {totale_Get}" if totale_Get else "€ 0"

        ws["B19"] = ticket_finto
        ws["D19"] = oggi_data
        
        # Salvataggio e conversione usando i percorsi assoluti
        percorso_excel_assoluto = os.path.abspath(temp_excel)
        percorso_pdf_assoluto = os.path.abspath(temp_pdf)
        
        wb.save(temp_excel)
        
        # Conversione Excel -> PDF e poi PDF -> Immagini
        excel_to_pdf(percorso_excel_assoluto, percorso_pdf_assoluto)
        pagine = genera_immagini_anteprima(percorso_pdf_assoluto)
        
        # 4. Creazione Finestra Anteprima
        finestra_anteprima = CTkToplevel(app1)
        finestra_anteprima.title(f"Anteprima NUOVO Ticket {ticket_finto}")
        finestra_anteprima.attributes("-topmost", True)
        finestra_anteprima.resizable(False, False)
        w, h = 1150, 960
        x, y = 400, 20
        finestra_anteprima.geometry(f"{w}x{h}+{x}+{y}")
        
        # Funzioni interne di gestione azioni
        def pulisci_campi_principali():
            for widget in [brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo, 
                           brr_oggetto, barra_accontoCliente, barra_TotPagare]:
                widget.delete(0, END)
            box_Richiesta.delete(0.0, END)
            box_lavoroSvolto.delete(0.0, END)
            menuTendinaRicerca.configure(values=["Nessun Risultato"])
            menuTendinaRicerca.set("Nessun Risultato")

        def on_close():
            try:
                if os.path.exists(temp_excel): os.remove(temp_excel)
                if os.path.exists(temp_pdf): os.remove(temp_pdf)
            except: pass
            finestra_anteprima.destroy()

        def stampa_e_chiudi():
            stampa_file(temp_excel)
            finestra_anteprima.withdraw()
            # Puliamo tutto DOPO la stampa
            pulisci_campi_principali()
            finestra_anteprima.after(2000, on_close)
            CTkMessagebox(title="Conferma", message="Ticket stampato con successo.", icon="check")

        def conferma_e_salva():
            app1.focus_set() 
            salvataggio_dati() # Questa funzione già pulisce il DB/campi lato logica principale
            on_close() # Chiudiamo solo la finestra

        finestra_anteprima.protocol("WM_DELETE_WINDOW", on_close)
        
        # --- SIDEBAR A DESTRA ---
        sidebar = CTkFrame(finestra_anteprima, width=150, corner_radius=50, fg_color="#2B2B2B")
        sidebar.pack(side=RIGHT, fill=Y, padx=(5, 0))
            
        # Tasto STAMPA
        btn_stampa = CTkButton(sidebar, 
                               text="STAMPA", 
                               text_color="white", 
                               fg_color="blue", 
                               hover_color="#3C55E4", 
                               height=40, 
                               corner_radius=50, 
                               command=stampa_e_chiudi)
        btn_stampa.pack(side=BOTTOM, pady=20, padx=10)
        
        # Tasto CONFERMA
        btn_conferma = CTkButton(sidebar, 
                                 text="CONFERMA", 
                                 text_color="black", 
                                 fg_color="#28a745", 
                                 hover_color="#006400",
                                 height=40, 
                                 corner_radius=50, 
                                 command=conferma_e_salva)
        btn_conferma.pack(side=BOTTOM, pady=20, padx=10)
        
        # Tasto MODIFICA
        btn_modifica = CTkButton(sidebar, 
                                 text="MODIFICA", 
                                 text_color="white", 
                                 fg_color="#dc3545", 
                                 hover_color="#960F0F", 
                                 height=40, 
                                 corner_radius=50, 
                                 command=on_close) # Chiude l'anteprima e lascia i dati intatti dietro
        btn_modifica.pack(side=BOTTOM, pady=20, padx=10)
        
        # Area scorrimento pagine dell'anteprima del file Excel
        area_scroll = CTkScrollableFrame(finestra_anteprima, fg_color="#333333")
        area_scroll.pack(expand=True, fill="both", padx=10, pady=10)

        for img in pagine:
            CTkLabel(area_scroll, image=img, text="").pack(pady=10)
    except Exception as e:
        CTkMessagebox(title="Errore", message=f"Impossibile generare anteprima: {e}", icon="cancel")

def salvataggio_dati(event=None):
    
    # --- VERIFICA FORMATO CAMPI ---
    if not controlla_formato_campi():
        return # Interrompe l'esecuzione

    cliente_Get = brr_Cliente.get()
    cell_Get = brr_Cellulare.get()
    eMail_Get = brr_eMail.get()
    pIva_Get = brr_pIva.get()
    indirizz_Get = brr_indirizzo.get()
    oggetto_Get = brr_oggetto.get()
    assegnatario_Get = box_Assegnatario.get()
    stato_Get = box_Stato.get()
    
    try:
        conn_clie = sqlite3.connect(db_clienti)
        curs_clie = conn_clie.cursor()
        curs_clie.execute('''CREATE TABLE IF NOT EXISTS clienti (
            id INTEGER PRIMARY KEY, 
            cliente TEXT, 
            cellulare TEXT, 
            email TEXT, 
            pIva TEXT, 
            indirizzo TEXT)''')
        
        # Verifica se il cliente esiste già per evitare duplicazione
        curs_clie.execute("SELECT cliente FROM clienti WHERE cliente = ?", (cliente_Get,))
        if not curs_clie.fetchone():
            curs_clie.execute("""
                INSERT INTO clienti (cliente, cellulare, email, pIva, indirizzo) 
                VALUES (?, ?, ?, ?, ?)
            """, (cliente_Get, cell_Get, eMail_Get, pIva_Get, indirizz_Get))
        
        conn_clie.commit()
        conn_clie.close()
        
        # Crea il Contatore TKT se non esiste
        if not os.path.exists(counter_TKT_path):
            with open(counter_TKT_path, "w") as f:
                f.write("0")
            CTkMessagebox(title="Conferma", icon="check", message=f"File '{counter_TKT}' creato!")
        # LETTURA
        with open(counter_TKT_path, "r") as f:
            conteggio = int(f.read())
            
        # Creazione Formato TKT
        new_id = conteggio + 1
        formato_Ticket = f"TKT-{new_id:09d}"
        
        # Data Richiesta per il file Excel & per il Backup
        oggi_data = datetime.now().strftime("%d/%m/%Y")
        
        conn_fatt = sqlite3.connect(db_ticket)
        curs_fatt = conn_fatt.cursor()
        
        curs_fatt.execute('''CREATE TABLE IF NOT EXISTS ticket (
        id INTEGER PRIMARY KEY, 
        oggetto TEXT, 
        data_ TEXT, 
        cliente TEXT, 
        assegnatario TEXT, 
        tkt_richiesta TEXT,
        stato TEXT,
        box_richiesta TEXT,
        lavoro TEXT,
        acconto TEXT,
        totale TEXT)''')
        
        # Scrittura su ticket.db dalle barre
        curs_fatt.execute("""
        INSERT INTO ticket (oggetto, data_, cliente, assegnatario, tkt_richiesta, stato, box_richiesta, lavoro, acconto, totale)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""", 
        (oggetto_Get, oggi_data, cliente_Get, assegnatario_Get, formato_Ticket, stato_Get, 
        box_Richiesta.get("1.0", END).strip(), box_lavoroSvolto.get("1.0", END).strip(), 
        barra_accontoCliente.get().strip(), barra_TotPagare.get().strip()))
        conn_fatt.commit()
        
        # Selezione delle colonne nell'ordine esatto dell'header Excel
        curs_fatt.execute("SELECT oggetto, data_, cliente, assegnatario, tkt_richiesta, stato, box_richiesta, lavoro, acconto, totale FROM ticket")
        righe = curs_fatt.fetchall()
        
        # 2. Creazione cartella e file Excel se non esitono + Header
        if os.path.exists(file_excel_path):
            wB_all_fatt = load_workbook(file_excel_path)
            wS_all_fatt = wB_all_fatt.active
        else:
            wB_all_fatt = Workbook()
            wS_all_fatt = wB_all_fatt.active
            wS_all_fatt.append(["OGGETTO", "DATA", "CLIENTE", "ASSEGNATARIO", "N° RICHIESTA", "STATO", "RICHIESTA", "LAVORO", "ACCONTO", "TOTALE"])
            CTkMessagebox(title="Conferma", icon="check", message=f"File '{file_excel}' creato!")
        
        # Inserimento DATI Excel, da 0 e aggiungendo in coda e Sovrascrivendo tutto tranne l'header
        if wS_all_fatt.max_row > 1:
            wS_all_fatt.delete_rows(2, wS_all_fatt.max_row)

        # Salvataggio File Excel INIZIALE
        for riga in righe:
            wS_all_fatt.append(list(riga))
        wB_all_fatt.save(file_excel_path)
        
        # CARICAMENTO Template Excel
        wB_temp = load_workbook(ticket_template_excel)
        wS_temp = wB_temp.active
        
        wS_all_fatt["B3"] = oggetto_Get.strip()
        wS_all_fatt["D3"] = cliente_Get.strip()
        wS_temp["H5"] = cliente_Get.strip()
        wS_temp["H6"] = cell_Get.strip()
        wS_temp["H7"] = eMail_Get.strip()
        wS_temp["H8"] = pIva_Get.strip()
        wS_temp["H9"] = indirizz_Get.strip()

        wS_temp["F19"] = box_Assegnatario.get()
        wS_all_fatt["E3"] = box_Assegnatario.get()
        wS_temp["H19"] = box_Stato.get()
        wS_all_fatt["G3"] = box_Stato.get()
    
        wS_temp["A29"] = box_Richiesta.get(index1="1.0", index2="end").strip()
        wS_temp["A43"] = box_lavoroSvolto.get(index1="1.0", index2="end").strip()
        
        agg_acconto = barra_accontoCliente.get().strip()
        wS_temp["A61"] = f"€ {agg_acconto}"
        
        agg_Euro = barra_TotPagare.get().strip()
        wS_temp["D61"] = f"€ {agg_Euro}"
        
        wS_temp["D19"] = oggi_data
        wS_all_fatt["C3"] = oggi_data
        
        wS_temp["B19"] = formato_Ticket
        wS_all_fatt["F3"] = formato_Ticket
        
        # Aggiornamento del Contatore
        with open(counter_TKT_path, "w") as f:
            f.write(str(new_id))
            
        # Svuota tutti i widget
        for widget in [brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo, 
                       brr_oggetto, barra_accontoCliente, barra_TotPagare]:
            widget.delete(0, END)
        box_Richiesta.delete(0.0, END)
        box_lavoroSvolto.delete(0.0, END)
        # Reset Menu Ricerca
        menuTendinaRicerca.configure(values=["Nessun Risultato"])
        menuTendinaRicerca.set("Nessun Risultato")
        
        conn_fatt.close()
        
        # Ricalcola lo stato/validazione dei tasti (disabilitando il TASTO TICKET)
        valida_campi()
        
        lbl_modalitaCorrente.configure(text="Nessuna Modalità in Corso...")
        
        CTkMessagebox(title="Conferma", message=f"Dati e Ticket per {cliente_Get} salvati correttamente", icon="check")
    except Exception as e:
        CTkMessagebox(title="Errore", message=f"Errore salvataggio Dati e Ticket: {e}", icon="cancel")
        
# def esegui_controllo_ortografico(event):
#     widget_nativo = event.widget
    
#     # --- 1. GESTIONE CTKTEXTBOX (box_Richiesta, box_lavoroSvolto) ---
#     # Controlliamo se il widget nativo appartiene a una delle tue Textbox
#     if str(widget_nativo) in [str(box_Richiesta._textbox), str(box_lavoroSvolto._textbox)]:
#         # Accediamo al widget di testo nativo
#         widget_nativo.tag_config("errore_orto", underline=True, foreground="red")
#         widget_nativo.tag_remove("errore_orto", "1.0", "end")
        
#         testo = widget_nativo.get("1.0", "end-1c")
#         for match in re.finditer(r'\b[a-zA-ZàèìòùÀÈÌÒÙáéíóúÁÉÍÓÚ]+\b', testo):
#             parola = match.group()
#             if parola.lower() not in correttore:
#                 inizio = f"1.0 + {match.start()} chars"
#                 fine = f"1.0 + {match.end()} chars"
#                 widget_nativo.tag_add("errore_orto", inizio, fine)
                
#     # --- 2. GESTIONE CTKENTRY (brr_Cliente, brr_oggetto, brr_indirizzo, ecc.) ---
#     else:
#         # Per le Entry usiamo "fg" o "foreground" che è l'opzione nativa di Tkinter accettata
#         testo = widget_nativo.get().strip()
#         errore_trovato = False
        
#         parole = re.findall(r'\b[a-zA-ZàèìòùÀÈÌÒÙáéíóúÁÉÍÓÚ]+\b', testo)
#         for parola in parole:
#             if parola.lower() not in correttore:
#                 errore_trovato = True
#                 break
        
#         # Coloriamo il testo nativo: "red" se c'è un errore, "white" (o il colore del tuo tema) se è corretto
#         if errore_trovato:
#             widget_nativo.configure(foreground="red")
#         else:
#             widget_nativo.configure(foreground="white")

##### ---------- GENERAZIONE CASUALE ---------- #####

# nomeCognome = f"{falso.first_name()} {falso.last_name()}"

# cas_cifra = "2345"
# snd_cifra = random.choice(cas_cifra)
# numCell = falso.numerify(f"3{snd_cifra}########")

# eMail = falso.email()

# casNumIBAN = falso.numerify("################")
# numIBAN = f"IT{casNumIBAN}"

# via = falso.street_name()
# civico = falso.building_number()
# indirizzoCasa = f"{via} {civico}"

# oggetti = ["Pulizia PC", "Pulizia Ventole", "Formattazione", "Batteria", "Cartuccia", "Pulizia Toner", "Sostituzione Toner", "Ventola", "Display", "CPU", "MoBo", "RAM", "Riparazione PC", "Configurazione Rete", "Installazione Software"]
# obj_ = random.choice(oggetti)

# testo_richiesta = falso.sentence(nb_words=25)
# testo_lavoroSvolto = falso.sentence(nb_words=25)

# numAcc = falso.numerify("##")
# numTot = falso.numerify("##")

##### ---------- GENERAZIONE CASUALE ---------- #####

#################### FINE SCRIPT ####################

#################### WIDGETS ####################

# Frame Ricerca & Cronologia
masterFrame_RicercaEcrono = CTkFrame(master=app1)
masterFrame_RicercaEcrono.pack(pady=3, fill=X)

# Frame della barra e menù a tendina di Ricerca
frame_ricercaeOptionMenu = CTkFrame(master=masterFrame_RicercaEcrono)
frame_ricercaeOptionMenu.pack(padx=10, side=LEFT)

# Frame tasto modifica dati utente
frame_btn_Modifica = CTkFrame(master=masterFrame_RicercaEcrono, corner_radius=50, bg_color="transparent", fg_color="transparent")
frame_btn_Modifica.pack(side=LEFT)

# FRAME Tasto Modifica Ticket
frame_btn_ticket = CTkFrame(master=masterFrame_RicercaEcrono, corner_radius=50, bg_color="transparent", fg_color="transparent")
frame_btn_ticket.pack(side=LEFT)

# Frame tasto Storico Ticket
frame_btnCrono = CTkFrame(master=masterFrame_RicercaEcrono, corner_radius=50, bg_color="transparent", fg_color="transparent")
frame_btnCrono.pack(side=RIGHT)

frame_labelModalita = CTkFrame(master=app1, corner_radius=50, bg_color="transparent", fg_color="transparent")
frame_labelModalita.pack(pady=3)

# Master frame widgets anagrafici
masterFrame_barre = CTkFrame(master=app1)
masterFrame_barre.pack(pady=3)

frame_clientCellMailpIva = CTkFrame(master=masterFrame_barre)
frame_clientCellMailpIva.pack(padx=10, side=LEFT)

frame_indirizAssegnStatoOggetto = CTkFrame(master=masterFrame_barre)
frame_indirizAssegnStatoOggetto.pack(padx=10, side=LEFT)

masterFrame_txtBox = CTkFrame(master=app1)
masterFrame_txtBox.pack(pady=3)

frame_boxRichiesta = CTkFrame(master=masterFrame_txtBox)
frame_boxRichiesta.pack(padx=10, side=LEFT)

frame_boxLavoroSvolto = CTkFrame(master=masterFrame_txtBox)
frame_boxLavoroSvolto.pack(padx=10, side=LEFT)

masterFrame_accontoEpagare = CTkFrame(master=app1)
masterFrame_accontoEpagare.pack(pady=3)

frame_acconto = CTkFrame(master=masterFrame_accontoEpagare)
frame_acconto.pack(padx=10, side=LEFT)

frame_totPagare = CTkFrame(master=masterFrame_accontoEpagare)
frame_totPagare.pack(padx=10, side=LEFT)

frame_tasti_footer = CTkFrame(master=app1, fg_color="transparent")
frame_tasti_footer.pack(pady=3)

lbl_modalitaCorrente = CTkLabel(master=frame_labelModalita, text="Nessuna Modalità in Corso...", font=("verdana", 32))
lbl_modalitaCorrente.pack(pady=15)

CTkLabel(master=frame_ricercaeOptionMenu, text="Ricerca Cliente Registrato").pack(pady=3)
brr_ricercaCliente = CTkEntry(master=frame_ricercaeOptionMenu, corner_radius=50, placeholder_text="Cerca...", width=200)
brr_ricercaCliente.pack(pady=3)

menuTendinaRicerca = CTkOptionMenu(master=frame_ricercaeOptionMenu, corner_radius=20, values=["Nessun Risultato"], width=200, button_hover_color="#7a848d", fg_color="#2b2b2b", button_color="#2b2b2b", command=autocompila_campi_cliente)
menuTendinaRicerca.pack(pady=3)

CTkLabel(master=frame_clientCellMailpIva, text="Nome e Cognome").pack(pady=3)
brr_Cliente = CTkEntry(master=frame_clientCellMailpIva, corner_radius=50, width=200)
# brr_Cliente.insert(0, nomeCognome)
brr_Cliente.pack(pady=3)

CTkLabel(master=frame_clientCellMailpIva, text="Cellulare").pack(pady=3)
brr_Cellulare = CTkEntry(master=frame_clientCellMailpIva, corner_radius=50, width=200)
# brr_Cellulare.insert(0, numCell)
brr_Cellulare.pack(pady=3)

CTkLabel(master=frame_clientCellMailpIva, text="eMail").pack(pady=3)
brr_eMail = CTkEntry(master=frame_clientCellMailpIva, corner_radius=50, width=200)
# brr_eMail.insert(0, eMail)
brr_eMail.pack(pady=3)

CTkLabel(master=frame_clientCellMailpIva, text="P.Iva").pack(pady=3)
brr_pIva = CTkEntry(master=frame_clientCellMailpIva, corner_radius=50, width=200)
# brr_pIva.insert(0, numIBAN)
brr_pIva.pack(pady=3)

CTkLabel(master=frame_indirizAssegnStatoOggetto, text="Indirizzo").pack(pady=3)
brr_indirizzo = CTkEntry(master=frame_indirizAssegnStatoOggetto, corner_radius=50, width=200)
# brr_indirizzo.insert(0, indirizzoCasa)
brr_indirizzo.pack(pady=3)

CTkLabel(master=frame_indirizAssegnStatoOggetto, text="Oggetto").pack(pady=3)
brr_oggetto = CTkEntry(master=frame_indirizAssegnStatoOggetto, corner_radius=50, width=200)
# brr_oggetto.insert(0, obj_)
brr_oggetto.pack(pady=3)

CTkLabel(master=frame_indirizAssegnStatoOggetto, text="Assegnatario").pack(pady=3)
assegn1 = ["Marco", "Antonino"]
box_Assegnatario = CTkComboBox(master=frame_indirizAssegnStatoOggetto, corner_radius=20, width=200, fg_color="#0064FF", border_color="#0064FF", button_color="#0032FF", values=assegn1)
box_Assegnatario.pack(pady=3)

CTkLabel(master=frame_indirizAssegnStatoOggetto, text="Stato").pack(pady=3)
stato1 = ["In Corso", "In Pausa", "Chiusa"]
box_Stato = CTkOptionMenu(master=frame_indirizAssegnStatoOggetto, corner_radius=20, width=200, button_hover_color="#7a848d", fg_color="#0064FF", button_color="#0032FF", values=stato1)
box_Stato.pack(pady=3)

CTkLabel(master=frame_boxRichiesta, text="Richiesta").pack(pady=3)
box_Richiesta = CTkTextbox(master=frame_boxRichiesta, corner_radius=10, font=("Arial", 12), width=270, height=160)
# box_Richiesta.insert(0.0, testo_richiesta)
box_Richiesta.pack(pady=3)

CTkLabel(master=frame_boxLavoroSvolto, text="Lavoro Svolto").pack(pady=3)
box_lavoroSvolto = CTkTextbox(master=frame_boxLavoroSvolto, corner_radius=10, font=("Arial", 12), width=270, height=160)
# box_lavoroSvolto.insert(0.0, testo_lavoroSvolto)
box_lavoroSvolto.pack(pady=3)

CTkLabel(master=frame_acconto, text="Acconto Cliente").pack(pady=3)
barra_accontoCliente = CTkEntry(master=frame_acconto, corner_radius=50, width=200, justify=CENTER)
# barra_accontoCliente.insert(0, numAcc)
barra_accontoCliente.pack(pady=3)

CTkLabel(master=frame_totPagare, text="Totale da Pagare").pack(pady=3)
barra_TotPagare = CTkEntry(master=frame_totPagare, corner_radius=50, width=200, justify=CENTER)
# barra_TotPagare.insert(0, numTot)
barra_TotPagare.pack(pady=3)

### TASTO MODIFICA DATI UTENTE ###
utente_Img = CTkImage(dark_image=Image.open("media/user_40964.png"), size=(60, 60))
btn_utente = CTkButton(master=frame_btn_Modifica, state="disabled", command=sovrascrivi_cliente, width=60, height=10, hover_color="#2b2b2b", image=utente_Img, corner_radius=200, text="", bg_color="transparent", fg_color="transparent")
btn_utente.pack(pady=10)

### TASTO MODIFICA TICKET ###
ticket_Img = CTkImage(dark_image=Image.open("media/bill_invoice_shop_icon_228233.png"), size=(65, 65))
btn_modifica_ticket = CTkButton(master=frame_btn_ticket, command=esegui_modifica_ticket, state="disabled", width=60, height=10, hover_color="#2b2b2b", image=ticket_Img, corner_radius=200, text="", bg_color="transparent", fg_color="transparent")
btn_modifica_ticket.pack(pady=10)

### TASTO STORICO TICKET ###
crono_Img = CTkImage(dark_image=Image.open("media/wall_clock_time_icon_251125.png"), size=(75, 75))
btn_Crono = CTkButton(master=frame_btnCrono, command=finestra_Ticket, width=15, height=75, hover_color="#2b2b2b", image=crono_Img, corner_radius=200, text="", bg_color="transparent", fg_color="transparent")
btn_Crono.pack(pady=10)

### TASTO BACKUP MANUALE ###
backup_img = CTkImage(dark_image=Image.open("media/automatic_backups_clock.png"), size=(45, 45))
btn_backup = CTkButton(master=frame_tasti_footer, command=backup_manuale, width=65, height=20, corner_radius=200, hover_color="#7a848d", image=backup_img, text="", fg_color="transparent")
btn_backup.pack(pady=3, padx=64, side=LEFT)

### TASTO EMISSIONE TICKET ###
btn_Ticket = CTkButton(master=frame_tasti_footer, state="disabled", width=75, command=salvataggio_dati, text="TICKET", corner_radius=50, hover_color="#7a848d", fg_color="#434343")
btn_Ticket.pack(pady=3, padx=64, side=LEFT)

### TASTO OCCHIO ANTEPRIMA ###
anteprima_img = CTkImage(dark_image=Image.open("media/preview_open_icon.png"), size=(45, 45))
btn_anteprima = CTkButton(master=frame_tasti_footer, state="disabled", image=anteprima_img, width=80, height=30, text="", command=mostra_anteprima_nuovo_ticket, corner_radius=200, hover_color="#7a848d", fg_color="transparent")
btn_anteprima.pack(pady=3, padx=64, side=LEFT)

# Lista tutti widget da monitorare durante la digitazione e per la validazione
tutti_widget_da_monitorare = [
    brr_Cliente, brr_Cellulare, brr_eMail, brr_pIva, brr_indirizzo,
    brr_oggetto, barra_accontoCliente, barra_TotPagare, box_Richiesta
]

# Ciclo per Applicare i Bind ad ogni Entry, per controllare lo Stato ad ogni tasto premuto
for w in tutti_widget_da_monitorare:
    w.bind("<KeyRelease>", valida_campi)

# Lista di tutti i widget di testo in cui vuoi il controllo ortografico
widgets_con_ortografia = [
    brr_Cliente, brr_oggetto, brr_indirizzo, 
    box_Richiesta, box_lavoroSvolto
]

# Funzione ponte per eseguire entrambi i controlli ad ogni KeyRelease
# def gestisci_digitazione(event):
    # valida_campi(event)              # La tua funzione originale per attivare/disattivare i bottoni
    # esegui_controllo_ortografico(event) # Il controllo ortografico corretto in tempo reale

# Ciclo per applicare il bind combinato a tutti i widget da monitorare
# for w in tutti_widget_da_monitorare:
#     w.bind("<KeyRelease>", gestisci_digitazione)

box_Richiesta.bind("<KeyRelease>", valida_campi)
# box_Richiesta.bind("<KeyRelease>", gestisci_digitazione)
# box_lavoroSvolto.bind("<KeyRelease>", gestisci_digitazione)
box_lavoroSvolto.bind("<KeyRelease>", valida_campi)

brr_ricercaCliente.bind("<KeyRelease>", cerca_clienti_db)
app1.bind("<Return>", salvataggio_dati)

app1.mainloop()
