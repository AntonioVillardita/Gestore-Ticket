![](preview%201.png)
![](preview%202.png)
![](preview%203.png)
![](preview%204.png)
![](preview%205.png)
![](preview%206.png)
![](preview%207.png)
![](preview%208.png)
![](preview%209.png)
![](preview%2010.png)
![](preview%2011.png)

# Gestore Ticket

## Descrizione

Il progetto personale più grande fatto ad oggi. Nasce dall'esigenza di un amico, proprietario di un negozio, con lo scopo di aiutarlo a gestire il grande flusso di dati dei clienti e Ticket da emettere con compilazione automatica in alcuni campi e semplificando tutto il resto rispetto al metodo tradizionale, ma soprattutto nell'ottica di migliorare la semplicità d'esecuzione. Sviluppato affiancando l'IA per velocizzare i tempi MA analizzando tutto SEMPRE attentamente.

## Esempio di Utilizzo

### Presentazione

All'avvio l'App si presenta con vari campi, li spiegherò divisi in "***aree***" di utilizzo per rendere più intuitivo il funzionamento.

### Diplay Modalità

Sotto l'**Header** vedrete scritto "Nessuna Modalità in corso...", questa zona serve per mostrare in che ***modalità*** vi ritrovate, allo scopo di rendere ancora più ***intuitivo*** l'utilizzo e prevenire eventuali ***problemi***.  
Tutte le voci mostrate sono:

- Nessuna Modalità in corso...
- Registrazione Dati Nuovo Cliente
- Emissione Nuovo Ticket
- Modifica Dati Cliente
- Modifica Dati Ticket

### Campi Anagrafici & Registrazione Nuovo Cliente

Il ***corpo*** dell'App è composto da vari ***campi*** tra cui (in ordine): "Nome e Cognome", "Cellulare", "eMail", "Piva" e "Indirizzo", che sono i campi ***necessari*** SOLO per ***registrare*** i dati ***anagrafici*** del ***cliente*** (di cui obbligatori ***SOLO*** "Nome e Cognome" e "Cellulare").  
Dopo aver inserito i dati ***Anagrafici*** del ***cliente***, noterete il ***cambio*** del nome sul ***Diplay Modalità***, e infatti potrete ***salvarli*** cliccando sull'unico tasto in alto che si illumina/accende con un alone di colore azzurro scuro/blu attorno, cioè il tasto Utente col + e la penna che serve per ***registrare*** i dati di un ***nuovo cliente***.

### Ricerca & Modifica Dati Cliente Registrato

Dopo aver ***registrato*** il ***cliente***, lo si può ***cercare*** in alto a SX nella barra di ***ricerca*** "Ricerca Cliente Registrato". La ricerca è ***molto flessibile*** quindi accetta ***Numeri***, sia ***Maiuscole*** che ***Minuscole*** a prescindere da come lo abbiate scritto, e potrete digitare sia solo il nome che solo il cognome, anche scrivendo soltanto qualche lettera (e lo stesso vale per ***nomi di Aziende*** ecc...).  
Dopo aver ***cliccato*** sul ***nome*** del cliente ***scelto***, tutti i suoi ***dati*** vengono inseriti nei campi ***Anagrafici*** (noterete il ***cambio*** del nome sul ***Diplay Modalità***) e adesso potrete fare ***qualsiasi modifica*** (ma ***SOLO*** nei campi ***Anagrafici***), dopo aver finito le modifiche desiderate, per ***confermarle*** dovrete ***cliccare*** l'unico tasto in alto che si illumina/accende con un alone di colore azzurro scuro/blu attorno, cioè il tasto Utente con il + e la penna che serve per ***modificare*** i ***dati*** di un ***cliente già registrato***.

### Campi Emissione Ticket

Il resto dei ***Campi*** del ***corpo*** ovvero "Oggetto", "Assegnatario", "Stato", "Richiesta", "Lavoro Svolto", "Acconto Cliente", "Totale da Pagare" sono i campi ***necessari*** per l'***Emissione del Ticket*** (di cui OBBLIGATORI "Oggetto", "Assegnatario", "Stato", poi "Richiesta" o "Lavoro Svolto", poi "Acconto Cliente" o "Totale da Pagare".  
Per maggiore chiarezza: sia per "Richiesta" e "Lavoro Svolto" che per "Acconto Cliente" e "Totale da Pagare" è ***obbligatorio SOLO*** 1 dei 2 campi).  
Dopo aver inserito i ***dati*** nei campi ***OBBLIGATORI***, noterete il ***cambio*** del nome sul ***Diplay Modalità***, e che il ***tasto*** in basso a DX con l'***icona occhio*** diventa ***cliccabile***, serve per mostrare l'***anteprima*** dei dati del ***ticket*** sottoforma di ***documento***, dove sulla DX avrete altri 3 tasti dove poter tornare a ***modificare*** i dati, ***stampare*** il documento in formato A4 (***confermando*** i dati inseriti ed ***emettendo*** il ***Ticket***), poi il tasto ***CONFERMA*** per emetterlo ***SENZA stamparlo***, oppure nella ***Home*** dell'App, in ***basso*** al ***centro*** noterete che si accende/illumina il ***tasto*** "TICKET" di colore ***blu***, dove ***cliccando*** serve per ***confermare*** il ***salvataggio*** dei ***dati Ticket*** e quindi anche la sua ***emissione***.  
Ciò permette di ***inserire*** questi dati in una ***riga*** successiva ***ANCHE*** nel file "***Tutti_i_Ticket.xlsx***".

### Cronologia Ticket

Cliccando sul ***tasto*** col ***simbolo Orologio*** in alto a DX, permette di aprire la ***finestra dello "Storico Ticket"***.  
Questa finestra ***mostra*** TUTTI i ***Ticket già emessi***, con tutti i ***dati mostrati*** dalle omonime ***colonne***: "OGGETTO", "DATA" ecc...  
In alto è presente una ***barra di ricerca flessibile*** come quella della ***Home***, con accanto un ***menù a tendina*** che funge da ***filtro ricerca*** in base allo ***Stato del Ticket*** (in modo da mostrare meno risultati).  
La ***tabella*** dei ***Ticket*** è divisa in ***Pagine***, mostra ***10 Ticket per pagina*** infatti in basso sono presenti i ***tasti per la navigazione*** dove al ***centro*** viene specificato il ***n° Pagina***.  

Ogni ***riga*** è composta da 2 parti:

1. Cliccando su una ***qualunque*** parte della riga, ***esclusa l'ultima colonna***, permette di ***tornare*** nella Home per ***modificare*** i ***dati del ticket già emesso***.
2. Mentre cliccando nell'***ultima colonna*** della ***riga*** del ***ticket*** scelto, sul ***tasto "anteprima"*** nella ***colonna "AZIONI"***, permette di ***visualizzarne*** i dati come un'***anteprima Documento di Stampa***, sempre con la possibilità di ***Stamparlo*** attraverso il ***tasto***.

### Backup Manuale & Automatico

L'App è munita anche della funzione di ***Backup***.  
Si effettua sia ***Automaticamente*** 1 volta a ***Settimana*** (***Martedì***), sia ***Manualmente*** dal ***tasto*** in basso a SX nella ***Home*** (colonna di ***Dischi*** con piccolo ***orologio*** a DX) ogni volta che nasce l'esigenza.  

Il ***Backup*** avviene creando la ***cartella "Backup_DB"*** nel seguente ***percorso***:  
**"C:\Users\UTENTE\Music"**

e lo ***applica*** ai seguenti ***file***:

1. **"Tutti_i_Ticket.xlsx"**
2. **"clienti.db"**
3. **"ticket.db"**
4. **"counter_TKT.txt"**

## Dettagli Struttura

- ***Creazione*** dei seguenti file all'avvio (mostrati tramite finestra ***Popup***):
    1. Cartella "file"
    2. "clienti.db"
    3. "ticket.db"
    4. "counter_TKT.txt"

- ***Dopo l'emissione del 1° ticket*** avviene:
    1. ***Creazione*** del file "***Tutti_i_Ticket.xlsx***" all'interno della cartella "***files***"
        - Che contiene la ***Cronologia/Storico*** in ***Excel*** di tutti i ***Ticket già emessi***.

- ***Creazione backup automatico settimanale*** (Martedì) e ***manuale dal tasto***, che avviene ***dopo*** la creazione della cartella "***Backup_DB***", dove viene ***creata*** nel percorso "***C:\Users\UTENTE\Music***", dove al suo interno ***crea*** i seguenti ***file***:
    1. "Tutti_i_Ticket.xlsx"
    2. "clienti.db"
    3. "ticket.db"
    4. "counter_TKT.txt"

- ***Creazione*** del file "***ultimo_backup.txt***" nella ***cartella*** "***files***", ***dopo*** il ***primo backup manuale o automatico***

- ***Inserisce*** i dati ***anagrafici*** del ***cliente*** in "***clienti.db***", mentre i dati dei ***Ticket*** li ***inserisce*** sia nel ***file Excel*** "***Tutti_i_Ticket.xlsx***" che nel ***file*** "***ticket.db***" per ***mostrarli*** nello ***Storico Ticket***, ***all'interno dell'App***

- Permette di ***mostrare l'Anteprima*** di un ***Ticket***, ***prima*** di emetterlo

- Permette di ***emettere un Ticket*** sia da 0 inserendo tutti i dati **manualmente**, che caricandoli dal database ***SOLO SE già presenti***

- Permette sia di ***Caricare*** che ***Modificare*** i dati di un ticket ***già emesso***

- Permette sia di ***Caricare*** che ***Modificare*** i dati ***Anagrafici*** di un cliente ***già registrato***

- Contiene una ***Tabella*** sullo ***Storico/Cronologia dei Ticket***, che mostra tutti i dati di tutti i Ticket già emessi.

## Installazione

***È necessario avere ESCLUSIVAMENTE LibreOffice o Microsoft Office e bisogna impostarlo come predefinito.***

***È obbligatoria la presenza del file "ticket_template.xlsx" nella cartella "files".***

**È richiesta la versione minima v3.7 di Python.**  
[Aggiorna](https://www.python.org/downloads/)

**Se vuoi installare tutto contemporaneamente esegui questo nel terminale:**
```
pip install customtkinter CTkMessagebox CTkTable PyMuPDF pywin32 openpyxl Pillow
```

**Installa il Framework grafico moderno:**  
```
pip install customtkinter
```

**Se ce l'hai già, aggiornala con:**
```
pip install customtkinter --upgrade
```

**Installa la Libreria "Pillow" per mostrare le icone e le anteprime dei documenti:**
```
pip install pillow
```

**Installa la Libreria "CTkMessagebox" per permettere la comparsa delle finestre Popup di avviso evento:**
```
pip install CTkMessagebox
```

**Installa la Libreria "CTkTable" per mostrare la griglia della Cronologia dei Ticket già emessi:**
```
pip install CTkTable
```

**Installa la Libreria "PyMuPDF" per permettere la conversione e lettura del file Excel in PDF, per mostrare le anteprime:**
```
pip install PyMuPDF
```

**Installa la Libreria "openpyxl" per permettere la lettura e scrittura sui file Excel:**
```
pip install openpyxl
```

**Installa la Libreria "pywin32" per permettere la lettura e conversione del file Excel in PDF e anche per dare l'input per la stampa:**
```
pip install pywin32
```
