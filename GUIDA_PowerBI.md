# Guida: Report Power BI – Analisi Magazzino

## Struttura del progetto

```
PowerBI_Magazzino/
├── dati/
│   ├── Fornitori.xlsx
│   ├── Articoli.xlsx
│   └── Movimenti.xlsx
├── genera_dati.py          ← rigenera i file Excel di esempio
├── PowerQuery_Magazzino.m  ← codice Power Query (M)
├── Misure_DAX.dax          ← tutte le misure DAX
└── GUIDA_PowerBI.md        ← questa guida
```

---

## PASSO 1 – Carica i dati in Power BI Desktop

1. **Apri Power BI Desktop** → *Recupera dati* → *Excel*
2. Carica i tre file in questa sequenza:
   - `Fornitori.xlsx` → tabella **Fornitori**
   - `Articoli.xlsx` → tabella **Articoli**
   - `Movimenti.xlsx` → tabella **Movimenti**
3. Per ciascun file, nell'anteprima clicca **Trasforma dati**
4. Nell'**Editor di Power Query**, apri *Editor avanzato* e incolla
   il codice dalla sezione corrispondente di `PowerQuery_Magazzino.m`
5. Aggiorna il percorso dei file se necessario (riga `File.Contents(...)`)
6. Ripeti per la query **Calendario** (crea una nuova query vuota)
7. Clicca **Chiudi e applica**

---

## PASSO 2 – Crea le relazioni (Vista Modello)

Vai in **Vista Modello** e crea queste relazioni (1:Molti):

| Tabella "1"     | Colonna chiave     | Tabella "Molti" | Colonna chiave    |
|:----------------|:-------------------|:----------------|:------------------|
| Articoli        | Codice_Articolo     | Movimenti       | Codice_Articolo   |
| Fornitori       | ID_Fornitore        | Articoli        | ID_Fornitore      |
| Calendario      | Data                | Movimenti       | Data              |

> **Importante:** sulla tabella **Calendario** imposta
> *Contrassegna come tabella data* → colonna `Data`

---

## PASSO 3 – Crea la tabella misure

1. *Modellazione* → *Nuova tabella*
2. Formula: `_Misure = {""}` poi elimina la colonna di testo
3. Rinomina la tabella in **_Misure**
4. Per ogni misura nel file `Misure_DAX.dax`:
   - Seleziona la tabella **_Misure**
   - *Nuova misura* → incolla il codice DAX

---

## PASSO 4 – Layout del report (pagine consigliate)

### Pagina 1 – Panoramica

| Visual             | Misure / Campi                                    |
|:-------------------|:--------------------------------------------------|
| Card               | `Valore Magazzino`, `N. Articoli`                 |
| Card               | `Articoli Sotto Scorta`, `Articoli a Zero`        |
| Card               | `KPI Stato Scorte`                                |
| Grafico a barre    | Asse: Categoria · Valori: `Valore Magazzino`      |
| Grafico a torta    | Legenda: Categoria · Valori: `% Valore Magazzino` |
| Tabella            | Articoli con `Giacenza Attuale`, `Scorta_Minima`, `Giorni Copertura` |

---

### Pagina 2 – Movimenti

| Visual             | Misure / Campi                                              |
|:-------------------|:------------------------------------------------------------|
| Grafico a linee    | Asse: AnnoMese · Valori: `Totale Carichi`, `Totale Scarichi` |
| Grafico a colonne  | Asse: Mese · Valori: `Carichi YTD`, `Scarichi YTD`          |
| Card               | `Delta% Carichi MoM`, `Delta% Scarichi MoM`                 |
| Matrice            | Righe: Categoria · Col: Anno · Valori: `Totale Scarichi`    |
| Slicer             | Anno, Trimestre, Tipo (CARICO / SCARICO)                    |

---

### Pagina 3 – Analisi ABC & Rotazione

| Visual             | Misure / Campi                                              |
|:-------------------|:------------------------------------------------------------|
| Grafico a barre    | Asse: Descrizione · Valori: `Valore Scarichi` (ordinato desc) |
| Grafico a linee    | % cumulata (curva di Pareto)                                |
| Tabella            | Codice, Descrizione, `Classe ABC`, `Indice Rotazione`, `Giorni Copertura` |
| Grafico dispersione| X: `Indice Rotazione` · Y: `Valore Magazzino` · Dimensione: `Giacenza Attuale` |
| Slicer             | Classe ABC, Categoria, Fornitore                            |

---

### Pagina 4 – Sotto Scorta (Alert)

| Visual             | Misure / Campi                                              |
|:-------------------|:------------------------------------------------------------|
| Tabella filtrata   | Mostra solo articoli con `Giacenza Attuale` < `Scorta_Minima` |
| Colonne suggerite  | Codice, Descrizione, Fornitore, `Giacenza Attuale`, `Scorta_Minima`, `Giorni Copertura`, `Lead_Time_gg` |
| Formattazione cond.| Colore rosso se `Giorni Copertura` < `Lead_Time_gg`         |
| KPI Visual         | `Articoli Sotto Scorta` vs target 0                         |

---

## PASSO 5 – Formattazione condizionale suggerita

### Tabella Articoli – colonna "Giorni Copertura"
- **Rosso** → `[Giorni Copertura] < RELATED(Fornitori[Lead_Time_gg])`
- **Giallo** → `[Giorni Copertura] < RELATED(Fornitori[Lead_Time_gg]) * 1.5`
- **Verde** → altrimenti

### Tabella ABC – colonna "Classe ABC"
- **Verde** → "A – Alto valore"
- **Giallo** → "B – Medio valore"
- **Grigio** → "C – Basso valore"

---

## PASSO 6 – Aggiornamento dati

Per collegare i tuoi file reali al posto di quelli di esempio:

1. *Trasforma dati* → *Impostazioni origine dati*
2. Modifica il percorso dei tre file Excel
3. Clicca **Aggiorna** per ricaricare

Per aggiornamento automatico (cloud):
- Pubblica su **Power BI Service**
- Configura **Gateway dati locale** se i file sono su rete aziendale
- Imposta una pianificazione di aggiornamento (es. ogni giorno alle 07:00)

---

## Riepilogo misure DAX

| Misura                     | Descrizione                                   |
|:---------------------------|:----------------------------------------------|
| `Giacenza Attuale`         | Saldo cumulativo carichi – scarichi            |
| `Giacenza a Data`          | Saldo al giorno selezionato nello slicer       |
| `Valore Magazzino`         | Giacenza × prezzo acquisto                    |
| `% Valore Magazzino`       | Quota % per categoria / articolo              |
| `Articoli Sotto Scorta`    | Conteggio articoli con giacenza < soglia       |
| `Consumo Medio Giornaliero`| Media 90gg degli scarichi                      |
| `Giorni Copertura`         | Giorni di stock residuo al ritmo attuale       |
| `Indice Rotazione`         | Scarichi YTD / Giacenza attuale               |
| `Classe ABC`               | Classificazione A/B/C per valore scaricato     |
| `Delta% Carichi MoM`       | Variazione % carichi vs mese precedente        |
| `Carichi / Scarichi YTD`   | Cumulato dall'inizio anno                     |
| `KPI Stato Scorte`         | Testo di riepilogo per la card di allerta      |
