# Guida: Report Power BI – Analisi Magazzino

## Struttura del progetto

```
PowerBI_Magazzino/
├── dati/
│   ├── Depositi.xlsx
│   ├── Causali.xlsx
│   ├── AnagraficaArticoli.xlsx
│   ├── AnagraficaClienti.xlsx
│   ├── OrdiniClienti.xlsx
│   └── MovimentiMagazzino.xlsx
├── genera_dati.py          ← rigenera i file Excel di esempio
├── PowerQuery_Magazzino.m  ← codice Power Query (M)
├── Misure_DAX.dax          ← tutte le misure DAX
└── GUIDA_PowerBI.md        ← questa guida
```

---

## Modello dati (relazioni)

```
AnagraficaClienti  ──(1:n)──►  OrdiniClienti
                                    │
AnagraficaArticoli ──(1:n)──►  MovimentiMagazzino  ◄──(1:n)──  Depositi
                                    ▲                            Causali
                               (1:n - opzionale)
                               OrdiniClienti [via NumeroOrdine]

Calendario         ──(1:n)──►  MovimentiMagazzino
```

---

## PASSO 1 – Carica i dati

1. **Apri Power BI Desktop** → *Recupera dati* → *Excel*
2. Carica i file in questo ordine:

| File                    | Nome query             |
|:------------------------|:-----------------------|
| Depositi.xlsx           | Depositi               |
| Causali.xlsx            | Causali                |
| AnagraficaArticoli.xlsx | AnagraficaArticoli     |
| AnagraficaClienti.xlsx  | AnagraficaClienti      |
| OrdiniClienti.xlsx      | OrdiniClienti          |
| MovimentiMagazzino.xlsx | MovimentiMagazzino     |

3. Per ogni file: *Trasforma dati* → *Editor avanzato* → incolla il codice dalla sezione corrispondente di `PowerQuery_Magazzino.m`
4. Aggiorna il percorso `C:\PowerBI_Magazzino\dati\` se necessario
5. Crea una **nuova query vuota** per il **Calendario** e incolla l'ultima sezione
6. *Chiudi e applica*

---

## PASSO 2 – Relazioni (Vista Modello)

| Tabella "1"        | Chiave               | Tabella "n"          | Chiave               |
|:-------------------|:---------------------|:---------------------|:---------------------|
| AnagraficaArticoli | CodiceArticolo       | MovimentiMagazzino   | CodiceArticolo       |
| Depositi           | CodiceDeposito       | MovimentiMagazzino   | CodiceDeposito       |
| Causali            | CodiceCausale        | MovimentiMagazzino   | CodiceCausale        |
| OrdiniClienti      | NumeroOrdine         | MovimentiMagazzino   | NumeroOrdine         |
| AnagraficaClienti  | CodiceCliente        | OrdiniClienti        | CodiceCliente        |
| Calendario         | Data                 | MovimentiMagazzino   | Data                 |

> Sulla tabella **Calendario**: tasto destro → *Contrassegna come tabella data* → colonna `Data`

---

## PASSO 3 – Tabella misure

1. *Modellazione* → *Nuova tabella* → `_Misure = {""}`
2. Elimina la colonna creata automaticamente
3. Per ogni misura nel file `Misure_DAX.dax`: seleziona **_Misure** → *Nuova misura* → incolla

---

## PASSO 4 – Pagine del report

### Pagina 1 – Panoramica Magazzino

| Visual            | Campi / Misure                                           |
|:------------------|:---------------------------------------------------------|
| Card (4 KPI)      | `Valore Magazzino`, `N. Articoli`, `Articoli Sotto Scorta`, `Giorni Copertura Medi` |
| Card testo        | `KPI Stato Scorte`                                       |
| Grafico a barre   | Asse: Categoria · Valori: `Valore Magazzino`             |
| Grafico a torta   | Legenda: Categoria · Valori: `% Valore Magazzino`        |
| Tabella articoli  | Codice, Descrizione, `Giacenza Attuale`, `ScortaMinima`, `Giorni Copertura` |
| Slicer            | Categoria, Deposito                                       |

---

### Pagina 2 – Movimenti

| Visual            | Campi / Misure                                           |
|:------------------|:---------------------------------------------------------|
| Grafico a linee   | Asse: AnnoMese · Serie: `Totale Carichi`, `Totale Scarichi` |
| Grafico colonne   | Asse: Mese · Valori: `Carichi YTD`, `Scarichi YTD`      |
| Card              | `Delta% Carichi MoM`, `Delta% Scarichi MoM`              |
| Matrice           | Righe: Deposito · Colonne: TipoMovimento · Valori: `N. Movimenti` |
| Matrice           | Righe: DescrizioneCausale · Valori: `N. Movimenti`, `Totale Carichi`, `Totale Scarichi` |
| Slicer            | Anno, Trimestre, TipoMovimento, Deposito                  |

---

### Pagina 3 – Analisi ABC & Rotazione

| Visual            | Campi / Misure                                           |
|:------------------|:---------------------------------------------------------|
| Grafico a barre   | Asse: Descrizione · Valori: `Valore Scarichi` (desc)     |
| Grafico a linee   | `% Cumulata Scarichi` (curva di Pareto)                  |
| Tabella           | Codice, Descrizione, `Classe ABC`, `Indice Rotazione`, `Giorni Copertura`, `Giacenza Attuale` |
| Grafico dispersione | X: `Indice Rotazione` · Y: `Valore Magazzino` · Dimensione: `Giacenza Attuale` |
| Slicer            | Classe ABC, Categoria                                     |

---

### Pagina 4 – Ordini Clienti

| Visual            | Campi / Misure                                           |
|:------------------|:---------------------------------------------------------|
| Card (4 KPI)      | `N. Ordini`, `Fatturato Ordini`, `% Ordini Evasi`, `Lead Time Medio` |
| Grafico a linee   | Asse: AnnoMese · Valori: `Fatturato Ordini`              |
| Grafico a barre   | Asse: RagioneSociale · Valori: `Fatturato Ordini` (top 10) |
| Torta             | Legenda: Stato · Valori: `N. Ordini`                     |
| Tabella clienti   | RagioneSociale, `N. Ordini`, `Fatturato Ordini`, `% Fatturato Cliente` |
| Slicer            | Anno, Stato, Provincia                                    |

---

### Pagina 5 – Alert Sotto Scorta

| Visual            | Campi / Misure                                           |
|:------------------|:---------------------------------------------------------|
| KPI visual        | `Articoli Sotto Scorta` vs target 0                      |
| Tabella filtrata  | Solo articoli con `Giacenza Attuale` < `ScortaMinima`    |
| Colonne tabella   | Codice, Descrizione, Categoria, Deposito, `Giacenza Attuale`, `ScortaMinima`, `Giorni Copertura` |
| Formattazione cond.| Rosso se `Giorni Copertura` < 7, Giallo se < 15         |
| Card              | `Articoli a Zero`                                        |

---

## PASSO 5 – Formattazione condizionale

### Tabella articoli – colonna "Giorni Copertura"
- Rosso: `[Giorni Copertura] < 7`
- Giallo: `[Giorni Copertura] < 15`
- Verde: altrimenti

### Tabella ABC – colonna "Classe ABC"
- Verde: `"A - Alto valore"`
- Giallo: `"B - Medio valore"`
- Grigio: `"C - Basso valore"`

### Tabella ordini – colonna "Stato"
- Verde: `"Evaso"`
- Arancio: `"In lavorazione"` / `"Evaso parziale"`
- Rosso: `"Annullato"`

---

## Riepilogo misure DAX

| Sezione      | Misura                      | Descrizione                                  |
|:-------------|:----------------------------|:---------------------------------------------|
| Giacenze     | `Giacenza Attuale`          | Saldo cumulativo carichi – scarichi           |
|              | `Giacenza a Data`           | Saldo al giorno selezionato                   |
|              | `Articoli Sotto Scorta`     | Articoli con giacenza < soglia minima         |
|              | `Articoli a Zero`           | Articoli esauriti                             |
| Valore       | `Valore Magazzino`          | Giacenza × prezzo acquisto                   |
|              | `Valore Potenziale Vendita` | Giacenza × prezzo vendita                    |
|              | `Margine Potenziale`        | Differenza valore vendita – acquisto          |
|              | `% Valore Magazzino`        | Quota % per categoria / articolo             |
| Movimenti    | `Totale Carichi/Scarichi`   | Quantità movimentate per tipo                |
|              | `Carichi/Scarichi YTD`      | Cumulato dall'inizio anno                    |
|              | `Delta% MoM`                | Variazione % mese su mese                    |
| Rotazione    | `Consumo Medio Giornaliero` | Media 90gg degli scarichi                    |
|              | `Giorni Copertura`          | Giorni di stock residuo                      |
|              | `Indice Rotazione`          | Scarichi YTD / Giacenza attuale              |
|              | `Classe ABC`                | Classificazione A/B/C per valore scaricato   |
| Ordini       | `Fatturato Ordini`          | Somma TotaleOrdine nel periodo               |
|              | `% Ordini Evasi`            | Tasso di completamento ordini                |
|              | `Lead Time Medio`           | Giorni medi ordine → consegna                |
|              | `Delta% Fatturato MoM`      | Variazione % fatturato mese su mese          |
