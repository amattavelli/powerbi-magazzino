"""
Generatore dati di esempio per Power BI – Analisi Magazzino
Struttura: AnagraficaArticoli, MovimentiMagazzino, Depositi,
           Causali, OrdiniClienti, AnagraficaClienti
Esegui: pip install openpyxl pandas && python genera_dati.py
"""

import random
import pandas as pd
from datetime import date, timedelta

random.seed(42)
OUTPUT_DIR = "dati"

# ─────────────────────────────────────────────────────────────
# 1. DEPOSITI
# ─────────────────────────────────────────────────────────────
depositi = [
    {"CodiceDeposito": "DEP01", "NomeDeposito": "Magazzino Centrale",  "Citta": "Milano",   "Responsabile": "Marco Bianchi"},
    {"CodiceDeposito": "DEP02", "NomeDeposito": "Magazzino Nord",       "Citta": "Torino",   "Responsabile": "Laura Verdi"},
    {"CodiceDeposito": "DEP03", "NomeDeposito": "Magazzino Sud",        "Citta": "Napoli",   "Responsabile": "Giovanni Russo"},
    {"CodiceDeposito": "DEP04", "NomeDeposito": "Deposito Esterno A",   "Citta": "Bologna",  "Responsabile": "Sara Neri"},
    {"CodiceDeposito": "DEP05", "NomeDeposito": "Deposito Esterno B",   "Citta": "Firenze",  "Responsabile": "Paolo Conti"},
]
df_depositi = pd.DataFrame(depositi)

# ─────────────────────────────────────────────────────────────
# 2. CAUSALI
# ─────────────────────────────────────────────────────────────
causali = [
    {"CodiceCausale": "CAR01", "DescrizioneCausale": "Acquisto da fornitore",      "TipoMovimento": "CARICO",  "IncideSuOrdine": False},
    {"CodiceCausale": "CAR02", "DescrizioneCausale": "Reso da cliente",             "TipoMovimento": "CARICO",  "IncideSuOrdine": True},
    {"CodiceCausale": "CAR03", "DescrizioneCausale": "Carico da produzione",        "TipoMovimento": "CARICO",  "IncideSuOrdine": False},
    {"CodiceCausale": "CAR04", "DescrizioneCausale": "Apertura inventario",         "TipoMovimento": "CARICO",  "IncideSuOrdine": False},
    {"CodiceCausale": "SCA01", "DescrizioneCausale": "Vendita a cliente",           "TipoMovimento": "SCARICO", "IncideSuOrdine": True},
    {"CodiceCausale": "SCA02", "DescrizioneCausale": "Scarico per produzione",      "TipoMovimento": "SCARICO", "IncideSuOrdine": False},
    {"CodiceCausale": "SCA03", "DescrizioneCausale": "Reso a fornitore",            "TipoMovimento": "SCARICO", "IncideSuOrdine": False},
    {"CodiceCausale": "SCA04", "DescrizioneCausale": "Scarico per conto lavoro",    "TipoMovimento": "SCARICO", "IncideSuOrdine": False},
    {"CodiceCausale": "TRA01", "DescrizioneCausale": "Trasferimento tra depositi",  "TipoMovimento": "CARICO",  "IncideSuOrdine": False},
]
df_causali = pd.DataFrame(causali)

# ─────────────────────────────────────────────────────────────
# 3. ANAGRAFICA ARTICOLI
# ─────────────────────────────────────────────────────────────
articoli_raw = [
    ("ART001", "Condensatore 100µF",        "Elettronica",  "PZ",  0.45, 1.20,  50),
    ("ART002", "Resistenza 10kΩ",           "Elettronica",  "PZ",  0.12, 0.35, 200),
    ("ART003", "Microcontrollore STM32",    "Elettronica",  "PZ",  8.50,22.00,  30),
    ("ART004", "Cavo coassiale RG58",       "Elettronica",  "MT",  1.20, 3.50, 100),
    ("ART005", "Lamiera acciaio 2mm",       "Metalli",      "MT",  3.80, 9.00,  20),
    ("ART006", "Profilo alluminio 40x40",   "Metalli",      "MT",  2.60, 6.50,  15),
    ("ART007", "Vite M6x20 Inox",          "Metalli",      "PZ",  0.08, 0.25, 500),
    ("ART008", "Tubo PVC Ø32",             "Plastiche",    "MT",  1.90, 4.80,  40),
    ("ART009", "Raccordo T Ø25",           "Plastiche",    "PZ",  0.65, 1.80,  80),
    ("ART010", "Granulo PP naturale",       "Plastiche",    "KG", 22.00,48.00,  10),
    ("ART011", "Solvente isopropilico",     "Chimica",      "LT",  4.50,11.00,  15),
    ("ART012", "Resina epossidica bicomp.", "Chimica",      "KG", 18.00,42.00,   8),
    ("ART013", "Cuscinetto 6202-2RS",       "Meccanica",    "PZ",  1.80, 4.50,  60),
    ("ART014", "Cinghia dentata T5-500",    "Meccanica",    "PZ",  3.20, 8.00,  25),
    ("ART015", "Pneumatico 195/65 R15",    "Meccanica",    "PZ", 52.00,95.00,  10),
    ("ART016", "LED RGB 5mm",              "Elettronica",  "PZ",  0.22, 0.65, 300),
    ("ART017", "Relè 12V 10A",             "Elettronica",  "PZ",  1.10, 3.20,  50),
    ("ART018", "Tronchetto HDPE Ø110",     "Plastiche",    "MT",  7.40,18.00,  12),
    ("ART019", "Acido cloridrico 30%",      "Chimica",      "LT",  9.00,22.00,   5),
    ("ART020", "Flangia DN50 PN16",        "Metalli",      "PZ",  6.70,16.00,  20),
]

df_articoli = pd.DataFrame([{
    "CodiceArticolo": r[0], "Descrizione": r[1], "Categoria": r[2],
    "UnitaMisura": r[3], "PrezzoAcquisto": r[4], "PrezzoVendita": r[5],
    "ScortaMinima": r[6]
} for r in articoli_raw])

# ─────────────────────────────────────────────────────────────
# 4. ANAGRAFICA CLIENTI
# ─────────────────────────────────────────────────────────────
clienti_raw = [
    ("CLI001", "Techno Solutions Srl",    "Via Roma 12",        "Milano",   "MI", "IT01234567890"),
    ("CLI002", "Officine Meccaniche SpA", "Corso Italia 45",    "Torino",   "TO", "IT09876543210"),
    ("CLI003", "Plastik Nord Srl",        "Via Garibaldi 8",    "Bergamo",  "BG", "IT11223344556"),
    ("CLI004", "Elettro Sud SpA",         "Viale Kennedy 33",   "Napoli",   "NA", "IT66778899001"),
    ("CLI005", "Chimica Verde Srl",       "Via Po 77",          "Bologna",  "BO", "IT55443322110"),
    ("CLI006", "Metal Works SpA",         "Piazza Duomo 1",     "Brescia",  "BS", "IT33221100998"),
    ("CLI007", "Automazione Italia Srl",  "Via Dante 90",       "Padova",   "PD", "IT77889900112"),
    ("CLI008", "Industria Futura SpA",    "Corso Vittorio 15",  "Firenze",  "FI", "IT22334455667"),
]

df_clienti = pd.DataFrame([{
    "CodiceCliente": r[0], "RagioneSociale": r[1], "Indirizzo": r[2],
    "Citta": r[3], "Provincia": r[4], "PartitaIVA": r[5]
} for r in clienti_raw])

# ─────────────────────────────────────────────────────────────
# 5. ORDINI CLIENTI
# ─────────────────────────────────────────────────────────────
start_date = date(2024, 1, 1)
end_date   = date(2025, 12, 31)
stati_ordine = ["Confermato", "In lavorazione", "Evaso", "Evaso parziale", "Annullato"]
pesi_stati   = [0.15, 0.10, 0.60, 0.10, 0.05]

ordini = []
ord_num = 1
current = start_date
while current <= end_date:
    n = random.randint(0, 3)
    for _ in range(n):
        cliente   = random.choice(df_clienti["CodiceCliente"].tolist())
        data_cons = current + timedelta(days=random.randint(7, 30))
        stato     = random.choices(stati_ordine, weights=pesi_stati)[0]
        articoli_ordine = random.sample(df_articoli["CodiceArticolo"].tolist(), random.randint(1, 5))
        righe = []
        for art in articoli_ordine:
            prezzo = df_articoli.loc[df_articoli["CodiceArticolo"] == art, "PrezzoVendita"].values[0]
            qty    = random.randint(1, 50)
            righe.append(prezzo * qty)
        ordini.append({
            "NumeroOrdine":  f"ORD-{current.year}-{ord_num:05d}",
            "DataOrdine":    current,
            "CodiceCliente": cliente,
            "DataConsegna":  data_cons,
            "Stato":         stato,
            "NumRighe":      len(righe),
            "TotaleOrdine":  round(sum(righe), 2),
        })
        ord_num += 1
    current += timedelta(days=1)

df_ordini = pd.DataFrame(ordini)
df_ordini["DataOrdine"]   = pd.to_datetime(df_ordini["DataOrdine"])
df_ordini["DataConsegna"] = pd.to_datetime(df_ordini["DataConsegna"])

# ─────────────────────────────────────────────────────────────
# 6. MOVIMENTI MAGAZZINO
# ─────────────────────────────────────────────────────────────
codici_dep     = df_depositi["CodiceDeposito"].tolist()
codici_causale = df_causali["CodiceCausale"].tolist()
causali_carico = df_causali[df_causali["TipoMovimento"] == "CARICO"]["CodiceCausale"].tolist()
causali_scarico= df_causali[df_causali["TipoMovimento"] == "SCARICO"]["CodiceCausale"].tolist()
num_ordini     = df_ordini["NumeroOrdine"].tolist()

# Giacenze iniziali per deposito (DEP01 è il principale)
giacenze = {}
for art in df_articoli["CodiceArticolo"]:
    scorta = df_articoli.loc[df_articoli["CodiceArticolo"] == art, "ScortaMinima"].values[0]
    giacenze[(art, "DEP01")] = int(scorta * 5)
    giacenze[(art, "DEP02")] = int(scorta * 2)
    for dep in ["DEP03", "DEP04", "DEP05"]:
        giacenze[(art, dep)] = int(scorta * random.uniform(0.5, 1.5))

movimenti = []
mov_id = 1

# Carichi di apertura (01/01/2024)
for (art, dep), qty in giacenze.items():
    movimenti.append({
        "IDMovimento":    mov_id,
        "Data":           date(2024, 1, 1),
        "CodiceArticolo": art,
        "CodiceDeposito": dep,
        "CodiceCausale":  "CAR04",
        "NumeroOrdine":   None,
        "Quantita":       qty,
        "Note":           "Giacenza iniziale",
    })
    mov_id += 1

# Movimenti giornalieri
current = start_date + timedelta(days=1)
while current <= end_date:
    n_mov = random.randint(3, 8)
    for _ in range(n_mov):
        art = random.choice(df_articoli["CodiceArticolo"].tolist())
        dep = random.choice(codici_dep)
        saldo = giacenze.get((art, dep), 0)
        scorta = df_articoli.loc[df_articoli["CodiceArticolo"] == art, "ScortaMinima"].values[0]

        # Scegli tipo movimento
        peso_carico = 0.65 if saldo < scorta * 1.5 else 0.35
        tipo = "CARICO" if random.random() < peso_carico else "SCARICO"

        if tipo == "CARICO":
            causale = random.choice(causali_carico)
            qty = random.randint(int(scorta * 0.5), int(scorta * 3))
            num_ord = None
        else:
            causale = random.choice(causali_scarico)
            max_sc = max(1, int(saldo * 0.4))
            qty = random.randint(1, max_sc) if saldo > 0 else 0
            if qty == 0:
                continue
            # Collega a un ordine se la causale lo prevede
            inc = df_causali.loc[df_causali["CodiceCausale"] == causale, "IncideSuOrdine"].values[0]
            num_ord = random.choice(num_ordini) if inc else None

        giacenze[(art, dep)] = giacenze.get((art, dep), 0) + (qty if tipo == "CARICO" else -qty)

        movimenti.append({
            "IDMovimento":    mov_id,
            "Data":           current,
            "CodiceArticolo": art,
            "CodiceDeposito": dep,
            "CodiceCausale":  causale,
            "NumeroOrdine":   num_ord,
            "Quantita":       qty,
            "Note":           "",
        })
        mov_id += 1

    current += timedelta(days=1)

df_movimenti = pd.DataFrame(movimenti)
df_movimenti["Data"] = pd.to_datetime(df_movimenti["Data"])

# Aggiungi colonna TipoMovimento per comodità
df_movimenti = df_movimenti.merge(
    df_causali[["CodiceCausale", "TipoMovimento"]],
    on="CodiceCausale", how="left"
)

# ─────────────────────────────────────────────────────────────
# 7. EXPORT EXCEL
# ─────────────────────────────────────────────────────────────
files = {
    "Depositi.xlsx":           df_depositi,
    "Causali.xlsx":            df_causali,
    "AnagraficaArticoli.xlsx": df_articoli,
    "AnagraficaClienti.xlsx":  df_clienti,
    "OrdiniClienti.xlsx":      df_ordini,
    "MovimentiMagazzino.xlsx": df_movimenti,
}

for filename, df in files.items():
    sheet = filename.replace(".xlsx", "")
    with pd.ExcelWriter(f"{OUTPUT_DIR}/{filename}", engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet)
    print(f"✓ {filename:<30} → {len(df):>5} righe")

print("\nFile salvati in ./dati/")
