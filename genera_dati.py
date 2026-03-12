"""
Generatore dati di esempio per Power BI - Analisi Magazzino
Esegui: pip install openpyxl pandas && python genera_dati.py
"""

import random
import pandas as pd
from datetime import date, timedelta

random.seed(42)

# ─────────────────────────────────────────
# 1. FORNITORI
# ─────────────────────────────────────────
fornitori = [
    {"ID_Fornitore": "F001", "Ragione_Sociale": "Alfa Componenti Srl",    "Categoria": "Elettronica",   "Lead_Time_gg": 7},
    {"ID_Fornitore": "F002", "Ragione_Sociale": "Beta Metalli SpA",        "Categoria": "Metalli",       "Lead_Time_gg": 14},
    {"ID_Fornitore": "F003", "Ragione_Sociale": "Gamma Plastiche Srl",     "Categoria": "Plastiche",     "Lead_Time_gg": 10},
    {"ID_Fornitore": "F004", "Ragione_Sociale": "Delta Elettric SpA",      "Categoria": "Elettronica",   "Lead_Time_gg": 5},
    {"ID_Fornitore": "F005", "Ragione_Sociale": "Epsilon Chimici Srl",     "Categoria": "Chimica",       "Lead_Time_gg": 21},
]

df_fornitori = pd.DataFrame(fornitori)

# ─────────────────────────────────────────
# 2. ARTICOLI (anagrafica)
# ─────────────────────────────────────────
categorie = ["Elettronica", "Metalli", "Plastiche", "Chimica", "Meccanica"]
unita_misura = ["PZ", "KG", "MT", "LT", "CF"]

articoli_raw = [
    ("ART001", "Condensatore 100µF",        "Elettronica", "F001", 0.45,  50,  "PZ"),
    ("ART002", "Resistenza 10kΩ",           "Elettronica", "F001", 0.12, 200,  "PZ"),
    ("ART003", "Microcontrollore STM32",    "Elettronica", "F004", 8.50,  30,  "PZ"),
    ("ART004", "Cavo coassiale RG58",       "Elettronica", "F004", 1.20, 100,  "MT"),
    ("ART005", "Lamiera acciaio 2mm",       "Metalli",     "F002", 3.80,  20,  "MT"),
    ("ART006", "Profilo alluminio 40x40",   "Metalli",     "F002", 2.60,  15,  "MT"),
    ("ART007", "Vite M6x20 Inox",          "Metalli",     "F002", 0.08, 500,  "PZ"),
    ("ART008", "Tubo PVC Ø32",             "Plastiche",   "F003", 1.90,  40,  "MT"),
    ("ART009", "Raccordo T Ø25",           "Plastiche",   "F003", 0.65,  80,  "PZ"),
    ("ART010", "Granulo PP naturale",       "Plastiche",   "F003",22.00,  10,  "KG"),
    ("ART011", "Solvente isopropilico",     "Chimica",     "F005", 4.50,  15,  "LT"),
    ("ART012", "Resina epossidica bicomp.", "Chimica",     "F005",18.00,   8,  "KG"),
    ("ART013", "Cuscinetto 6202-2RS",       "Meccanica",   "F002", 1.80,  60,  "PZ"),
    ("ART014", "Cinghia dentata T5-500",    "Meccanica",   "F002", 3.20,  25,  "PZ"),
    ("ART015", "Pneumatico 195/65 R15",    "Meccanica",   "F002",52.00,  10,  "PZ"),
    ("ART016", "LED RGB 5mm",              "Elettronica", "F001", 0.22, 300,  "PZ"),
    ("ART017", "Relè 12V 10A",             "Elettronica", "F004", 1.10,  50,  "PZ"),
    ("ART018", "Tronchetto HDPE Ø110",     "Plastiche",   "F003", 7.40,  12,  "MT"),
    ("ART019", "Acido cloridrico 30%",      "Chimica",     "F005", 9.00,   5,  "LT"),
    ("ART020", "Flangia DN50 PN16",        "Metalli",     "F002", 6.70,  20,  "PZ"),
]

articoli = []
for cod, desc, cat, forn, prezzo, scMin, um in articoli_raw:
    articoli.append({
        "Codice_Articolo": cod,
        "Descrizione":     desc,
        "Categoria":       cat,
        "ID_Fornitore":    forn,
        "Prezzo_Acquisto": prezzo,
        "Scorta_Minima":   scMin,
        "Unita_Misura":    um,
    })

df_articoli = pd.DataFrame(articoli)

# ─────────────────────────────────────────
# 3. MOVIMENTI (2 anni di storico)
# ─────────────────────────────────────────
start_date = date(2024, 1, 1)
end_date   = date(2025, 12, 31)

# Giacenze iniziali (al 1/1/2024)
giacenze_iniziali = {
    "ART001": 350, "ART002": 1200, "ART003": 85,  "ART004": 600,
    "ART005": 120, "ART006": 80,   "ART007": 3000,"ART008": 250,
    "ART009": 400, "ART010": 60,   "ART011": 40,  "ART012": 30,
    "ART013": 180, "ART014": 90,   "ART015": 40,  "ART016": 2000,
    "ART017": 220, "ART018": 55,   "ART019": 25,  "ART020": 110,
}

movimenti = []
mov_id = 1
saldi = dict(giacenze_iniziali)

# Inserimento giacenze iniziali come carico di apertura
for cod, qty in giacenze_iniziali.items():
    movimenti.append({
        "ID_Movimento":   mov_id,
        "Data":           date(2024, 1, 1),
        "Codice_Articolo":cod,
        "Tipo":           "CARICO",
        "Quantita":       qty,
        "Documento":      "APE-2024-001",
        "Note":           "Giacenza iniziale",
    })
    mov_id += 1

# Movimenti casuali per tutto il periodo
current = start_date + timedelta(days=1)
doc_num = 1
while current <= end_date:
    # 2-5 movimenti al giorno
    n_mov = random.randint(2, 5)
    codici_giorno = random.sample([a["Codice_Articolo"] for a in articoli], n_mov)

    for cod in codici_giorno:
        saldo_corrente = saldi.get(cod, 0)
        articolo       = next(a for a in articoli if a["Codice_Articolo"] == cod)
        scorta_min     = articolo["Scorta_Minima"]

        # Logica: probabilità carico alta se sotto soglia
        peso_carico = 0.7 if saldo_corrente < scorta_min * 1.5 else 0.35
        tipo = "CARICO" if random.random() < peso_carico else "SCARICO"

        if tipo == "CARICO":
            qty = random.randint(int(scorta_min * 0.5), int(scorta_min * 3))
            prefisso = "DDT"
        else:
            max_scarico = max(1, int(saldo_corrente * 0.4))
            qty = random.randint(1, max_scarico) if saldo_corrente > 0 else 0
            if qty == 0:
                continue
            prefisso = "ODP"

        saldi[cod] = saldi.get(cod, 0) + (qty if tipo == "CARICO" else -qty)

        movimenti.append({
            "ID_Movimento":    mov_id,
            "Data":            current,
            "Codice_Articolo": cod,
            "Tipo":            tipo,
            "Quantita":        qty,
            "Documento":       f"{prefisso}-{current.year}-{doc_num:05d}",
            "Note":            "",
        })
        mov_id  += 1
        doc_num += 1

    current += timedelta(days=1)

df_movimenti = pd.DataFrame(movimenti)
df_movimenti["Data"] = pd.to_datetime(df_movimenti["Data"])

# ─────────────────────────────────────────
# 4. EXPORT EXCEL
# ─────────────────────────────────────────
output_dir = "dati"

with pd.ExcelWriter(f"{output_dir}/Fornitori.xlsx", engine="openpyxl") as w:
    df_fornitori.to_excel(w, index=False, sheet_name="Fornitori")

with pd.ExcelWriter(f"{output_dir}/Articoli.xlsx", engine="openpyxl") as w:
    df_articoli.to_excel(w, index=False, sheet_name="Articoli")

with pd.ExcelWriter(f"{output_dir}/Movimenti.xlsx", engine="openpyxl") as w:
    df_movimenti.to_excel(w, index=False, sheet_name="Movimenti")

print(f"✓ Fornitori.xlsx   → {len(df_fornitori)} righe")
print(f"✓ Articoli.xlsx    → {len(df_articoli)} righe")
print(f"✓ Movimenti.xlsx   → {len(df_movimenti)} righe")
print("\nFile salvati in ./dati/")
