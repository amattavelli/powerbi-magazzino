// ═══════════════════════════════════════════════════════════════
//  POWER QUERY (M) – Analisi Magazzino
//  Aggiorna il percorso base nella prima riga di ogni query.
//  Incolla ogni sezione nell'editor avanzato della query corrispondente.
// ═══════════════════════════════════════════════════════════════

// ── PERCORSO BASE ──────────────────────────────────────────────
// Modifica solo questa variabile in ogni query per adattare il percorso:
//   let BasePath = "C:\PowerBI_Magazzino\dati\" in ...


// ───────────────────────────────────────────────────────────────
//  QUERY: Depositi
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\Depositi.xlsx"), true, true),
    Sheet        = Origine{[Item="Depositi", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"CodiceDeposito", type text},
                       {"NomeDeposito",   type text},
                       {"Citta",          type text},
                       {"Responsabile",   type text}
                   })
in
    Tipi


// ───────────────────────────────────────────────────────────────
//  QUERY: Causali
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\Causali.xlsx"), true, true),
    Sheet        = Origine{[Item="Causali", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"CodiceCausale",     type text},
                       {"DescrizioneCausale",type text},
                       {"TipoMovimento",     type text},
                       {"IncideSuOrdine",    type logical}
                   })
in
    Tipi


// ───────────────────────────────────────────────────────────────
//  QUERY: AnagraficaArticoli
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\AnagraficaArticoli.xlsx"), true, true),
    Sheet        = Origine{[Item="AnagraficaArticoli", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"CodiceArticolo",  type text},
                       {"Descrizione",     type text},
                       {"Categoria",       type text},
                       {"UnitaMisura",     type text},
                       {"PrezzoAcquisto",  Currency.Type},
                       {"PrezzoVendita",   Currency.Type},
                       {"ScortaMinima",    Int64.Type}
                   }),
    // Margine % calcolato in Power Query (colonna statica, non misura DAX)
    ColMargine   = Table.AddColumn(Tipi, "Margine%",
                       each if [PrezzoAcquisto] = 0 then null
                            else ([PrezzoVendita] - [PrezzoAcquisto]) / [PrezzoAcquisto],
                       Percentage.Type)
in
    ColMargine


// ───────────────────────────────────────────────────────────────
//  QUERY: AnagraficaClienti
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\AnagraficaClienti.xlsx"), true, true),
    Sheet        = Origine{[Item="AnagraficaClienti", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"CodiceCliente",  type text},
                       {"RagioneSociale", type text},
                       {"Indirizzo",      type text},
                       {"Citta",          type text},
                       {"Provincia",      type text},
                       {"PartitaIVA",     type text}
                   })
in
    Tipi


// ───────────────────────────────────────────────────────────────
//  QUERY: OrdiniClienti
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\OrdiniClienti.xlsx"), true, true),
    Sheet        = Origine{[Item="OrdiniClienti", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"NumeroOrdine",  type text},
                       {"DataOrdine",    type date},
                       {"CodiceCliente", type text},
                       {"DataConsegna",  type date},
                       {"Stato",         type text},
                       {"NumRighe",      Int64.Type},
                       {"TotaleOrdine",  Currency.Type}
                   }),
    // Colonna: giorni alla consegna (lead time)
    ColLeadTime  = Table.AddColumn(Tipi, "GiorniConsegna",
                       each Duration.Days([DataConsegna] - [DataOrdine]),
                       Int64.Type),
    // Colonna: anno-mese ordine (per raggruppamenti)
    ColAnnoMese  = Table.AddColumn(ColLeadTime, "AnnoMese",
                       each Date.ToText([DataOrdine], "yyyy-MM"), type text)
in
    ColAnnoMese


// ───────────────────────────────────────────────────────────────
//  QUERY: MovimentiMagazzino
// ───────────────────────────────────────────────────────────────
let
    Origine      = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\MovimentiMagazzino.xlsx"), true, true),
    Sheet        = Origine{[Item="MovimentiMagazzino", Kind="Sheet"]}[Data],
    Intestazioni = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    Tipi         = Table.TransformColumnTypes(Intestazioni, {
                       {"IDMovimento",    Int64.Type},
                       {"Data",           type date},
                       {"CodiceArticolo", type text},
                       {"CodiceDeposito", type text},
                       {"CodiceCausale",  type text},
                       {"NumeroOrdine",   type text},
                       {"Quantita",       Int64.Type},
                       {"TipoMovimento",  type text},
                       {"Note",           type text}
                   }),
    // Quantità con segno: +CARICO / -SCARICO
    ColQtyNetta  = Table.AddColumn(Tipi, "QuantitaNetta",
                       each if [TipoMovimento] = "CARICO" then [Quantita] else -[Quantita],
                       Int64.Type),
    // Colonne data derivate
    ColAnno      = Table.AddColumn(ColQtyNetta, "Anno",      each Date.Year([Data]),            Int64.Type),
    ColTrim      = Table.AddColumn(ColAnno,     "Trimestre", each "Q" & Text.From(Date.QuarterOfYear([Data])), type text),
    ColMeseNum   = Table.AddColumn(ColTrim,     "MeseNum",   each Date.Month([Data]),            Int64.Type),
    ColMese      = Table.AddColumn(ColMeseNum,  "Mese",      each Date.ToText([Data], "MMMM", "it-IT"), type text),
    ColAnnoMese  = Table.AddColumn(ColMese,     "AnnoMese",  each Date.ToText([Data], "yyyy-MM"), type text)
in
    ColAnnoMese


// ───────────────────────────────────────────────────────────────
//  QUERY: Calendario  (crea una nuova query vuota e incolla questo)
// ───────────────────────────────────────────────────────────────
let
    MinData      = List.Min(MovimentiMagazzino[Data]),
    MaxData      = List.Max(MovimentiMagazzino[Data]),
    NumGiorni    = Duration.Days(MaxData - MinData) + 1,
    ListaDate    = List.Dates(MinData, NumGiorni, #duration(1,0,0,0)),
    TabellaDate  = Table.FromList(ListaDate, Splitter.SplitByNothing(), {"Data"}),
    TipoData     = Table.TransformColumnTypes(TabellaDate, {{"Data", type date}}),
    ColAnno      = Table.AddColumn(TipoData,    "Anno",       each Date.Year([Data]),            Int64.Type),
    ColTrim      = Table.AddColumn(ColAnno,     "Trimestre",  each "Q" & Text.From(Date.QuarterOfYear([Data])), type text),
    ColMeseNum   = Table.AddColumn(ColTrim,     "MeseNum",    each Date.Month([Data]),            Int64.Type),
    ColMese      = Table.AddColumn(ColMeseNum,  "Mese",       each Date.ToText([Data], "MMMM", "it-IT"), type text),
    ColAnnoMese  = Table.AddColumn(ColMese,     "AnnoMese",   each Date.ToText([Data], "yyyy-MM"), type text),
    ColSettimana = Table.AddColumn(ColAnnoMese, "Settimana",  each Date.WeekOfYear([Data]),        Int64.Type),
    ColGiornoS   = Table.AddColumn(ColSettimana,"GiornoSett", each Date.ToText([Data], "dddd", "it-IT"), type text),
    ColIsWeekend = Table.AddColumn(ColGiornoS,  "IsWeekend",  each Date.DayOfWeek([Data], Day.Monday) >= 5, type logical)
in
    ColIsWeekend
