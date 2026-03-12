// ═══════════════════════════════════════════════════════════════
//  POWER QUERY (M) – Analisi Magazzino
//  Incolla ogni sezione nell'editor avanzato della query corrispondente
// ═══════════════════════════════════════════════════════════════


// ───────────────────────────────────────────────────────────────
//  QUERY: Fornitori
//  Connessione: File Excel → dati/Fornitori.xlsx
// ───────────────────────────────────────────────────────────────
let
    Origine        = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\Fornitori.xlsx"), true, true),
    Sheet          = Origine{[Item="Fornitori", Kind="Sheet"]}[Data],
    Intestazioni   = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    TipiColonne    = Table.TransformColumnTypes(Intestazioni, {
                        {"ID_Fornitore",    type text},
                        {"Ragione_Sociale", type text},
                        {"Categoria",       type text},
                        {"Lead_Time_gg",    Int64.Type}
                     })
in
    TipiColonne


// ───────────────────────────────────────────────────────────────
//  QUERY: Articoli
//  Connessione: File Excel → dati/Articoli.xlsx
// ───────────────────────────────────────────────────────────────
let
    Origine        = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\Articoli.xlsx"), true, true),
    Sheet          = Origine{[Item="Articoli", Kind="Sheet"]}[Data],
    Intestazioni   = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    TipiColonne    = Table.TransformColumnTypes(Intestazioni, {
                        {"Codice_Articolo",  type text},
                        {"Descrizione",      type text},
                        {"Categoria",        type text},
                        {"ID_Fornitore",     type text},
                        {"Prezzo_Acquisto",  Currency.Type},
                        {"Scorta_Minima",    Int64.Type},
                        {"Unita_Misura",     type text}
                     })
in
    TipiColonne


// ───────────────────────────────────────────────────────────────
//  QUERY: Movimenti
//  Connessione: File Excel → dati/Movimenti.xlsx
//  Trasformazioni: tipo corretto, colonna Segno per saldo
// ───────────────────────────────────────────────────────────────
let
    Origine        = Excel.Workbook(File.Contents("C:\PowerBI_Magazzino\dati\Movimenti.xlsx"), true, true),
    Sheet          = Origine{[Item="Movimenti", Kind="Sheet"]}[Data],
    Intestazioni   = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    TipiColonne    = Table.TransformColumnTypes(Intestazioni, {
                        {"ID_Movimento",    Int64.Type},
                        {"Data",            type date},
                        {"Codice_Articolo", type text},
                        {"Tipo",            type text},
                        {"Quantita",        Int64.Type},
                        {"Documento",       type text},
                        {"Note",            type text}
                     }),
    // +1 per CARICO, -1 per SCARICO → utile nei calcoli
    ColSegno       = Table.AddColumn(TipiColonne, "Segno", each
                        if [Tipo] = "CARICO" then 1 else -1,
                        Int64.Type),
    // Quantità con segno (positiva/negativa)
    ColQtySegno    = Table.AddColumn(ColSegno, "Quantita_Netta", each
                        [Quantita] * [Segno],
                        Int64.Type),
    // Colonne data derivate (per slicer / drill-down)
    ColAnno        = Table.AddColumn(ColQtySegno, "Anno",     each Date.Year([Data]),  Int64.Type),
    ColMese        = Table.AddColumn(ColAnno,     "Mese_Num", each Date.Month([Data]), Int64.Type),
    ColMeseNome    = Table.AddColumn(ColMese,     "Mese",
                        each Date.ToText([Data], "MMMM", "it-IT"), type text),
    ColTrimestre   = Table.AddColumn(ColMeseNome, "Trimestre",
                        each "Q" & Text.From(Date.QuarterOfYear([Data])), type text),
    // Rimuovi colonne tecniche non necessarie nel modello
    ColFinali      = Table.SelectColumns(ColTrimestre, {
                        "ID_Movimento", "Data", "Anno", "Trimestre",
                        "Mese_Num", "Mese", "Codice_Articolo",
                        "Tipo", "Quantita", "Quantita_Netta", "Documento", "Note"
                     })
in
    ColFinali


// ───────────────────────────────────────────────────────────────
//  QUERY: Calendario  (tabella Date autonoma – OBBLIGATORIA in Power BI)
//  Crea una riga per ogni giorno tra MinData e MaxData dei movimenti
// ───────────────────────────────────────────────────────────────
let
    MinData        = List.Min(Movimenti[Data]),
    MaxData        = List.Max(Movimenti[Data]),
    NumGiorni      = Duration.Days(MaxData - MinData) + 1,
    ListaDate      = List.Dates(MinData, NumGiorni, #duration(1,0,0,0)),
    TabellaDate    = Table.FromList(ListaDate, Splitter.SplitByNothing(), {"Data"}),
    TipoData       = Table.TransformColumnTypes(TabellaDate, {{"Data", type date}}),
    ColAnno        = Table.AddColumn(TipoData,    "Anno",       each Date.Year([Data]),            Int64.Type),
    ColTrimestre   = Table.AddColumn(ColAnno,     "Trimestre",  each "Q" & Text.From(Date.QuarterOfYear([Data])), type text),
    ColMeseNum     = Table.AddColumn(ColTrimestre,"Mese_Num",   each Date.Month([Data]),            Int64.Type),
    ColMeseNome    = Table.AddColumn(ColMeseNum,  "Mese",       each Date.ToText([Data], "MMMM", "it-IT"), type text),
    ColSettimana   = Table.AddColumn(ColMeseNome, "Settimana",  each Date.WeekOfYear([Data]),       Int64.Type),
    ColGiornoSett  = Table.AddColumn(ColSettimana,"Giorno_Sett",each Date.ToText([Data], "dddd", "it-IT"), type text),
    ColAnnoMese    = Table.AddColumn(ColGiornoSett,"AnnoMese",  each Date.ToText([Data], "yyyy-MM"), type text),
    ColIsWeekend   = Table.AddColumn(ColAnnoMese, "IsWeekend",
                        each Date.DayOfWeek([Data], Day.Monday) >= 5, type logical)
in
    ColIsWeekend
