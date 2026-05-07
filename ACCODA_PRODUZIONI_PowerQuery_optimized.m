// Power Query from: ACCODA PRODUZIONI.xlsx
// Pathname: c:\Users\s.molinari\OneDrive - SIELTE S.p.A\Desktop\Progetti Speciali Centro - Documenti\Produzione\Media Produzione\ACCODA PRODUZIONI.xlsx
// Extracted: 2026-05-04T20:10:15.235Z

section Section1;

// ============================================================
// QUERY BASE: carica i file da SharePoint UNA SOLA VOLTA,
// applica la trasformazione e bufferizza il risultato.
// Sia ESTRAZIONE PRODUZIONI che ESTRAZIONE PRODUZIONI PAREGGI
// leggono da qui invece di rifare tutto due volte.
// ============================================================
shared #"BASE_PRODUZIONI" = let
    Source = SharePoint.Files("https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each Text.Contains([Folder Path], "https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/2026/")),
    #"Filtered Rows1" = Table.SelectRows(#"Filtered Rows", each Text.Contains([Folder Path], MESE)),
    #"File nascosti filtrati1" = Table.SelectRows(#"Filtered Rows1", each [Attributes]?[Hidden]? <> true),
    #"Richiama funzione personalizzata1" = Table.AddColumn(#"File nascosti filtrati1", "Trasforma file", each #"Trasforma file"([Content])),
    #"Rinominate colonne1" = Table.RenameColumns(#"Richiama funzione personalizzata1", {"Name", "Source.Name"}),
    #"Rimosse altre colonne1" = Table.SelectColumns(#"Rinominate colonne1", {"Source.Name", "Trasforma file"}),
    #"Espansa colonna table1" = Table.ExpandTableColumn(#"Rimosse altre colonne1", "Trasforma file", Table.ColumnNames(#"Trasforma file"(#"File di esempio"))),
    #"Rimosse colonne" = Table.RemoveColumns(#"Espansa colonna table1",{"Source.Name"}),
    #"Intestazioni alzate di livello" = Table.PromoteHeaders(#"Rimosse colonne", [PromoteAllScalars=true]),
    #"Rimosse altre colonne" = Table.SelectColumns(#"Intestazioni alzate di livello",{"OL", "CODICE PROGETTO", "WR", "IDENTIFICATIVO IMPIANTO/TGU", "CODICE SEDE", "RAGIONE SOCIALE", "CITTA'", "INDIRIZZO", "REGIONE", "RO", "DATA", "IMPRESA", "SQUADRA/TECNICO", "CENTRO OPERATIVO", "ASSISTENTE/GRUPPO", "NOTE", "CODICE IMPRESA", "CODICE LISTINO", "AREA TERRITORIO", "MESE", "CLIENTE", "NOME OL", "VALORE", "COSTO"}),
    // Table.Buffer forza la valutazione in memoria: le query figlie
    // (ESTRAZIONE PRODUZIONI e ESTRAZIONE PRODUZIONI PAREGGI) leggono
    // dalla cache invece di scaricare e rielaborare i file due volte.
    Buffered = Table.Buffer(#"Rimosse altre colonne")
in
    Buffered;

// Ora legge dalla query base già bufferizzata: solo filtri leggeri
shared #"ESTRAZIONE PRODUZIONI" = let
    Origine = #"BASE_PRODUZIONI",
    #"Filtrate righe2" = Table.SelectRows(Origine, each [NOTE] <> "Pareggi"),
    #"Filtrate righe" = Table.SelectRows(#"Filtrate righe2", each not Text.Contains([OL], "OL") and not Text.Contains([OL], "Limite di funzionamento formule")),
    #"Filtrate righe1" = Table.SelectRows(#"Filtrate righe", each [OL] <> null and [OL] <> ""),
    #"Modificato tipo" = Table.TransformColumnTypes(#"Filtrate righe1",{{"VALORE", type number}, {"COSTO", type number}}),
    #"Aggiunta colonna personalizzata" = Table.AddColumn(#"Modificato tipo", "Tipologia Produzione", each if [IMPRESA] = "Materiali" then "Materiali" else "Produzione PM"),
    #"Rimosse colonne1" = Table.RemoveColumns(#"Aggiunta colonna personalizzata",{"NOTE"})
in
    #"Rimosse colonne1";

shared MESE = let
    Origine = Excel.CurrentWorkbook(){[Name="MESE"]}[Content],
    Column1 = Origine{0}[Column1]
in
    Column1;

shared OL1 = let
    Origine = Excel.Workbook(Web.Contents("https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/Documenti%20condivisi/Produzione/Media%20Produzione/OL.xlsx"), null, true),
    OL_Table = Origine{[Item="OL",Kind="Table"]}[Data],
    #"Modificato tipo" = Table.TransformColumnTypes(OL_Table,{{"OL", type text}, {"Concatena", type text}, {"Descrizione", type text}, {"Codice Committente", Int64.Type}, {"Responsabile", type text}, {"CQI", type text}, {"Data Validità Contratto", type date}, {"Stato Commessa", type text}, {"Data Apertura", type date}, {"Data Chiusura", type date}, {"Note", type text}, {"Pm", type text}, {"Codice Progetto Tim", type text}, {"concatena per edam", type text}, {"data fine provisioning", type date}, {"data fine progetto", type date}, {"Progetto", type text}, {"Concatena Per ERP", type text}, {"Owner Produzione", type text}, {"PM Governance", type text}, {"DM 1", type text}, {"DM 2", type text}, {"DM 3", type text}, {"DM 4", type text}, {"DM 5", type text}, {"DM 6", type text}, {"DM 7", type text}, {"DM 8", type text}}),
    #"Filtrate righe" = Table.SelectRows(#"Modificato tipo", each not Text.Contains([OL], "INDIRETTA")),
    #"Filtrate righe1" = Table.SelectRows(#"Filtrate righe", each ([Stato Commessa] = "Aperta"))
in
    #"Filtrate righe1";

shared Parametro1 = #"File di esempio" meta [IsParameterQuery=true, BinaryIdentifier=#"File di esempio", Type="Binary", IsParameterQueryRequired=true];

// Rimossa la chiamata duplicata a Excel.Workbook (Origine non veniva usata)
shared #"Trasforma file di esempio" = let
    Source = Excel.Workbook(Parametro1, null, true),
    SecondSheet = Source{1}[Data],
    #"Rimosse prime righe" = Table.Skip(SecondSheet,1),
    #"Rimosse altre colonne" = Table.SelectColumns(#"Rimosse prime righe",{"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column25", "Column26", "Column27", "Column28", "Column30", "Column31", "Column39", "Column41"}),
    #"Rimossi errori" = Table.RemoveRowsWithErrors(#"Rimosse altre colonne", {"Column25"})
in
    #"Rimossi errori";

shared #"File di esempio" = let
    Source = SharePoint.Files("https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each Text.Contains([Folder Path], "https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/2026/")),
    #"Filtered Rows1" = Table.SelectRows(#"Filtered Rows", each Text.Contains([Folder Path], MESE)),
    Navigazione1 = #"Filtered Rows1"{0}[Content]
in
    Navigazione1;

// Rimossa la chiamata duplicata a Excel.Workbook (Origine non veniva usata)
[ FunctionQueryBinding = "{""exemplarFormulaName"":""Trasforma file di esempio""}" ]
shared #"Trasforma file" = let
    Origine = (Parametro1 as binary) => let
        Source = Excel.Workbook(Parametro1, null, true),
        SecondSheet = Source{1}[Data],
        #"Rimosse prime righe" = Table.Skip(SecondSheet,1),
        #"Rimosse altre colonne" = Table.SelectColumns(#"Rimosse prime righe",{"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column25", "Column26", "Column27", "Column28", "Column30", "Column31", "Column39", "Column41"}),
        #"Rimossi errori" = Table.RemoveRowsWithErrors(#"Rimosse altre colonne", {"Column25"})
    in
        #"Rimossi errori"
in
    Origine;

// Ora legge dalla query base già bufferizzata: solo filtri leggeri
shared #"ESTRAZIONE PRODUZIONI PAREGGI" = let
    Origine = #"BASE_PRODUZIONI",
    #"Filtrate righe2" = Table.SelectRows(Origine, each Text.Contains([NOTE], "Pareggi")),
    #"Filtrate righe" = Table.SelectRows(#"Filtrate righe2", each not Text.Contains([OL], "OL") and not Text.Contains([OL], "Limite di funzionamento formule")),
    #"Filtrate righe1" = Table.SelectRows(#"Filtrate righe", each [OL] <> null and [OL] <> ""),
    #"Modificato tipo" = Table.TransformColumnTypes(#"Filtrate righe1",{{"VALORE", type number}, {"COSTO", type number}}),
    #"Rimosse colonne1" = Table.RemoveColumns(#"Modificato tipo",{"NOTE"})
in
    #"Rimosse colonne1";

shared #"TABELLA FINALE PAREGGI" = let
    Origine = #"ESTRAZIONE PRODUZIONI PAREGGI",
    #"Raggruppate righe" = Table.Group(Origine, {"AREA TERRITORIO", "REGIONE", "NOME OL", "OL", "IMPRESA", "CODICE IMPRESA", "CLIENTE"}, {{"TOT_COSTO", each List.Sum([COSTO]), type number}, {"TOT_VALORE", each List.Sum([VALORE]), type number}}),
    #"Aggiunta colonna personalizzata" = Table.AddColumn(#"Raggruppate righe", "Mese",
    each
            Date.MonthName(
                Date.FromText(
                    Text.Trim(MESE) & " " & Text.From(Date.Year(DateTime.LocalNow())),
                    "it-IT"
                ),
                "it-IT"
            )),
    #"Convertita in maiuscolo ogni parola" = Table.TransformColumns(#"Aggiunta colonna personalizzata",{{"Mese", Text.Proper, type text}}),
    #"Riordinate colonne" = Table.ReorderColumns(#"Convertita in maiuscolo ogni parola",{"Mese", "AREA TERRITORIO", "REGIONE", "NOME OL", "OL", "IMPRESA", "CODICE IMPRESA", "TOT_COSTO", "TOT_VALORE"}),
    #"Aggiunta colonna personalizzata1" = Table.AddColumn(#"Riordinate colonne", "Tipologia Produzione", each "Castelletto")
in
    #"Aggiunta colonna personalizzata1";

shared #"Nomi OL" = let
    Origine = Table.FromRows(Json.Document(Binary.Decompress(Binary.FromText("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", BinaryEncoding.Base64), Compression.Deflate)), let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [#"Codice Commessa" = _t, #"Descrizione Commessa" = _t, Committente = _t, #"Codice Committente" = _t]),
    #"Modificato tipo" = Table.TransformColumnTypes(Origine,{{"Codice Commessa", type text}, {"Descrizione Commessa", type text}})
in
    #"Modificato tipo";

shared #"TABELLA FINALE" = let
    Origine = #"ESTRAZIONE PRODUZIONI",
    #"Raggruppate righe" = Table.Group(Origine, {"AREA TERRITORIO", "REGIONE", "NOME OL", "OL", "IMPRESA", "CODICE IMPRESA","CLIENTE", "Tipologia Produzione"}, {{"TOT_COSTO", each List.Sum([COSTO]), type nullable number}, {"TOT_VALORE", each List.Sum([VALORE]), type nullable number}}),
    #"Aggiunta colonna personalizzata" = Table.AddColumn(#"Raggruppate righe", "Mese",
    each
            Date.MonthName(
                Date.FromText(
                    Text.Trim(MESE) & " " & Text.From(Date.Year(DateTime.LocalNow())),
                    "it-IT"
                ),
                "it-IT"
            )),
    #"Convertita in maiuscolo ogni parola" = Table.TransformColumns(#"Aggiunta colonna personalizzata",{{"Mese", Text.Proper, type text}}),
    #"Query accodata" = Table.Combine({#"Convertita in maiuscolo ogni parola", #"TABELLA FINALE PAREGGI", LIXI})
in
    #"Query accodata";

shared LIXI = let
    Origine = SharePoint.Files("https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/", [ApiVersion = 15]),
    #"Filtrate righe" = Table.SelectRows(Origine, each Text.Contains([Folder Path], "https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/Lixi-Mari/")),
    #"Filtrate righe1" = Table.SelectRows(#"Filtrate righe", each Text.Contains([Folder Path], MESE)),
    #"Riepilogo Suddivisione Scientia Consulting + Solution Technology + Nepta -- Febbraio 2026 xlsx_https://sielte sharepoint com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/Lixi-Mari/2 Febbraio/Lixi/" = #"Filtrate righe1"{[Name="Riepilogo Suddivisione Scientia Consulting + Solution Technology + Nepta -- Aprile 2026.xlsx",#"Folder Path"="https://sielte.sharepoint.com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/Lixi-Mari/4 Aprile/Lixi/"]}[Content],
    #"Cartella di lavoro di Excel importata1" = Excel.Workbook(#"Riepilogo Suddivisione Scientia Consulting + Solution Technology + Nepta -- Febbraio 2026 xlsx_https://sielte sharepoint com/sites/ProgettiSpecialiCentro/Documenti condivisi/Produzione/Lixi-Mari/2 Febbraio/Lixi/"),
    Foglio1_Sheet = #"Cartella di lavoro di Excel importata1"{[Item="Foglio1",Kind="Sheet"]}[Data],
    #"Intestazioni alzate di livello" = Table.PromoteHeaders(Foglio1_Sheet, [PromoteAllScalars=true]),
    #"Modificato tipo" = Table.TransformColumnTypes(#"Intestazioni alzate di livello",{{"Codice Impresa", Int64.Type}, {"Impresa", type text}, {"Resp. Sielte", type text}, {"Owner Produzione", type text}, {"OL", type text}, {"x", type any}, {"Cognome", type text}, {"Nome", type text}, {"x_1", type any}, {"Costo", type number}, {"Margine", type number}, {"Valore", type number}, {"NO PRODUZIONE", type number}}),
    #"Filtrate righe2" = Table.SelectRows(#"Modificato tipo", each Text.Contains([Owner Produzione], "Tesse")),
    #"Aggiunta colonna personalizzata" = Table.AddColumn(#"Filtrate righe2", "Personalizzato", each [OL]&"-000"),
    #"Rimosse altre colonne" = Table.SelectColumns(#"Aggiunta colonna personalizzata",{"Codice Impresa", "Impresa", "Cognome", "Nome", "Costo", "Valore", "Personalizzato"}),
    #"Aggiunta colonna personalizzata1" = Table.AddColumn(#"Rimosse altre colonne", "AREA TERRITORIO", each "CENTRO"),
    #"Aggiunta colonna personalizzata2" = Table.AddColumn(#"Aggiunta colonna personalizzata1", "REGIONE", each "Lazio"),
    #"Aggiunta colonna personalizzata3" = Table.AddColumn(#"Aggiunta colonna personalizzata2", "Mese", each Date.MonthName(
                Date.FromText(
                    Text.Trim(MESE) & " " & Text.From(Date.Year(DateTime.LocalNow())),
                    "it-IT"
                ),
                "it-IT"
            )),
    #"Convertita in maiuscolo ogni parola" = Table.TransformColumns(#"Aggiunta colonna personalizzata3",{{"Mese", Text.Proper, type text}}),
    #"Rinominate colonne" = Table.RenameColumns(#"Convertita in maiuscolo ogni parola",{{"Personalizzato", "OL"}}),
    #"Merge di query eseguito" = Table.NestedJoin(#"Rinominate colonne", {"OL"}, #"Nomi OL", {"Codice Commessa"}, "Nomi OL", JoinKind.LeftOuter),
    #"Tabella Nomi OL espansa" = Table.ExpandTableColumn(#"Merge di query eseguito", "Nomi OL", {"Descrizione Commessa", "Committente"}, {"NOME OL", "CLIENTE"}),
    #"Aggiunta colonna personalizzata4" = Table.AddColumn(#"Tabella Nomi OL espansa", "Tipologia Produzione", each "Body Rental"),
    #"Raggruppate righe" = Table.Group(#"Aggiunta colonna personalizzata4", {"Mese", "AREA TERRITORIO", "REGIONE", "NOME OL", "OL", "Impresa", "Codice Impresa", "Tipologia Produzione", "CLIENTE"}, {{"TOT_COSTO", each List.Sum([Costo]), type nullable number}, {"TOT_VALORE", each List.Sum([Valore]), type nullable number}}),
    #"Rinominate colonne1" = Table.RenameColumns(#"Raggruppate righe",{{"Impresa", "IMPRESA"}, {"Codice Impresa", "CODICE IMPRESA"}})
in
    #"Rinominate colonne1";
