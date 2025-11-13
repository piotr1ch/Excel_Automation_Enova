# Excel_Automation_Enova

## Cel projektu

Celem projektu **Excel_Automation_Faktury** jest pokazanie praktycznego zastosowania Power Query i VBA w automatyzacji procesów biznesowych.  
Projekt został stworzony jako narzędzie wspierające zarządzanie fakturami w Excelu - z myślą o optymalizacji pracy biurowej, eliminacji ręcznego scalania danych, poprawie jakości raportowania oraz przygotowaniu pliku z nowymi fakturami gotowego do wgrania do systemu Enova.

W ramach projektu zaprezentowano:
- integrację danych z wielu źródeł (pliki Excela z fakturami z różnych placówek),
- przetwarzanie i czyszczenie danych w Power Query,
- wykorzystanie makr VBA do aktualizacji tabel i automatycznego dopisywania rekordów,
- eksport danych do pliku w formacie obsługiwanym przez Enova,
- oraz dokumentację procesu w formie repozytorium GitHub z wizualnym podglądem arkuszy.

---

## Opis projektu

Projekt Excel_Automation_Faktury został stworzony w celu zautomatyzowania procesu zarządzania fakturami w środowisku Excel.

Plik `Faktury.xlsm` umożliwia:
- automatyczny import danych źródłowych z plików Excela pochodzących z różnych placówek,
- scalanie i oczyszczanie danych w Power Query,
- uzupełnianie brakujących pól i łączenie informacji z tabel pomocniczych (kontrahenci, usługi),
- tworzenie pliku eksportowego zgodnego z wymaganiami systemu Enova,
- oraz półautomatyczne dopisywanie nowych faktur za pomocą VBA.

Plik `Podsumowanie_Faktur.xlsm` służy do:
- generowania raportu zbiorczego wszystkich faktur,
- porównywania nowych i już rozliczonych faktur,
- wprowadzania statusu i dat zapłaty.

Projekt pełni rolę narzędzia analityczno-operacyjnego - wspiera przygotowanie danych do systemu finansowo-księgowego oraz zapewnia pełną kontrolę nad procesem rozliczania.

---

## Technologie i narzędzia

- **Microsoft Excel** (Power Query, Tabele, Formatowanie warunkowe)  
- **Power Query (M)** — przetwarzanie, łączenie i transformacja danych  
- **VBA (Visual Basic for Applications)** — automatyzacja procesów (np. dopisywanie nowych faktur, eksport danych)  
- **GitHub + Visual Studio Code** — dokumentacja projektu  

---

## Struktura projektu

```

Excel_Automation_Enova/
│
├── Faktury.xlsm
├── Podsumowanie_Faktur.xlsm
│
├── Faktury/                   # folder z fakturami
├── Pliki_Zrodlowe/            # dane z systemu Enova
│   ├── Tabela kontrahentów
│   └── Tabela usług
│
├── Eksporty/                  # zapisane pliki gotowe do wgrania do Enovy
└── Assets/                    # screeny użyte w dokumentacji

````

---

## Schemat działania – plik **Faktury.xlsm**

### 1️⃣ Przygotowanie szablonu arkusza projektowego
- Użytkownik przekazał wcześniejszy szablon oraz wymagania dotyczące zawartości.
- W celu ułatwienia wprowadzania danych, Power Query pobiera dane z zewnętrznych plików (`Pliki_Zrodlowe`), które zawierają:
  - listę kontrahentów
  - listę usług.
- Dane te są wykorzystywane w walidacjach danych w arkuszu.
- Szablon zawiera dwie główne tabele:
  - `T_Header` — dane podstawowe projektu,
  - `T_Faktury` — dane faktur dla danego projektu.
- Dodano makro automatycznie nadające kolejne numery faktur, wyszukując największy numer w całym folderze z plikami.

### 2️⃣ Import danych źródłowych
- Power Query pobiera dane z wszystkich plików Excela zawierających faktury (każdy zawiera wiele arkuszy projektowych).
- Dane są przekształcane i łączone w procesie ETL (Extract–Transform–Load).

### 3️⃣ Łączenie danych
- Dane ze wszystkich projektów zostają połączone w jedną tabelę `Wszystkie_Faktury`.

### 4️⃣ Scalanie i oczyszczanie danych
- Kolumny są przekształcane i ujednolicane.
- Dodawane są kolumny obliczeniowe, np. połączenie kwoty i waluty:

```m
RenamedColumn1 = Table.RenameColumns(Expanded_T_Header,{{"Paid", "Paid_old"}}),
merged_Paid_Currency = Table.AddColumn(RenamedColumn1, "Paid", each Text.From([Paid_old]) & " " & [Waluta]),
RemovedPaid = Table.RemoveColumns(merged_Paid_Currency,{"Waluta", "Paid_old"})
````

### 5️⃣ Przygotowanie tabeli eksportowej (`Faktury_Eksport`)

* Arkusz `Faktury_Eksport_Podgląd` prezentuje gotowe dane w formacie wymaganym przez system Enova.
* Makro eksportujące zapisuje dane w folderze `Eksporty/`, generując pliki o nazwach zawierających datę i numer eksportu (np. `Export_2025-11-03_1.xlsx`).

### 6️⃣ Import do Enovy

* Na tym etapie użytkownik wgrywa przygotowany plik eksportowy do systemu Enova.

---

## Schemat działania – plik Podsumowanie_Faktur.xlsm

### 1️⃣ Pobranie danych z tabeli `T_Podsumowanie`

* Zawiera dane o fakturach, daty zapłacenia oraz informację, kto wprowadził wpis.

### 2️⃣ Generowanie nowej tabeli faktur (`T_New_Invoices`)

* Power Query pobiera wszystkie faktury z plików projektowych i łączy dane:

  * nagłówki projektów do `T_Header`,
  * dane faktur do `T_Faktury`,
  * a następnie scala wszystko w `Wszystkie_Faktury`.
* Na tej podstawie tworzona jest tabela `Faktury_Raport`, zawierająca faktury z już zaktualizowanym statusem „Sent”.
* Następnie Power Query porównuje dane z tabel `Faktury_Raport` i `T_Podsumowanie`,
  wybierając tylko nowe rekordy do dopisania — trafiają one do tabeli `T_New_Invoices`.

### 3️⃣ Dopisanie faktur do tabeli podsumowania

* Makro VBA `AppendNewInvoices` automatycznie przenosi dane z `T_New_Invoices`
  do tabeli zbiorczej `T_Podsumowanie`.

---

## Podgląd arkuszy

| Tabela                                | Podgląd                            |
| :------------------------------------ | :--------------------------------- |
| Kontrahenci (`Clients_T`)             | ![Clients](Assets/Clients_T.png)   |
| Usługi (`Services_T`)                 | ![Services](Assets/Services_T.png) |
| Projekt (arkusz z fakturami projektu) | ![Project](Assets/Project_A.png)   |
| Eksport do Enovy (`Export_T`)         | ![Export](Assets/Export_T.png)     |
| Podsumowanie (`Summary_T`)            | ![Summary](Assets/Summary_T.png)   |

---

## Kod VBA — dopisywanie nowych faktur

Makro dodaje dane z tabeli `T_New_Invoices` na koniec tabeli `T_Podsumowanie`.

```vba
Sub AppendNewInvoices_Fix()
    Dim wsIN As Worksheet
    Dim wsOUT As Worksheet
    Dim tblSource As ListObject
    Dim tblDest As ListObject
    Dim copyRng As Range
    Dim i As Long, j As Long
    Dim newRow As ListRow
    Dim numColsToCopy As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error GoTo ErrHandler
      
    ' Odśwież dane źródłowe tabeli T_New_Invoices
    Set wsIN = ThisWorkbook.Sheets("T_New_Invoices")
    wsIN.ListObjects("T_New_Invoices").QueryTable.Refresh BackgroundQuery:=False
    
    ' ustaw arkusze i tabele
    Set wsOUT = ThisWorkbook.Sheets("Faktury_Podsumowanie")
    Set tblSource = wsIN.ListObjects("T_New_Invoices")
    Set tblDest = wsOUT.ListObjects("T_Podsumowanie")
    
    ' zakres danych źródłowych
    If tblSource.DataBodyRange Is Nothing Then GoTo MissingData
    Set copyRng = tblSource.DataBodyRange
    numColsToCopy = 9  ' <-- kopiujemy tylko pierwsze 9 kolumn
    
    ' kopiowanie wierszy
    For i = 1 To copyRng.Rows.Count
        Set newRow = tblDest.ListRows.Add
        For j = 1 To numColsToCopy
            newRow.Range(1, j).Value = copyRng.Cells(i, j).Value
        Next j
    Next i
    
    ' odśwież inne dane, jeżeli trzeba
    ActiveWorkbook.RefreshAll

    MsgBox copyRng.Rows.Count & " wierszy dodanych do T_Podsumowanie.", vbInformation

CleanExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

MissingData:
    MsgBox "Brak nowych faktur.", vbExclamation
    Resume CleanExit

ErrHandler:
    MsgBox "Błąd: " & Err.number & " - " & Err.Description, vbCritical
    Resume CleanExit
End Sub
```




________________________________________

## Kwerendy Power Query (język M)

Projekt wykorzystuje Power Query (M) do pobierania, łączenia, czyszczenia i porównywania danych między plikami Excela.
Poniżej przedstawiono kluczowe kwerendy użyte w obu plikach projektu.
________________________________________
### 1️⃣ Wszystkie_Faktury
Scalanie danych z tabel T_Header i T_Faktury w jeden zestaw z pełnymi informacjami o projekcie i fakturze.
```m
let
    Source = 
        Table.NestedJoin(
            T_Faktury, {"SheetName"}, 
            #"T_Header", {"SheetName"}, 
            "T_Header", 
            JoinKind.LeftOuter
        ),

    Expanded_T_Header = 
        Table.ExpandTableColumn(
            Source, 
            "T_Header", 
            {
                "Tytułem", 
                "Nr zlecenia", 
                "Nr projektu", 
                "Nr zamówienia", 
                "Główny Nr zam.", 
                "Kontrahent", 
                "nr kontrahenta", 
                "Waluta"
            }, 
            {
                "Project", 
                "Order No.", 
                "Project No. ", 
                "Purchase Order No.", 
                "Main Order No.", 
                "Client", 
                "Client Nr.", 
                "Waluta"
            }
        ),

    Reordered_Columns = 
        Table.ReorderColumns(
            Expanded_T_Header,
            {
                "Status", "Month_Year", "Order No.", "Purchase Order No.", 
                "Nr. Invoice", "Project", "Project No. ", "Main Order No.", 
                "Client", "Client Nr.", "Paid", "Waluta", 
                "Service Name", "Service Nr", "Amount", "Description", 
                "Date", "Delivery date", "SheetName"
            }
        ),

    Index = 
        Table.AddIndexColumn(
            Reordered_Columns, 
            "Index", 
            1, 
            1, 
            Int64.Type
        ),

    #"Reordered Columns" = 
        Table.ReorderColumns(
            Index,
            {
                "Status", "Month_Year", "Order No.", "Purchase Order No.", 
                "Nr. Invoice", "Project", "Project No. ", "Main Order No.", 
                "Client", "Client Nr.", "Paid", "Waluta", 
                "Service Name", "Service Nr", "Amount", "Description", 
                "Date", "Delivery date", "SheetName", "Index"
            }
        ),

    #"Removed Columns" = 
        Table.RemoveColumns(
            #"Reordered Columns",
            {"SheetName"}
        )
in
    #"Removed Columns"

```
________________________________________

### 2️⃣ Faktury_Import
Przygotowanie danych do eksportu do systemu Enova — łączenie danych nagłówków i faktur, filtrowanie tylko nieprzesłanych pozycji, tworzenie formatu zgodnego z Enova.

```m
let
    Source = 
        Table.NestedJoin(
            T_Faktury, {"SheetName"}, 
            #"T_Header", {"SheetName"}, 
            "T_Header", 
            JoinKind.LeftOuter
        ),

    #"Expanded T_Header" = 
        Table.ExpandTableColumn(
            Source, 
            "T_Header", 
            {
                "Tytułem", 
                "Nr zlecenia", 
                "Nr projektu", 
                "Nr zamówienia", 
                "Główny Nr zam.", 
                "Kontrahent", 
                "nr kontrahenta", 
                "Waluta"
            }, 
            {
                "Features.Tytułem", 
                "Features.NrZlecenia", 
                "Features.NrProjektu", 
                "Features.NrZamowienia", 
                "Główny Nr zam.", 
                "Kontrahent", 
                "Kontrahent:Kod", 
                "Waluta"
            }
        ),

    #"Rounded Off" = 
        Table.TransformColumns(
            #"Expanded T_Header",
            {{"Paid", each Number.Round(_, 2), type number}}
        ),

    #"Filtered Rows" = 
        Table.SelectRows(
            #"Rounded Off",
            each [Status] = "Not Sent" or [Status] = null
        ),

    merged_Paid_Currency = 
        Table.AddColumn(
            #"Filtered Rows", 
            "merged_Paid_Currency", 
            each Text.From([Paid]) & " " & [Waluta]
        ),

    #"Sorted Rows" = 
        Table.Sort(
            merged_Paid_Currency,
            {{"Nr. Invoice", Order.Ascending}}
        ),

    #"Removed Columns" = 
        Table.RemoveColumns(
            #"Sorted Rows",
            {"Główny Nr zam.", "Kontrahent", "Service Name", "Nr. Invoice", "Status", "Waluta", "Paid"}
        ),

    #"Added Custom" = 
        Table.AddColumn(
            #"Removed Columns",
            "Definicja:Symbol",
            each "FV"
        ),

    #"Renamed Columns" = 
        Table.RenameColumns(
            #"Added Custom",
            {
                {"Month_Year", "Features.MiesiącWykonaniaUsługi"},
                {"Date", "Data"},
                {"Delivery date", "Dostawa.Termin"},
                {"Description", "Opis"},
                {"Service Nr", "Pozycje:Towar:Kod"},
                {"Amount", "Pozycje:Ilosc"},
                {"merged_Paid_Currency", "Pozycje:Cena"}
            }
        ),

    #"Added Custom1" = 
        Table.AddColumn(
            #"Renamed Columns", 
            "Faktura_ID", 
            each 
                if [Features.MiesiącWykonaniaUsługi] <> null then
                    Text.Combine(
                        {
                            [Features.NrZamowienia],
                            [Features.NrZlecenia],
                            [Features.MiesiącWykonaniaUsługi]
                        }, 
                        "_"
                    )
                else null
        ),

    #"Filled Down" = 
        Table.FillDown(#"Added Custom1", {"Faktura_ID"}),

    #"Filtered Rows1" = 
        Table.SelectRows(
            #"Filled Down", 
            each ([Faktura_ID] <> null)
        ),

    #"Added Custom2" = 
        Table.AddColumn(
            #"Filtered Rows1",
            "isHeader",
            each if [Features.MiesiącWykonaniaUsługi] <> null then true else false
        ),

    KolumnyDoZmiany = {
        "Definicja:Symbol",
        "Data",
        "Dostawa.Termin",
        "Opis",
        "Kontrahent:Kod",
        "Features.NrProjektu",
        "Features.NrZamowienia",
        "Features.NrZlecenia",
        "Features.MiesiącWykonaniaUsługi",
        "Features.Tytułem"
    },

    // Tworzymy nową tabelę z nadpisanymi kolumnami
    ZmienioneWiersze = 
        List.Accumulate(
            KolumnyDoZmiany,
            #"Added Custom2",
            (state, col) => 
                Table.AddColumn(
                    state,
                    col & "_tmp",     // tymczasowa kolumna
                    each if [isHeader] = false then null else Record.Field(_, col),
                    type nullable any
                )
        ),

    // Usuwamy stare kolumny i zmieniamy nazwy nowych na oryginalne
    UsunStare = 
        Table.RemoveColumns(ZmienioneWiersze, KolumnyDoZmiany),

    ZmienNazwy = 
        List.Accumulate(
            KolumnyDoZmiany,
            UsunStare,
            (state, col) => 
                Table.RenameColumns(
                    state, 
                    {{col & "_tmp", col}}
                )
        ),

    #"Reordered Columns" = 
        Table.ReorderColumns(
            ZmienNazwy,
            {
                "Definicja:Symbol",
                "Data",
                "Dostawa.Termin",
                "Opis",
                "Kontrahent:Kod",
                "Features.NrProjektu",
                "Features.NrZamowienia",
                "Features.NrZlecenia",
                "Features.MiesiącWykonaniaUsługi",
                "Features.Tytułem",
                "Pozycje:Towar:Kod",
                "Pozycje:Ilosc",
                "Pozycje:Cena"
            }
        ),

    #"Removed Columns1" = 
        Table.RemoveColumns(
            #"Reordered Columns",
            {"SheetName", "isHeader", "Faktura_ID"}
        ),

    #"Changed Type" = 
        Table.TransformColumnTypes(
            #"Removed Columns1",
            {
                {"Data", type date}, 
                {"Dostawa.Termin", type date}
            }
        ),

    #"Replaced Value" = 
        Table.ReplaceValue(
            #"Changed Type",
            ".",
            ",",
            Replacer.ReplaceText,
            {"Pozycje:Cena"}
        )
in
    #"Replaced Value"

```
________________________________________

### 3️⃣ Faktury_Raport
Tworzy raport wszystkich faktur, które zostały już wysłane do systemu Enova.
```m
let
    Source = Wszystkie_Faktury,

    #"Filled Down" = 
        Table.FillDown(
            Source,
            {"Status", "Miesiąc_Rok", "Nr Faktury"}
        ),

    #"Filtered Rows" = 
        Table.SelectRows(
            #"Filled Down",
            each ([Status] = "Sent")
        ),

    #"Removed Columns" = 
        Table.RemoveColumns(
            #"Filtered Rows",
            {
                "Status",
                "Miesiąc_Rok",
                "Główny Nr zam.",
                "nr kontrahenta",
                "Ilość",
                "Data usługi"
            }
        ),

    #"Reordered Columns" = 
        Table.ReorderColumns(
            #"Removed Columns",
            {
                "Data wystawienia",
                "Kontrahent",
                "Projekt",
                "Nr projektu",
                "Nr zlecenia",
                "Nr zamówienia",
                "Nr Faktury",
                "Waluta",
                "Kwota"
            }
        )
in
    #"Reordered Columns"

```
________________________________________

### 4️⃣ T_New_Invoices
Porównuje dane z raportu Enova z tabelą T_Podsumowanie i wybiera tylko nowe rekordy do dopisania.
```m
let
    Source = 
        Table.NestedJoin(
            Faktury_Raport, 
            {"Nr Faktury"}, 
            T_Podsumowanie, 
            {"Nr Faktury"}, 
            "T_Podsumowanie", 
            JoinKind.LeftAnti
        ),

    RemovedColumns = 
        Table.RemoveColumns(
            Source,
            {"T_Podsumowanie"}
        ),

    #"Sorted Rows" = 
        Table.Sort(
            RemovedColumns,
            {{"Nr Faktury", Order.Ascending}}
        )
in
    #"Sorted Rows"

```
________________________________________
### Wskazówki
- Wszystkie kwerendy zostały powiązane logicznie w proces:
Import → Przetwarzanie → Raport → Porównanie → Dopisanie do tabeli.
- Kwerendy pomocnicze (T_Header, T_Faktury, T_Podsumowanie) nie zostały tu uwzględnione, ponieważ pełnią funkcję źródeł danych bez dodatkowych transformacji.
________________________________________
## Podsumowanie
Projekt znacząco usprawnia proces zarządzania fakturami w Excelu, eliminując większość ręcznych czynności związanych z kopiowaniem i uzupełnianiem danych.
Dzięki automatycznemu pobieraniu, przetwarzaniu i scalaniu danych z wielu arkuszy oraz skryptowi VBA do aktualizacji zestawień, użytkownik oszczędza kilkadziesiąt minut pracy przy każdej serii faktur.
Rozwiązanie pozwala wprowadzać nowe dane jednym kliknięciem, zachowując pełną kontrolę i przejrzystość raportów.

