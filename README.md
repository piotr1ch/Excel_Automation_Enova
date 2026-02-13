# Invoice_Automation_and_Monitoring
Excel (VBA) | Power Query | Power BI | DAX

![Page1](Assets/Page1.png)

## Cel projektu

Projekt przedstawia kompletny proces przetwarzania danych finansowych –
od generowania i konsolidacji plików fakturowych, przez transformację danych (ETL), aż po dashboard KPI w Power BI umożliwiający bieżące monitorowanie należności.

Rozwiązanie zostało przetestowane na danych syntetycznych (6 projektów, 45 faktur – rok 2025) oraz zweryfikowane na rzeczywistych danych operacyjnych.

Projekt został stworzony jako narzędzie wspierające zarządzanie fakturami w Excelu - z myślą o optymalizacji pracy biurowej, eliminacji ręcznego scalania danych, poprawie jakości raportowania.

W ramach projektu zaprezentowano:
- integrację danych z wielu źródeł (pliki Excela z fakturami z różnych placówek),
- przetwarzanie i czyszczenie danych w Power Query,
- wykorzystanie makr VBA do aktualizacji tabel i automatycznego dopisywania rekordów,
- eksport danych do pliku w formacie obsługiwanym przez Enova,
- oraz dokumentację procesu w formie repozytorium GitHub z wizualnym podglądem arkuszy.

## Wpływ biznesowy

- Redukcja czasu raportowania z kilku godzin tygodniowo do kilku minut

- Eliminacja błędów wynikających z ręcznego przepisywania danych

- Szybsza identyfikacja przeterminowanych należności

- Centralizacja danych z wielu źródeł w jednym modelu raportowym



## Architektura Pipeline 

```mermaid
graph TD
    %% Operational Layer
    subgraph Operational_Layer [Operational Layer - Staff]
        direction TB
        spacer1[ ] --- I1[Invoices1.xlsm]
        spacer1 --- I2[Invoices2.xlsm]
        
        I1 --> VBA1[VBA Macro]
        I2 --> VBA2[VBA Macro]
        
        VBA1 --> EXP1([YYYYMMDD_Export.xls])
        VBA2 --> EXP2([YYYYMMDD_Export.xls])
        
        style spacer1 fill:none,stroke:none
    end

    %% Accounting
    subgraph Accounting_Layer [Accounting]
        ENOVA[(Enova System)]
    end
    
    EXP1 & EXP2 --> ENOVA

    %% Management Layer
    subgraph Management_Layer [Management Layer - Supervisor]
        direction TB
        spacer2[ ] --- PQ{Power Query ETL}
        PQ --> POD[Podsumowanie_Faktur.xlsm]
        POD --- STATUS[Payment Status / Updates]
        
        style spacer2 fill:none,stroke:none
    end

    %% Przepływ danych między warstwami
    I1 & I2 -.-> PQ

    %% Reporting Layer
    subgraph Reporting_Layer [Reporting Layer]
        PBI[Project_Invoices_Monitoring.pbix]
    end

    POD -->|Data Source| PBI

    %% Stylizacja (Zgodna z Twoim schematem)
    classDef excel fill:#217346,color:#fff,stroke:#1e5a35,stroke-width:2px;
    classDef pbi fill:#f2c811,color:#000,stroke:#d3a011,stroke-width:2px;
    classDef process fill:#ffffff,color:#000,stroke:#333,stroke-width:1px;
    classDef export fill:#ff99ff,color:#000,stroke:#333,stroke-width:1px;
    classDef database fill:#333,color:#fff,stroke:#fff;

    class I1,I2,POD excel;
    class PBI pbi;
    class VBA1,VBA2,PQ,STATUS process;
    class EXP1,EXP2 export;
    class ENOVA database;
```   


## Architektura rozwiązania (End-to-End Data Pipeline)

Projekt obejmuje trzy warstwy:

### Warstwa operacyjna – Excel / VBA

- Generowanie plików fakturowych (Invoices1, Invoices2)

- Standaryzacja struktury danych

- Automatyzacja powtarzalnych czynności

- Przygotowanie danych pod dalszą konsolidację

- Przygotowanie plików wsadowych do systemu Enova

W repozytorium znajdują się pliki z danymi syntetycznymi.

### Warstwa przetwarzania danych – Power Query (ETL)

- Konsolidacja wielu plików źródłowych do jednej tabeli (podsumowanie_faktur)

- Transformacje i czyszczenie danych

- Dodanie kolumny Termin płatności w warstwie ETL

- Wykorzystanie relacyjnych operacji łączenia danych (m.in. Left Join, LeftAnti)

- Eliminacja duplikatów i kontrola poprawności rekordów

Power Query pełni rolę warstwy przygotowawczej przed analizą.

### Warstwa analityczna – Power BI

Plik:
powerbi/Project_Invoices_Monitoring.pbix

Model danych:

- Tabela faktów: Invoices_fact

- Tabela kalendarza: data_dim

- Relacje typu many-to-one

Kluczowe miary DAX:

- Total Invoice Amount

- Total Amount Paid

- Total Outstanding Amount

- Paid Amount %

- Invoices Count

- Outstanding Invoices Count


## Struktura repozytorium

```
Invoice_Automation_and_Monitoring/
│
├── data
│   ├── Invoices1.xlsm
│   ├── Invoices2.xlsm
│   └── Podsumowanie_Faktur.xlsm
│
├── powerbi
│   └── Project_Invoices_Monitoring.pbix
│
├── Pliki_Zrodlowe/            # dane z systemu Enova, pominięte w repozytorium
│   ├── Tabela kontrahentów
│   └── Tabela usług
│
├── Eksporty/                  # zapisane pliki gotowe do wgrania do Enovy, pominięte w repozytorium
└── Assets/                    # screeny użyte w dokumentacji

````


## Kwerendy Power Query (język M)

Projekt wykorzystuje Power Query (M) do pobierania, łączenia, czyszczenia i porównywania danych między plikami Excela.
Poniżej przedstawiono przykładową kwerendę użytą w projekcie.


### T_New_Invoices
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

## Wskazówki
- Wszystkie kwerendy zostały powiązane logicznie w proces:
Import → Przetwarzanie → Raport → Porównanie → Dopisanie do tabeli.
- Kwerendy pomocnicze (T_Header, T_Faktury, T_Podsumowanie) nie zostały tu uwzględnione, ponieważ pełnią funkcję źródeł danych bez dodatkowych transformacji.
- Dane w repozytorium są syntetyczne.
- W przypadku otwierania pliku Power BI może być wymagane ponowne wskazanie lokalnej ścieżki do folderu data/.


## Technologie i narzędzia

- Microsoft Excel 
- Power Query (M) 
- VBA
- Power BI
- Modelowanie danych
- ETL
- GitHub + Visual Studio Code

## Podsumowanie

Projekt pokazuje połączenie automatyzacji procesów (VBA), przetwarzania danych (Power Query) oraz analityki biznesowej (Power BI + DAX) w jednym spójnym rozwiązaniu typu End-to-End Data Solution.

Projekt znacząco usprawnia proces zarządzania fakturami w Excelu, eliminując większość ręcznych czynności związanych z kopiowaniem i uzupełnianiem danych.
Dzięki automatycznemu pobieraniu, przetwarzaniu i scalaniu danych z wielu arkuszy oraz skryptowi VBA do aktualizacji zestawień, użytkownik oszczędza kilkadziesiąt minut pracy przy każdej serii faktur.
Rozwiązanie pozwala wprowadzać nowe dane jednym kliknięciem, zachowując pełną kontrolę i przejrzystość raportów.