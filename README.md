# Financial Report Extractor

Automatyczna ekstrakcja danych finansowych z polskich sprawozdań finansowych i wypełnianie szablonu Excel.

## Obsługiwane formaty

| Format | Źródło | Jednostka | Pokrycie |
|--------|--------|-----------|---------|
| **XML** (e-KRS / MF) | System KRS Ministerstwa Sprawiedliwości | PLN | ~100% spółek w KRS |
| **PDF** (tekstowy) | Dowolny PDF ze sprawozdaniem MSSF/IFRS | tys. PLN | ~60-70% spółek IFRS |
| **XHTML** (pdf2htmlEX) | Konwerter pdf2htmlEX | tys. PLN | pliki z konkretnego narzędzia |

---

## Wariant 1 – Skrypt Python (`extract_to_excel.py`)

Dla użytkowników z Pythonem, działa na Windows / Linux / macOS.

### Wymagania

```bash
pip install openpyxl
# + pdftotext (tylko dla PDF):
# Ubuntu/Debian: sudo apt install poppler-utils
# Windows: https://github.com/oschwartz10612/poppler-windows/releases
```

### Użycie

```bash
# XML z e-KRS
python extract_to_excel.py "Out Jednostka Inna.xml"

# PDF ze sprawozdaniem
python extract_to_excel.py "Sprawozdanie_2024.pdf"

# XHTML z pdf2htmlEX
python extract_to_excel.py "Sprawozdanie_2024.xhtml"

# Z własną nazwą pliku wyjściowego
python extract_to_excel.py "raport.xml" "wynik.xlsx"
```

Skrypt szuka pliku `EXCEL - TEMPLATE.xlsx` w tym samym katalogu.

### Wynik

```
======================================================================
  Financial Report Extractor
======================================================================
  Źródło : Out Jednostka Inna.xml
  Szablon: EXCEL - TEMPLATE.xlsx
  Wynik  : Out Jednostka Inna_filled.xlsx

[1/3] Wczytywanie XML (e-KRS)...
      Spółka : Eurocash Sieci Partnerskie S.A.
      Okres  : 2024 (rok bieżący) / 2023 (rok ubiegły)
      Wariant: kalkulacyjny (RZiSKalk)

✅ UZUPEŁNIONE (54 pól)
⚠️  POMINIĘTE   (0 pól)
```

---

## Wariant 2 – Makro VBA (`FinancialExtractor_eKRS.bas`)

Dla użytkowników **tylko z Excelem na Windows** — bez Pythona, bez dodatkowych instalacji.
Obsługuje wyłącznie format **XML z e-KRS**.

### Szybka instalacja

1. Otwórz `EXCEL - TEMPLATE.xlsx`, zapisz jako **`.xlsm`**
2. **`Alt+F11`** → kliknij prawym na projekt → **Wstaw → Moduł**
3. Wklej zawartość pliku `FinancialExtractor_eKRS.bas`
4. Zapisz i zamknij edytor VBA
5. **`Alt+F8` → `WczytajEKRS` → Uruchom**

Szczegółowa instrukcja z rozwiązywaniem problemów: [`README_VBA_INSTALACJA.md`](README_VBA_INSTALACJA.md)

### Bezpieczeństwo danych

- Plik XML wczytywany **lokalnie** z dysku
- **Żadne dane nie opuszczają komputera**
- Używa `MSXML2` — biblioteki systemowej wbudowanej w Windows

---

## Szablon Excel (`EXCEL - TEMPLATE.xlsx`)

Arkusz **„Tabele 3"** — struktura kolumn:

| Kolumna | Zawartość |
|---------|-----------|
| E | Rok ubiegły (n-1) |
| F | Rok bieżący (n) |

Wypełniane wiersze (wartości w **mln PLN**):

| Wiersz | Pozycja |
|--------|---------|
| 7 | Przychody ze sprzedaży |
| 9 | COGS / Koszty działalności operacyjnej |
| 10 | EBITDA *(obliczone)* |
| 12 | Amortyzacja |
| 13 | EBIT |
| 15 | Zysk/strata brutto (EBT) |
| 17 | Zysk/strata netto |
| 20 | Aktywa trwałe |
| 21 | w tym WNiP |
| 22 | w tym rzeczowe aktywa trwałe |
| 23 | w tym LT inwestycje finansowe |
| 24 | Aktywa obrotowe |
| 25 | w tym zapasy |
| 26 | w tym należności handlowe |
| 27 | w tym środki pieniężne |
| 29 | AKTYWA RAZEM |
| 32 | Kapitał własny |
| 33 | Zobowiązania długoterminowe |
| 34 | w tym rezerwa – odroczony podatek doch. |
| 35 | w tym zobowiązania finansowe LT |
| 36 | Zobowiązania krótkoterminowe |
| 37 | w tym zobowiązania finansowe ST |
| 38 | w tym zobowiązania handlowe |
| 40 | Dług netto *(obliczony)* |
| 42 | OCF |
| 43 | CFI |
| 44 | CFF |

---

## Jak pobrać plik XML z e-KRS

1. Wejdź na: **https://ekrs.ms.gov.pl/web/wyszukiwarka-krs/strona-glowna**
2. Wyszukaj spółkę po nazwie lub numerze KRS
3. Pobierz sprawozdanie w formacie **XML** (nie PDF)

---

## Ograniczenia

| Scenariusz | Status |
|-----------|--------|
| MSSF/IFRS, wariant kalkulacyjny | ✅ Działa |
| MSSF/IFRS, wariant porównawczy | ✅ Działa |
| UoR (polskie standardy rachunkowości) | ⚠️ Częściowe — inne nazwy pozycji |
| PDF skanowany (obraz) | ❌ pdftotext nie wyciągnie tekstu |
| Spółka z raportem w EUR/USD | ⚠️ Skala będzie błędna |

---

## Pliki w repozytorium

```
├── extract_to_excel.py          # Skrypt Python (XML + PDF + XHTML)
├── FinancialExtractor_eKRS.bas  # Moduł VBA (XML e-KRS, tylko Excel/Windows)
├── EXCEL - TEMPLATE.xlsx        # Szablon do wypełnienia
├── README.md                    # Ta dokumentacja
└── README_VBA_INSTALACJA.md     # Szczegółowa instrukcja instalacji VBA
```
