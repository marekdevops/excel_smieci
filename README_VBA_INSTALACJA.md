# Instrukcja instalacji makra VBA – Ekstrakcja danych e-KRS do Excel

## Co to robi?

Makro automatycznie wczytuje plik XML pobrany z systemu **e-KRS** (Ministerstwo Finansów)
i wypełnia arkusz **„Tabele 3"** wartościami finansowymi w mln PLN — bez internetu,
bez dodatkowego oprogramowania, w całości na Twoim komputerze.

**Działa z każdym plikiem e-KRS** (format JednostkaInna / JednostkaMala) —
nie wymaga żadnej modyfikacji kodu pod konkretną spółkę.

---

## Wymagania

| Wymaganie | Minimalna wersja |
|-----------|-----------------|
| System operacyjny | **Windows** (7 / 8 / 10 / 11) |
| Microsoft Excel | **2010** lub nowszy |
| Uprawnienia | Możliwość włączenia makr (ustawienia Trust Center) |

> Nie jest wymagana instalacja Pythona, pdftotext ani żadnych dodatkowych bibliotek.
> Makro korzysta z **MSXML2** — składnika wbudowanego w każdy Windows.

---

## Krok 1 — Skąd pobrać plik XML (e-KRS)?

1. Wejdź na stronę: **https://ekrs.ms.gov.pl/web/wyszukiwarka-krs/strona-glowna**
2. Wyszukaj spółkę po nazwie lub numerze KRS
3. Kliknij **„Pobierz sprawozdanie"** → wybierz rok
4. Pobierz plik w formacie **XML** (nie PDF)
5. Zapisz plik na dysku — np. `C:\Sprawozdania\eurocash_2024.xml`

---

## Krok 2 — Przygotuj plik Excel

Upewnij się, że masz plik **`EXCEL - TEMPLATE.xlsx`** i że zawiera arkusz o nazwie
dokładnie **`Tabele 3`** (z uwzględnieniem wielkości liter i spacji).

### Zapisz plik jako .xlsm (wymagane do makr)

1. Otwórz `EXCEL - TEMPLATE.xlsx` w Excelu
2. **Plik → Zapisz jako**
3. W polu „Typ pliku" wybierz: **Skoroszyt programu Excel z obsługą makr (\*.xlsm)**
4. Zapisz jako np. `EXCEL - TEMPLATE.xlsm`

> Od teraz pracuj na pliku `.xlsm`. Plik `.xlsx` nie może przechowywać makr.

---

## Krok 3 — Wstaw moduł VBA

### Otwórz Edytor VBA

Naciśnij skrót klawiszowy: **`Alt + F11`**

Alternatywnie: **Deweloper → Visual Basic**
(jeśli nie masz zakładki „Deweloper" — patrz Krok 3a poniżej)

### Wstaw nowy moduł

W oknie edytora VBA (po lewej widać drzewo projektu):

1. Kliknij prawym przyciskiem myszy na **`VBAProject (EXCEL - TEMPLATE.xlsm)`**
2. Wybierz: **Wstaw → Moduł**

![Wstaw moduł](https://i.imgur.com/placeholder.png)
*(pojawi się nowe okno z białą kartką kodu)*

### Wklej kod

1. Otwórz plik **`FinancialExtractor_eKRS.bas`** w Notatniku (prawym przyciskiem → Otwórz za pomocą → Notatnik)
2. Zaznacz cały tekst: **`Ctrl + A`**
3. Kopiuj: **`Ctrl + C`**
4. Wróć do okna edytora VBA — kliknij w białą kartę modułu
5. Wklej: **`Ctrl + V`**

### Zapisz

**`Ctrl + S`** w edytorze VBA, a następnie zamknij edytor (**`Alt + F4`** lub X).

---

## Krok 3a — Włączenie zakładki „Deweloper" (jeśli jej nie ma)

1. **Plik → Opcje → Dostosowywanie Wstążki**
2. Po prawej stronie zaznacz checkbox **„Deweloper"**
3. Kliknij **OK**

---

## Krok 4 — Włącz obsługę makr

### Przy pierwszym otwarciu pliku .xlsm

Excel pokaże żółty pasek z ostrzeżeniem:

```
OSTRZEŻENIE DOTYCZĄCE ZABEZPIECZEŃ   Makra zostały wyłączone.   [Włącz zawartość]
```

Kliknij **„Włącz zawartość"**.

### Jeśli przycisk nie pojawia się (firmowe GPO)

Skontaktuj się z działem IT — poproś o „zaufanie" do konkretnego pliku lub folderu:

1. **Plik → Opcje → Centrum zaufania → Ustawienia Centrum zaufania**
2. Wybierz: **Zaufane lokalizacje → Dodaj nową lokalizację**
3. Wskaż folder gdzie przechowujesz plik `.xlsm`
4. Kliknij **OK** we wszystkich oknach
5. Zamknij i otwórz ponownie plik Excel

> Alternatywnie: poproś dział IT żeby dodał Twój folder jako zaufaną lokalizację w polityce GPO.

---

## Krok 5 — Uruchom makro

### Metoda A — przez skrót (najszybsza)

1. Naciśnij **`Alt + F8`**
2. Na liście makr zaznacz **`WczytajEKRS`**
3. Kliknij **„Uruchom"**

### Metoda B — przez przycisk (wygodna po skonfigurowaniu)

Możesz przypiąć makro do przycisku na Wstążce lub w arkuszu:

**Deweloper → Wstaw → Przycisk** → narysuj przycisk → przypisz makro `WczytajEKRS`

---

## Krok 6 — Obsługa makra

Po uruchomieniu pojawi się okno dialogowe:

```
┌─────────────────────────────────────────────────────────┐
│ Wybierz plik sprawozdania finansowego e-KRS             │
│                                                         │
│  Szukaj w: C:\Sprawozdania\                             │
│  ┌───────────────────────────────────────┐              │
│  │ eurocash_2024.xml                     │              │
│  │ pekabex_2024.xml                      │              │
│  └───────────────────────────────────────┘              │
│                              [Otwórz]  [Anuluj]         │
└─────────────────────────────────────────────────────────┘
```

1. Wskaż plik XML e-KRS
2. Kliknij **„Otwórz"**
3. Makro wypełni arkusz **„Tabele 3"** automatycznie
4. Na końcu pojawi się raport:

```
Spolka : Eurocash Sieci Partnerskie S.A.
Okres  : 2024 / 2023
Wariant: RZiSKalk
──────────────────────────────────────────────────
UZUPELNIONE : 24 pol
POMINIETE   :  0 pol
```

---

## Jak to działa — szczegóły techniczne

```
Plik XML e-KRS
     │
     ▼
MSXML2.DOMDocument.6.0        ← wbudowany w Windows, zero instalacji
     │
     ├── Naglowek/OkresDo     → rok bieżący
     ├── WprowadzenieDoSpr... → nazwa spółki
     ├── Bilans/Aktywa/*      → pozycje aktywów
     ├── Bilans/Pasywa/*      → pozycje pasywów
     ├── RZiS/RZiSPor/*       → P&L wariant porównawczy
     │   lub RZiS/RZiSKalk/*  → P&L wariant kalkulacyjny
     └── RachPrzeplywow/*     → Cash Flow
          │
          ▼
     Tabele 3 (kolumna E = rok ubiegły, F = bieżący)
     Jednostka: mln PLN (konwersja PLN ÷ 1 000 000)
```

### Schematy e-KRS obsługiwane automatycznie

| Tag XML | Znaczenie |
|---------|-----------|
| `RZiSPor` | Wariant porównawczy (koszty rodzajowe) |
| `RZiSKalk` | Wariant kalkulacyjny (koszt własny sprzedaży) |
| `PrzeplywyPosr` | CF metodą pośrednią |
| `PrzeplywyBezp` | CF metodą bezpośrednią |

Makro **automatycznie wykrywa wariant** — nie wymaga konfiguracji.

---

## Rozwiązywanie problemów

### „Nie znaleziono arkusza Tabele 3"
→ Makro musi być uruchamiane z pliku `.xlsm` zawierającego arkusz o nazwie **dokładnie** `Tabele 3`.
  Sprawdź czy nie masz spacji na początku lub końcu nazwy zakładki.

### „Błąd wczytywania pliku XML"
→ Plik może być uszkodzony lub nie pochodzi z e-KRS.
  Otwórz XML w Notatniku i sprawdź czy zaczyna się od `<?xml version=`.

### „Makra zostały wyłączone" i nie ma przycisku „Włącz"
→ Polityka IT blokuje makra. Poproś dział IT o dodanie folderu jako zaufanej lokalizacji
  (patrz Krok 4 powyżej).

### Pola mają wartość 0 zamiast prawidłowych danych
→ Sprawdź czy plik XML to **JednostkaInna** lub **JednostkaMala** (nie JednostkaKonsolidujaca
  ani inny schemat). Otwórz XML i poszukaj tagu `<JednostkaInna>` lub `<JednostkaMala>`.

### Amortyzacja = 0 (wariant kalkulacyjny)
→ Normalne — w wariancie kalkulacyjnym amortyzacja nie jest osobną pozycją w RZiS.
  Makro pobiera ją z rachunku przepływów (węzeł `A.A_II.A_II_1`). Jeśli jest tam 0,
  wpisz wartość ręcznie na podstawie noty do sprawozdania.

---

## Bezpieczeństwo danych

- Plik XML jest odczytywany **lokalnie** z Twojego dysku
- **Żadne dane nie są wysyłane do internetu**
- MSXML2 to biblioteka systemowa Windows — nie wymaga żadnej komunikacji zewnętrznej
- Plik `.xlsm` można przechowywać na zaszyfrowanym dysku firmowym

---

## Struktura plików

```
EXCEL - TEMPLATE.xlsm          ← główny plik z makrem i arkuszami
FinancialExtractor_eKRS.bas    ← kod źródłowy (do wklejenia do VBA)
README_VBA_INSTALACJA.md       ← ta instrukcja
```

---

## Wersja i kompatybilność

| Excel | Windows | Status |
|-------|---------|--------|
| Excel 2010 | Windows 7+ | ✅ Działa |
| Excel 2013 | Windows 8+ | ✅ Działa |
| Excel 2016 | Windows 10+ | ✅ Działa |
| Excel 2019 | Windows 10+ | ✅ Działa |
| Excel 2021 | Windows 10/11 | ✅ Działa |
| Microsoft 365 | Windows 10/11 | ✅ Działa |
| Excel dla Mac | macOS | ❌ MSXML2 niedostępny |
| Excel Online | przeglądarka | ❌ VBA niedostępny |
