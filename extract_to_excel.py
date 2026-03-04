#!/usr/bin/env python3
"""
Financial Report Extractor
==========================
Ekstrahuje dane finansowe z polskich sprawozdań finansowych i wypełnia
arkusz "Tabele 3" w szablonie Excel.

Obsługiwane formaty:
  • XHTML (pdf2htmlEX)  – dane w tys. PLN
  • XML (e-KRS / MF)    – dane w PLN (JednostkaInna, JednostkaMala)

Użycie:
    python extract_to_excel.py <raport.xhtml|raport.xml> [output.xlsx]

Jeśli output.xlsx nie podany, tworzy <nazwa_raportu>_filled.xlsx.
Plik szablonu: "EXCEL - TEMPLATE.xlsx" (musi być w tym samym katalogu).
"""

import sys
import re
import shutil
from html.parser import HTMLParser
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("ERROR: Brak modułu openpyxl. Zainstaluj: pip install openpyxl")
    sys.exit(1)


# ══════════════════════════════════════════════════════════════════════════════
# KROK 1: EKSTRAKCJA I REKONSTRUKCJA TEKSTU
# ══════════════════════════════════════════════════════════════════════════════

_POLISH_LOWER = re.compile(r'[a-ząćęłńóśźż]')


class _XHTMLExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.frags = []
        self._in_body = False

    def handle_starttag(self, tag, attrs):
        if tag == 'body':
            self._in_body = True

    def handle_data(self, data):
        if self._in_body:
            d = data.strip()
            if d:
                self.frags.append(d)


def _extract_raw_fragments(path: str) -> list:
    with open(path, 'r', encoding='utf-8') as f:
        html = f.read()
    ex = _XHTMLExtractor()
    ex.feed(html)
    return ex.frags


def _merge_minus(frags: list) -> list:
    """
    Scala izolowany '-' z następnym fragmentem liczbowym.
    pdf2htmlEX często generuje znak minus jako osobny element tekstowy.
    Np.: ['-', '19 404'] → ['-19 404']
    """
    out = []
    i = 0
    while i < len(frags):
        if frags[i] == '-' and i + 1 < len(frags) and re.match(r'^\d', frags[i + 1]):
            out.append('-' + frags[i + 1])
            i += 2
        else:
            out.append(frags[i])
            i += 1
    return out


def _build_joined(frags: list) -> tuple:
    """
    Łączy fragmenty w tekst z śledzeniem pozycji każdego fragmentu.
    Jeśli poprzedni fragment kończy się małą polską literą, a następny
    zaczyna się od małej polskiej litery → join BEZ spacji (kontynuacja słowa).
    Zwraca: (joined_text: str, frag_starts: list[int])
    """
    parts = []
    frag_starts = []
    pos = 0
    for i, f in enumerate(frags):
        if i == 0:
            sep = ''
        elif (parts and _POLISH_LOWER.search(parts[-1][-1:])
              and _POLISH_LOWER.match(f)):
            sep = ''
        else:
            sep = ' '
        frag_starts.append(pos + len(sep))
        parts.append(sep + f)
        pos += len(sep) + len(f)
    return ''.join(parts), frag_starts


def _frag_idx_at(frag_starts: list, char_pos: int) -> int:
    """Binary search: zwraca indeks fragmentu pokrywającego pozycję char_pos."""
    lo, hi = 0, len(frag_starts) - 1
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if frag_starts[mid] <= char_pos:
            lo = mid
        else:
            hi = mid - 1
    return lo


# ══════════════════════════════════════════════════════════════════════════════
# KROK 2: SKANOWANIE FRAGMENTÓW W POSZUKIWANIU WARTOŚCI
# ══════════════════════════════════════════════════════════════════════════════

def _parse_num(s: str):
    """
    Parsuje liczbę z separatorem tysięcy (spacja).
    '285 956' → 285956.0 | '-19 438' → -19438.0 | '617' → 617.0
    """
    s = s.strip()
    # Usuń spacje-separatory tysięcy (cyfra SPACJA 3cyfry na końcu/przed spacją)
    for _ in range(4):
        s = re.sub(r'(\d) (\d{3})(?=\s|$)', r'\1\2', s)
    s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def _scan_values(frags: list, start_idx: int, max_scan: int = 25) -> tuple:
    """
    Skanuje listę fragmentów od start_idx, zbierając parę wartości finansowych.

    Obsługuje:
    - Fragmenty z wewnętrzną spacją ('285 956') → bezpośrednio jako liczba
    - Krótkie fragmenty + 3-cyfrowy kolejny ('−19' + '404') → scalane: −19 404
    - Jednocyfrowe/dwucyfrowe numery not (np. '3', '10') → pomijane (maks 1)
    - Dalszy tekst po pierwszej wartości → kończy skanowanie

    Zwraca: (val_curr, val_prev) lub (None, None).
    """
    values = []
    nota_skipped = 0   # ile not-referencji pominięto
    MAX_NOTA = 1
    i = start_idx

    while i < min(start_idx + max_scan, len(frags)) and len(values) < 2:
        f = frags[i].strip()

        # Pominięcie pustych i separatorów
        if not f or re.match(r'^[.\s…]+$', f):
            i += 1
            continue

        # Nielic­zbowy fragment → koniec skanowania jeśli mamy już wartość
        if not re.match(r'^-?\d[\d\s]*$', f):
            if values:
                break
            i += 1
            continue

        # ── Przypadek A: fragment z wewnętrzną spacją (separator tysięcy) ─────
        if ' ' in f:
            val = _parse_num(f)
            if val is not None:
                values.append(val)
            i += 1
            continue

        # ── Przypadek B: krótki fragment bez spacji ────────────────────────────
        # Sprawdź, czy następny to dokładnie 3 cyfry (kontynuacja tysiąca)
        has_minus = f.startswith('-')
        i_nxt = i + 1
        while i_nxt < len(frags) and not frags[i_nxt].strip():
            i_nxt += 1
        next_is_3d = (i_nxt < len(frags)
                      and re.match(r'^\d{3}$', frags[i_nxt].strip()))

        if next_is_3d and re.match(r'^-?\d{1,3}$', f):
            # Jeśli 1-2 cyfrowy pozytywny, brak wartości → może to nota ref
            # ale TYLKO jeśli jeszcze nie scalaliśmy żadnej noty I następna
            # para dałaby 5-cyfrową wartość (duże prawdopodobieństwo noty)
            if (not has_minus and not values
                    and nota_skipped < MAX_NOTA
                    and re.match(r'^\d{1,2}$', f)):
                # Sprawdź: czy fragment+3cyfry tworzą sensowną wartość?
                # Jeśli tak, traktuj jako wartość; inaczej jako notę
                candidate = _parse_num(f + ' ' + frags[i_nxt].strip())
                # Heurystyka: nota to liczba ≤ 33 (max nota w PL sprawozdaniach)
                # Wartości finansowe są zazwyczaj > 100 tys
                nota_val = int(f)
                if nota_val <= 35:
                    # Traktuj jako notę
                    nota_skipped += 1
                    i += 1
                    continue
                # else: traktuj jako wartość (scal)
            # Scal z następnym fragmentem
            merged = f + ' ' + frags[i_nxt].strip()
            val = _parse_num(merged)
            if val is not None:
                values.append(val)
            i = i_nxt + 1
            continue

        # ── Przypadek C: prosty standalone, np. '617' ─────────────────────────
        # Pomijaj jako notę jeśli 1-2 cyfry pozytywne i brak wartości dotąd
        if (not has_minus and not values
                and nota_skipped < MAX_NOTA
                and re.match(r'^\d{1,2}$', f)):
            nota_skipped += 1
            i += 1
            continue

        val = _parse_num(f)
        if val is not None:
            values.append(val)
        i += 1

    if len(values) >= 2:
        return (values[0], values[1])
    if len(values) == 1:
        return (values[0], None)
    return (None, None)


# ══════════════════════════════════════════════════════════════════════════════
# KROK 3: KLASA GŁÓWNA – WYSZUKIWANIE WZORCÓW
# ══════════════════════════════════════════════════════════════════════════════

class FinancialExtractor:
    """
    Łączy wyszukiwanie etykiet (regex na połączonym tekście) ze skanowaniem
    fragmentów (dla wartości liczbowych). Dzięki temu:
    - Etykiety: poprawnie rekonstruowane nawet jeśli podzielone między fragmenty
    - Wartości: pobierane z oryginalnych fragmentów, bez ryzyka błędnego
      rozgraniczenia liczb przy użyciu wyłącznie regex na tekście
    """

    def __init__(self, xhtml_path: str):
        raw = _extract_raw_fragments(xhtml_path)
        self.frags = _merge_minus(raw)
        self.joined, self.frag_starts = _build_joined(self.frags)

    def _section_offset(self, pattern: str) -> int:
        """Zwraca pozycję początku sekcji w joined text."""
        m = re.search(pattern, self.joined, re.IGNORECASE)
        return m.start() if m else 0

    def find(self, label_re: str, from_offset: int = 0,
             until_offset: int = None, flags: int = re.IGNORECASE) -> tuple:
        """
        Szuka label_re w joined text (od from_offset do until_offset),
        następnie skanuje fragmenty od tej pozycji w poszukiwaniu pary wartości.
        Parametr flags pozwala wyłączyć IGNORECASE (np. dla rozróżnienia
        'Aktywa trwałe' od 'Rzeczowe aktywa trwałe').
        """
        search_in = self.joined[from_offset:until_offset]
        m = re.search(label_re, search_in, flags)
        if not m:
            return (None, None)
        abs_end = from_offset + m.end()
        frag_idx = _frag_idx_at(self.frag_starts, abs_end)
        return _scan_values(self.frags, frag_idx)

    def detect_company(self) -> str:
        m = re.search(
            r'([A-ZŻŹĆŃÓŁĘĄŚ][A-ZŻŹĆŃÓŁĘĄŚ0-9/\-\s]+(?:S\.A\.|Sp\.\s*z\s*o\.o\.|S\.K\.A\.))',
            self.joined[:600])
        if m:
            return m.group(1).strip()
        return None

    def extract_all(self) -> dict:
        """Wyciąga wszystkie potrzebne pozycje finansowe."""
        jt = self.joined

        # ── Zakresy sekcji (przesunięcia od początku tekstu) ──────────────────
        pl_start   = self._section_offset(r'JEDNOSTKOWE SPRAWOZDANIE Z CA[ŁL]KOWITYCH')
        bs_start   = self._section_offset(r'JEDNOSTKOWE SPRAWOZDANIE Z SYTUACJI FINANSOWEJ')
        # Sekcja bilans pojawia się 2× (Aktywa + Pasywa) - szukamy obu
        pasywa_start = self._section_offset(r'\bPASYWA\b')
        cf_start   = self._section_offset(r'JEDNOSTKOWE SPRAWOZDANIE Z PRZEPŁYWÓW')
        cf_end     = self._section_offset(r'JEDNOSTKOWE SPRAWOZDANIE ZE ZMIAN')

        # Aktywna sekcja bilansowa (Aktywa): między bs_start a pasywa_start
        # Pasywna sekcja: między pasywa_start a cf_start
        # P&L: od pl_start do bs_start

        def g(pat, frm, to=None):
            return self.find(pat, from_offset=frm, until_offset=to)

        d = {}

        # ── Rachunek Zysków i Strat ───────────────────────────────────────────
        d['revenue']         = g(r'Przychody\s+ze\s+sprzeda[żz]y',          pl_start, bs_start)
        d['cogs']            = g(r'Koszt\s+własny\s+sprzeda[żz]y',          pl_start, bs_start)
        d['other_op_income'] = g(r'Pozosta[łl]e\s+przychody\s+operacyjne',  pl_start, bs_start)
        d['selling_costs']   = g(r'Koszty\s+sprzeda[żz]y',                 pl_start, bs_start)
        d['ga_costs']        = g(r'Koszty\s+ogólnego\s+zarządu',            pl_start, bs_start)
        d['other_op_costs']  = g(r'Pozosta[łl]e\s+koszty\s+operacyjne',    pl_start, bs_start)
        d['ebit']            = g(r'Zysk\s+z\s+dzia[łl]alno[śs]ci\s+operacyjnej', pl_start, bs_start)
        d['fin_income']      = g(r'Przychody\s+finansowe',                  pl_start, bs_start)
        d['fin_costs']       = g(r'Koszty\s+finansowe',                     pl_start, bs_start)
        d['ebt']             = g(r'Zysk\s+brutto\b(?!\s+ze)',               pl_start, bs_start)
        d['tax']             = g(r'Podatek\s+dochodowy\b',                  pl_start, bs_start)
        d['net_profit']      = g(r'Zysk\s+netto\b',                         pl_start, bs_start)

        # ── Bilans – Aktywa ───────────────────────────────────────────────────
        d['ppe']             = g(r'Rzeczowe\s+aktywa\s+trwa[łl]e',         bs_start, pasywa_start)
        d['wnip']            = g(r'Warto[śs]ci\s+niematerialn',            bs_start, pasywa_start)
        # "powi" może być dołączone bez spacji do "jednostkach" przez smart_join
        d['lt_invest']       = g(r'Inwestycje\s+w\s+jednostkach\s*powi',  bs_start, pasywa_start)
        # Case-sensitive: "Aktywa trwałe" (kapital A) ≠ "Rzeczowe aktywa trwałe" (małe a)
        d['fixed_assets']    = self.find(r'Aktywa\s+trwa[łl]e\b',          bs_start, pasywa_start, flags=0)
        d['inventories']     = g(r'Zapasy\b',                               bs_start, pasywa_start)
        d['receivables']     = g(r'Nale[żz]no[śs]ci\s+handlowe\s+oraz',   bs_start, pasywa_start)
        d['cash']            = g(r'[Śś]rodki\s+pieni[eę][żz]ne\s+i\s+ich\s+ekwiwalenty', bs_start, pasywa_start)
        # Case-sensitive: "Aktywa obrotowe" (kapital A) + \b przed "inne" przez brak spacji w join
        d['current_assets']  = self.find(r'Aktywa\s+obrotowe\b',           bs_start, pasywa_start, flags=0)
        d['total_assets']    = g(r'AKTYWA\s+RAZEM',                        bs_start, pasywa_start)

        # ── Bilans – Pasywa ───────────────────────────────────────────────────
        d['equity']          = g(r'Kapita[łl]\s+w[łl]asny\b',              pasywa_start, cf_start)
        d['lt_liabilities']  = g(r'Zobowi[ąa]zania\s+d[łl]ugoter',        pasywa_start, cf_start)
        d['dt_tax_reserve']  = g(r'Rezerwa\s+na\s+odroczony\s+podatek',    pasywa_start, cf_start)

        # Zobowiązania finansowe LT i ST wymagają sekcji pośrednich.
        # Struktura bilansu (kolejność w tekście):
        #   [Pozycje LT: Kredyty LT, Leasing LT, ...]
        #   Zobowiązania długoterminowe (total LT)  ← lt_anchor
        #   [Pozycje ST: Kredyty ST, Leasing ST, Zobowiązania handlowe, ...]
        #   Zobowiązania krótkoterminowe (total ST)  ← st_anchor
        #   Zobowiązania razem                       ← liab_total
        lt_anchor  = self._section_offset(r'Zobowi[ąa]zania\s+d[łl]ugoter')
        st_anchor  = self._section_offset(r'Zobowi[ąa]zania\s+kr[óo]tko')

        # LT fin = Kredyty LT + Leasing LT (PRZED lt_anchor)
        lt_loans   = g(r'Kredyty\s+i\s+po[żz]yczk',  pasywa_start, lt_anchor)
        lt_leasing = g(r'Zobowi[ąa]zania\s+leasin',   pasywa_start, lt_anchor)
        d['lt_fin_liab'] = _sum_pairs(lt_loans, lt_leasing)

        # ST fin = Kredyty ST + Leasing ST (MIĘDZY lt_anchor a st_anchor)
        st_loans   = g(r'Kredyty\s+i\s+po[żz]yczk',  lt_anchor, st_anchor)
        st_leasing = g(r'Zobowi[ąa]zania\s+leasin',   lt_anchor, st_anchor)
        d['st_fin_liab'] = _sum_pairs(st_loans, st_leasing)

        d['trade_payables']  = g(r'Zobowi[ąa]zania\s+handlowe\s+oraz',    lt_anchor, st_anchor)
        d['st_liabilities']  = g(r'Zobowi[ąa]zania\s+kr[óo]tko',         pasywa_start, cf_start)
        d['total_eq_liab']   = g(r'PASYWA\s+RAZEM',                       pasywa_start, cf_start)

        # ── Cash Flow ─────────────────────────────────────────────────────────
        d['depreciation']    = g(r'Amortyzacja\b',                         cf_start, cf_end)
        d['ocf']             = g(r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+operacyjnej',
                                   cf_start, cf_end)
        d['cfi']             = g(r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+inwestycyjnej',
                                   cf_start, cf_end)
        d['cff']             = g(r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+finansowej',
                                   cf_start, cf_end)

        return d


def _sum_pairs(a, b):
    """Sumuje pary (val_curr, val_prev), obsługując None."""
    if a is None and b is None:
        return (None, None)
    a = a or (None, None)
    b = b or (None, None)
    def _add(x, y):
        if x is None and y is None:
            return None
        return (x or 0) + (y or 0)
    return (_add(a[0], b[0]), _add(a[1], b[1]))


def _compute_derived(data: dict) -> dict:
    """Oblicza EBITDA i Dług netto z wyciągniętych danych."""
    derived = {}

    def v(key, i):
        pair = data.get(key)
        if pair and pair[i] is not None:
            return pair[i]
        return None

    for i, tag in enumerate(['curr', 'prev']):
        ebit = v('ebit', i)
        dep  = v('depreciation', i)
        if ebit is not None and dep is not None:
            derived[f'ebitda_{tag}'] = ebit + abs(dep)

        lt_fin = v('lt_fin_liab', i)
        st_fin = v('st_fin_liab', i)
        cash   = v('cash', i)
        if cash is not None:
            total_debt = (lt_fin or 0) + (st_fin or 0)
            derived[f'net_debt_{tag}'] = total_debt - cash

    return derived


# ══════════════════════════════════════════════════════════════════════════════
# MODUŁ PDF: EKSTRAKCJA Z FORMATU PDF (pdftotext -layout)
# ══════════════════════════════════════════════════════════════════════════════

def _parse_pdf_num(s: str):
    """Parsuje wartość z linii PDF: '1 493 506'→1493506, '(6 668)'→-6668, '-'→None."""
    s = s.strip()
    if s in ('-', '–', '—', ''):
        return None
    negative = s.startswith('(') and s.endswith(')')
    if negative:
        s = s[1:-1]
    s = s.replace(' ', '').replace('\xa0', '')
    try:
        return -float(s) if negative else float(s)
    except ValueError:
        return None


def _extract_pdf_line_values(line: str) -> tuple:
    """
    Wyciąga do 2 wartości finansowych z końca linii pdftotext -layout.
    Skanuje od prawej strony pola rozdzielone ≥2 spacjami.
    Zwraca (val_curr, val_prev).
    """
    parts = [p.strip() for p in re.split(r'\s{2,}', line.rstrip()) if p.strip()]
    values = []
    for p in reversed(parts):
        if re.match(r'^[\d\s]+$', p) or re.match(r'^\([\d\s]+\)$', p) or p in ('-', '–'):
            values.insert(0, _parse_pdf_num(p))
            if len(values) >= 2:
                break
        elif re.match(r'^\d+\.\d+$', p):
            continue    # numer noty (np. "3.1") – pomijaj
        else:
            break       # tekst etykiety – koniec skanowania
    if len(values) == 2:
        return (values[0], values[1])
    if len(values) == 1:
        return (values[0], None)
    return (None, None)


def _find_in_pdf(text: str, label_re: str, from_pos: int = 0,
                 until_pos: int = None, flags: int = re.IGNORECASE) -> tuple:
    """Pierwsze wystąpienie label_re → wartości z tej samej linii."""
    search_in = text[from_pos:until_pos]
    m = re.search(label_re, search_in, flags)
    if not m:
        return (None, None)
    ls = search_in.rfind('\n', 0, m.start()) + 1
    le = search_in.find('\n', m.end())
    if le == -1:
        le = len(search_in)
    vals = _extract_pdf_line_values(search_in[ls:le])
    if vals != (None, None):
        return vals
    # Fallback: następna linia (gdy etykieta jest przeniesiona)
    nle = search_in.find('\n', le + 1)
    if nle == -1:
        nle = len(search_in)
    return _extract_pdf_line_values(search_in[le + 1:nle])


def _find_last_in_pdf(text: str, label_re: str, from_pos: int = 0,
                      until_pos: int = None, flags: int = re.IGNORECASE) -> tuple:
    """Ostatnie wystąpienie label_re z wartościami (dla sum bilansowych)."""
    search_in = text[from_pos:until_pos]
    result = (None, None)
    for m in re.finditer(label_re, search_in, flags):
        ls = search_in.rfind('\n', 0, m.start()) + 1
        le = search_in.find('\n', m.end())
        if le == -1:
            le = len(search_in)
        vals = _extract_pdf_line_values(search_in[ls:le])
        if vals != (None, None):
            result = vals
    return result


def _find_sum_in_pdf(text: str, label_re: str, from_pos: int = 0,
                     until_pos: int = None, flags: int = re.IGNORECASE) -> tuple:
    """Suma wartości ze WSZYSTKICH linii pasujących do label_re (amortyzacja)."""
    search_in = text[from_pos:until_pos]
    total_curr = total_prev = 0.0
    found = False
    for m in re.finditer(label_re, search_in, flags):
        ls = search_in.rfind('\n', 0, m.start()) + 1
        le = search_in.find('\n', m.end())
        if le == -1:
            le = len(search_in)
        vc, vp = _extract_pdf_line_values(search_in[ls:le])
        if vc is not None:
            total_curr += abs(vc)
            found = True
        if vp is not None:
            total_prev += abs(vp)
    if not found:
        return (None, None)
    return (total_curr or None, total_prev or None)


def _pdf_section_pos(text: str, pattern: str, after: int = 0) -> int:
    """Pozycja początku sekcji (lub `after` jeśli nie znaleziono).
    Pomija wpisy TOC, które kończą się cyfrą (numer strony po kropkach).
    Zwraca pozycję pierwszego dopasowania, które NIE kończy linii cyfrą."""
    for m in re.finditer(pattern, text[after:], re.IGNORECASE):
        abs_pos = after + m.start()
        eol = text.find('\n', abs_pos)
        if eol == -1:
            eol = len(text)
        line_tail = text[abs_pos:eol].rstrip()
        if not re.search(r'\d\s*$', line_tail):   # linia NIE kończy się cyfrą → nie TOC
            return abs_pos
    return after


def _pdf_anchor(text: str, pattern: str, after: int) -> int:
    """
    Pozycja PIERWSZEGO wystąpienia pattern (od `after`) które ma wartości na linii.
    Używane do wyznaczenia granic sekcji LT/ST zobowiązań.
    """
    for m in re.finditer(pattern, text[after:], re.IGNORECASE):
        abs_pos = after + m.start()
        ls = text.rfind('\n', 0, abs_pos) + 1
        le = text.find('\n', abs_pos)
        if le == -1:
            le = len(text)
        if _extract_pdf_line_values(text[ls:le]) != (None, None):
            return abs_pos
    return after


def extract_pdf(pdf_path: str) -> tuple:
    """
    Ekstrahuje dane finansowe z PDF przy użyciu pdftotext -layout.
    Obsługuje sprawozdania MSSF/IFRS w tys. PLN (wariant kalkulacyjny i porównawczy).

    Zwraca: (data_dict, company_name, (year_curr, year_prev))
    """
    import subprocess

    result = subprocess.run(
        ['pdftotext', '-layout', '-enc', 'UTF-8', pdf_path, '-'],
        capture_output=True, text=True, encoding='utf-8', errors='replace'
    )
    text = result.stdout

    # ── Nazwa spółki ──────────────────────────────────────────────────────────
    company = None
    m = re.search(r'Nazwa\s+sp[oó][łl]ki:?\s*(.+)', text[:3000], re.IGNORECASE)
    if m:
        company = m.group(1).strip()
    if not company:
        m = re.search(
            r'([A-ZŻŹĆŃÓŁĘĄŚ][A-Za-zżźćńółęąśŻŹĆŃÓŁĘĄŚ0-9/\- ]{3,}'
            r'(?:S\.A\.|Sp\.\s*z\s*o\.o\.|S\.K\.A\.))',
            text[:2000])
        if m:
            company = m.group(1).strip()

    # ── Lata raportowania ─────────────────────────────────────────────────────
    m_yr = re.search(r'31\.12\.(\d{4})', text[:5000])
    year_curr = int(m_yr.group(1)) if m_yr else None
    years = (year_curr, year_curr - 1) if year_curr else (None, None)

    # ── Pozycje sekcji ────────────────────────────────────────────────────────
    pl_start = _pdf_section_pos(text,
        r'SPRAWOZDANIE\s+Z\s+WYNIKU|SPRAWOZDANIE\s+Z\s+ZYSK[ÓO]W')
    bs_start = _pdf_section_pos(text,
        r'SPRAWOZDANIE\s+Z\s+SYTUACJI\s+FINANSOWEJ')
    cf_start = _pdf_section_pos(text,
        r'SPRAWOZDANIE\s+Z\s+PRZEPŁYW[ÓO]W')

    # cf_end: sekcja zmian w kapitale lub koniec tekstu
    cf_end_m = re.search(r'^\s*SPRAWOZDANIE\s+ZE\s+ZMIAN\s*$',
                          text[cf_start:], re.IGNORECASE | re.MULTILINE)
    cf_end = (cf_start + cf_end_m.start()) if cf_end_m else len(text)

    # pl_end: pierwsze "SPRAWOZDANIE Z ..." inne niż P&L, po pl_start (standalone linia)
    pl_end_m = re.search(
        r'^\s*(?:SPRAWOZDANIE\s+Z\s+SYTUACJI|SPRAWOZDANIE\s+Z\s+PRZEPŁYW'
        r'|SPRAWOZDANIE\s+ZE\s+ZMIAN)\s*$',
        text[pl_start + 10:], re.IGNORECASE | re.MULTILINE)
    pl_end = (pl_start + 10 + pl_end_m.start()) if pl_end_m else len(text)

    # Granica Pasywa: explicit "PASYWA" lub linia po "Aktywa razem"
    pasywa_m = re.search(r'^\s*PASYWA\s*$', text[bs_start:], re.MULTILINE)
    if pasywa_m:
        pasywa_start = bs_start + pasywa_m.start()
    else:
        az_m = re.search(r'\bAktywa\s+razem\b', text[bs_start:], re.IGNORECASE)
        if az_m:
            eol = text.find('\n', bs_start + az_m.start())
            pasywa_start = (eol + 1) if eol != -1 else bs_start
        else:
            pasywa_start = bs_start

    # Granice LT/ST zobowiązań – pozycja SUMY (pierwsza linia z wartościami)
    lt_anchor = _pdf_anchor(text, r'Zobowi[ąa]zania\s+d[łl]ugoter', pasywa_start)
    st_anchor = _pdf_anchor(text, r'Zobowi[ąa]zania\s+kr[óo]tko',   pasywa_start)

    data = {}

    def fi(pat, frm, to=None, flags=re.IGNORECASE):
        return _find_in_pdf(text, pat, frm, to, flags)

    def fl(pat, frm, to=None, flags=re.IGNORECASE):
        return _find_last_in_pdf(text, pat, frm, to, flags)

    def fs(pat, frm, to=None):
        return _find_sum_in_pdf(text, pat, frm, to)

    # ── Rachunek Zysków i Strat ───────────────────────────────────────────────
    data['revenue']     = fi(r'Przychody\s+ze\s+sprzeda[żz]y\b',       pl_start, pl_end)
    data['cogs']        = fi(r'Koszt\s+(?:własny\s+sprzeda[żz]y|sprzedanych\s+d[oó]br)',
                                                                          pl_start, pl_end)
    # EBIT: ostatnie "Zysk z dział. operacyjnej" – wyklucza linię EBITDA (Żabka)
    data['ebit']        = fl(r'Zysk\s+(?:\(strata\)\s+)?z\s+dzia[łl]alno[śs]ci\s+operacyjnej\b',
                                                                          pl_start, pl_end)
    data['ebt']         = fi(r'Zysk\s+(?:\(strata\)\s+)?przed\s+opodatkowaniem',
                                                                          pl_start, pl_end)
    # net_profit: z działalności kontynuowanej lub ogólny "Zysk netto"
    _np = fi(r'Zysk\s+(?:\(strata\)\s+)?netto\s+z\s+dzia[łl]alno[śs]ci\s+kontynuowanej',
             pl_start, pl_end)
    data['net_profit']  = _np if any(v is not None for v in _np) else \
                          fl(r'Zysk\s+(?:\(strata\)\s+)?netto\b', pl_start, pl_end)

    # Amortyzacja: suma z CF (obejmuje IFRS 16 prawo do użytkowania)
    data['depreciation'] = fs(r'Amortyzacja\b', cf_start, cf_end)

    # ── Bilans – Aktywa ───────────────────────────────────────────────────────
    # fl() dla sum sekcji (nagłówek bez wartości + total z wartościami)
    data['fixed_assets']   = fl(r'Aktywa\s+trwa[łl]e\b',         bs_start, pasywa_start,
                                flags=0)     # case-sensitive: "Aktywa" ≠ "aktywa"
    data['wnip']           = fi(r'Warto[śs]ci?\s+niematerialn',   bs_start, pasywa_start)
    data['ppe']            = fi(r'Rzeczowe\s+aktywa\s+trwa[łl]e', bs_start, pasywa_start)
    data['lt_invest']      = fi(r'Inwestycje\s+w\s+jednostkach'
                                r'|Udzia[łl]y\s+i\s+akcje\s+w\s+jednostkach',
                                                                   bs_start, pasywa_start)
    data['current_assets'] = fl(r'Aktywa\s+obrotowe\b',           bs_start, pasywa_start,
                                flags=0)
    data['inventories']    = fi(r'Zapasy\b',                       bs_start, pasywa_start)
    data['receivables']    = fi(r'Nale[żz]no[śs]ci\s+z\s+tytu[łl]u\s+dostaw\s+i\s+us[łl]ug',
                                                                   bs_start, pasywa_start)
    data['cash']           = fi(r'[Śś]rodki\s+pieni[eę][żz]ne\s+i\s+ich\s+ekwiwalenty',
                                                                   bs_start, pasywa_start)
    data['total_assets']   = fl(r'Aktywa\s+razem\b',              bs_start, pasywa_start,
                                flags=0)

    # ── Bilans – Pasywa ───────────────────────────────────────────────────────
    data['equity']         = fl(r'Kapita[łl]\s+w[łl]asny(?:\s+razem)?\b',
                                                                   pasywa_start, cf_start)
    data['lt_liabilities'] = fl(r'Zobowi[ąa]zania\s+d[łl]ugoter', pasywa_start, cf_start)
    data['dt_tax_reserve'] = fi(r'Rezerwa\s+z\s+tytu[łl]u\s+odroczonego\s+podatku',
                                                                   pasywa_start, cf_start)

    # LT fin = kredyty LT + leasing LT (przed linią sumy LT = lt_anchor)
    _lt_loans   = fi(r'Kredyty,?\s+(?:i\s+)?po[żz]yczki',             pasywa_start, lt_anchor)
    _lt_leasing = fi(r'\bLeasing\b|Zobowi[ąa]zania\s+z\s+tytu[łl]u\s+leasingu',
                                                                        pasywa_start, lt_anchor)
    data['lt_fin_liab']    = _sum_pairs(_lt_loans, _lt_leasing)

    # ST fin = kredyty ST + leasing ST (od sumy LT do sumy ST)
    _st_loans   = fi(r'Kredyty,?\s+(?:i\s+)?po[żz]yczki',             lt_anchor, st_anchor)
    _st_leasing = fi(r'\bLeasing\b|Zobowi[ąa]zania\s+z\s+tytu[łl]u\s+leasingu',
                                                                        lt_anchor, st_anchor)
    data['st_fin_liab']    = _sum_pairs(_st_loans, _st_leasing)

    data['trade_payables'] = fi(r'Zobowi[ąa]zania\s+z\s+tytu[łl]u\s+dostaw\s+i\s+us[łl]ug',
                                                                        lt_anchor, st_anchor)
    data['st_liabilities'] = fl(r'Zobowi[ąa]zania\s+kr[óo]tko',   pasywa_start, cf_start)

    # ── Rachunek Przepływów Pieniężnych ───────────────────────────────────────
    _OCF = (r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+operacyjnej'
            r'|Przepływy?\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+operacyjnej')
    _CFI = (r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+inwestycyjnej'
            r'|Przepływy?\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+inwestycyjnej')
    _CFF = (r'[Śś]rodki\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+finansowej'
            r'|Przepływy?\s+pieni[eę][żz]ne\s+netto\s+z\s+dzia[łl]alno[śs]ci\s+finansowej')
    data['ocf'] = fi(_OCF, cf_start, cf_end)
    data['cfi'] = fi(_CFI, cf_start, cf_end)
    data['cff'] = fi(_CFF, cf_start, cf_end)

    # Normalizacja znaku: koszty zawsze jako wartości dodatnie
    for _cost in ('cogs', 'depreciation'):
        if data.get(_cost):
            data[_cost] = tuple(abs(v) if v is not None else None for v in data[_cost])

    return data, company, years


# ══════════════════════════════════════════════════════════════════════════════
# MODUŁ XML: EKSTRAKCJA Z FORMATU e-KRS (JednostkaInna / JednostkaMala)
# ══════════════════════════════════════════════════════════════════════════════

def extract_xml(xml_path: str) -> tuple:
    """
    Ekstrahuje dane finansowe z pliku e-KRS XML (format JednostkaInna/MF/XBRL).
    KwotaA = rok bieżący, KwotaB = rok ubiegły. Wartości w PLN.
    Obsługuje wariant porównawczy (RZiSPor) i kalkulacyjny (RZiSKalk).

    Zwraca: (data_dict, company_name, (year_curr, year_prev))
    """
    import xml.etree.ElementTree as ET

    tree = ET.parse(xml_path)
    root = tree.getroot()

    def lname(el):
        return el.tag.split('}')[-1] if '}' in el.tag else el.tag

    def find_el(parent, *path):
        """Przeszukuje drzewo XML po lokalnych nazwach tagów."""
        curr = parent
        for name in path:
            found = None
            for ch in curr:
                if lname(ch) == name:
                    found = ch
                    break
            if found is None:
                return None
            curr = found
        return curr

    def gv(parent, *path, yr='A'):
        """Pobiera KwotaA lub KwotaB z elementu na ścieżce path."""
        el = find_el(parent, *path)
        if el is None:
            return None
        field = f'Kwota{yr}'
        for ch in el:
            if lname(ch) == field:
                try:
                    return float(ch.text)
                except (TypeError, ValueError):
                    return None
        return None

    def pair(parent, *path):
        """Zwraca krotkę (KwotaA, KwotaB) z elementu na ścieżce path."""
        return (gv(parent, *path, yr='A'), gv(parent, *path, yr='B'))

    def txt(parent, *path):
        """Pobiera tekst elementu na ścieżce path."""
        el = find_el(parent, *path)
        return el.text.strip() if el is not None and el.text else None

    data = {}

    # ── Lata raportowania ─────────────────────────────────────────────────────
    naglowek  = find_el(root, 'Naglowek')
    okres_do  = txt(naglowek, 'OkresDo')        # np. '2024-12-31'
    year_curr = int(okres_do[:4]) if okres_do else None
    year_prev = (year_curr - 1) if year_curr else None

    # ── Nazwa spółki ──────────────────────────────────────────────────────────
    wprow        = find_el(root, 'WprowadzenieDoSprawozdaniaFinansowego')
    company_name = txt(wprow, 'P_1', 'P_1A', 'NazwaFirmy')

    # ── Bilans ────────────────────────────────────────────────────────────────
    bilans = find_el(root, 'Bilans')
    if bilans is not None:
        aktywa = find_el(bilans, 'Aktywa')
        pasywa = find_el(bilans, 'Pasywa')

        if aktywa is not None:
            data['total_assets']   = pair(aktywa)
            data['fixed_assets']   = pair(aktywa, 'Aktywa_A')
            data['wnip']           = pair(aktywa, 'Aktywa_A', 'Aktywa_A_I')
            data['ppe']            = pair(aktywa, 'Aktywa_A', 'Aktywa_A_II')
            # Długoterminowe aktywa finansowe (inwestycje długoterminowe)
            data['lt_invest']      = pair(aktywa, 'Aktywa_A', 'Aktywa_A_IV')
            data['current_assets'] = pair(aktywa, 'Aktywa_B')
            data['inventories']    = pair(aktywa, 'Aktywa_B', 'Aktywa_B_I')
            data['receivables']    = pair(aktywa, 'Aktywa_B', 'Aktywa_B_II')
            # Środki pieniężne = Aktywa_B_III_1_C (gotówka i rachunki bankowe)
            data['cash']           = pair(aktywa, 'Aktywa_B', 'Aktywa_B_III',
                                          'Aktywa_B_III_1', 'Aktywa_B_III_1_C')

        if pasywa is not None:
            data['equity']         = pair(pasywa, 'Pasywa_A')
            # Rezerwa na odroczony podatek dochodowy = Pasywa_B_I_1
            data['dt_tax_reserve'] = pair(pasywa, 'Pasywa_B', 'Pasywa_B_I',
                                          'Pasywa_B_I_1')
            # Zobowiązania długoterminowe = Pasywa_B_II
            data['lt_liabilities'] = pair(pasywa, 'Pasywa_B', 'Pasywa_B_II')
            # Finansowe LT (kredyty i pożyczki LT) = całość Pasywa_B_II
            data['lt_fin_liab']    = pair(pasywa, 'Pasywa_B', 'Pasywa_B_II')
            # Zobowiązania krótkoterminowe = Pasywa_B_III
            data['st_liabilities'] = pair(pasywa, 'Pasywa_B', 'Pasywa_B_III')
            # Finansowe ST (kredyty i pożyczki ST) = Pasywa_B_III_1
            data['st_fin_liab']    = pair(pasywa, 'Pasywa_B', 'Pasywa_B_III',
                                          'Pasywa_B_III_1')
            # Zobowiązania handlowe (z tyt. dostaw i usług) = Pasywa_B_III_3_D
            data['trade_payables'] = pair(pasywa, 'Pasywa_B', 'Pasywa_B_III',
                                          'Pasywa_B_III_3', 'Pasywa_B_III_3_D')

    # ── Rachunek Zysków i Strat ───────────────────────────────────────────────
    rzis = find_el(root, 'RZiS')
    if rzis is not None:
        # Wariant porównawczy (comparative) lub kalkulacyjny (cost-based)
        rzis_por  = find_el(rzis, 'RZiSPor')
        rzis_kalk = find_el(rzis, 'RZiSKalk')
        var = rzis_por if rzis_por is not None else rzis_kalk

        if var is not None and lname(var) == 'RZiSPor':
            # Wariant porównawczy – amortyzacja w pozycji B_I
            data['revenue']      = pair(var, 'A')       # Przychody ze sprzedaży
            data['cogs']         = pair(var, 'B')       # Koszty działalności oper.
            data['depreciation'] = pair(var, 'B', 'B_I')  # Amortyzacja (w B)
            data['ebit']         = pair(var, 'F')       # Zysk z dział. operacyjnej
            data['ebt']          = pair(var, 'I')       # Zysk przed podatkiem
            data['net_profit']   = pair(var, 'L')       # Zysk netto

        elif var is not None and lname(var) == 'RZiSKalk':
            # Wariant kalkulacyjny – amortyzacja z CF (niedostępna wprost)
            data['revenue']      = pair(var, 'A')       # Przychody ze sprzedaży
            data['cogs']         = pair(var, 'B')       # Koszt własny sprzedaży
            data['ebit']         = pair(var, 'I')       # Zysk z dział. operacyjnej
            data['ebt']          = pair(var, 'N')       # Zysk brutto (EBT)
            data['net_profit']   = pair(var, 'P')       # Zysk netto

    # ── Rachunek Przepływów Pieniężnych ───────────────────────────────────────
    cf = find_el(root, 'RachPrzeplywow')
    if cf is not None:
        pp = find_el(cf, 'PrzeplywyPosr')    # metoda pośrednia
        pb = find_el(cf, 'PrzeplywyBezp')    # metoda bezpośrednia
        cf_var = pp if pp is not None else pb

        if cf_var is not None:
            # Amortyzacja z CF – fallback gdy wariant kalkulacyjny (brak B_I)
            if data.get('depreciation', (None, None)) == (None, None):
                data['depreciation'] = pair(cf_var, 'A', 'A_II', 'A_II_1')
            data['ocf'] = pair(cf_var, 'A', 'A_III')   # Przepływy z dział. oper.
            data['cfi'] = pair(cf_var, 'B', 'B_III')   # Przepływy z dział. inwest.
            data['cff'] = pair(cf_var, 'C', 'C_III')   # Przepływy z dział. fin.

    return data, company_name, (year_curr, year_prev)


# ══════════════════════════════════════════════════════════════════════════════
# KROK 4: WYPEŁNIANIE SZABLONU EXCEL
# ══════════════════════════════════════════════════════════════════════════════

COL_CURR = 6   # 2024 (kolumna F)
COL_PREV = 5   # 2023 (kolumna E)
CONV     = 1 / 1000   # tys. PLN → mln PLN

# Mapowanie pól → wiersze arkusza "Tabele 3"
# (weryfikowane na podstawie rzeczywistej struktury szablonu)
ROWS = {
    # ── Rachunek Zysków i Strat ────────────────────────────────────────────
    'revenue':        7,   # Przychody ze sprzedaży
    # R8:  zmiana okres/okres (formuła)
    'cogs':           9,   # COGS
    # R10: EBITDA (obliczone poniżej)
    # R11: marża EBITDA (formuła)
    'depreciation':   12,  # amortyzacja
    'ebit':           13,  # EBIT
    # R14: marża EBIT (formuła)
    'ebt':            15,  # Zysk/strata brutto
    # R16: marża brutto (formuła)
    'net_profit':     17,  # Zysk/strata netto
    # R18: marża netto (formuła)
    # R19: BILANS - AKTYWA (nagłówek)
    # ── Bilans – Aktywa ────────────────────────────────────────────────────
    'fixed_assets':   20,  # Aktywa trwałe
    'wnip':           21,  # w tym WNiP
    'ppe':            22,  # w tym rzeczowe aktywa trwałe
    'lt_invest':      23,  # w tym długoterm. aktywa finansowe
    'current_assets': 24,  # Aktywa obrotowe
    'inventories':    25,  # w tym zapasy
    'receivables':    26,  # w tym należności handlowe
    'cash':           27,  # w tym śr. pieniężne i ekwiwalenty
    # R28: Krótkoterminowe rozl. międz. (pomijamy – brak w raporcie)
    'total_assets':   29,  # AKTYWA RAZEM
    # R30: (pusty)
    # R31: BILANS - PASYWA (nagłówek)
    # ── Bilans – Pasywa ────────────────────────────────────────────────────
    'equity':         32,  # Kapitał własny
    'lt_liabilities': 33,  # Zobowiązania długoterminowe
    'dt_tax_reserve': 34,  # w tym rezerwa z tyt. odr. podatku doch.
    'lt_fin_liab':    35,  # w tym zobowiązania finansowe (LT)
    'st_liabilities': 36,  # Zobowiązania krótkoterminowe
    'st_fin_liab':    37,  # w tym zobowiązania finansowe (ST)
    'trade_payables': 38,  # w tym zobowiązania handlowe
    # R39: (pusty)
    # R40: Dług netto (obliczone poniżej)
    # R41: (pusty)
    # ── Cash Flow ──────────────────────────────────────────────────────────
    'ocf':            42,  # OCF
    'cfi':            43,  # CFI
    'cff':            44,  # CFF
}

LABELS = {
    'revenue':        'Przychody ze sprzedaży',
    'cogs':           'COGS (Koszt własny sprzedaży)',
    'selling_costs':  'Koszty sprzedaży',
    'ga_costs':       'Koszty ogólnego zarządu',
    'other_op_income':'Pozostałe przychody operacyjne',
    'other_op_costs': 'Pozostałe koszty operacyjne',
    'ebit':           'EBIT',
    'fin_income':     'Przychody finansowe',
    'fin_costs':      'Koszty finansowe',
    'ebt':            'Zysk/strata brutto (EBT)',
    'tax':            'Podatek dochodowy',
    'net_profit':     'Zysk/strata netto',
    'depreciation':   'Amortyzacja',
    'ocf':            'OCF',
    'cfi':            'CFI',
    'cff':            'CFF',
    'ppe':            'Rzeczowe aktywa trwałe',
    'wnip':           'WNiP',
    'lt_invest':      'LT inwestycje finansowe',
    'fixed_assets':   'Aktywa trwałe (razem)',
    'inventories':    'Zapasy',
    'receivables':    'Należności handlowe',
    'cash':           'Środki pieniężne',
    'current_assets': 'Aktywa obrotowe (razem)',
    'total_assets':   'AKTYWA RAZEM',
    'equity':         'Kapitał własny',
    'lt_liabilities': 'Zobowiązania długoterminowe',
    'dt_tax_reserve': 'Rezerwa – odroczony podatek doch.',
    'lt_fin_liab':    'Zobowiązania finansowe LT',
    'st_liabilities': 'Zobowiązania krótkoterminowe',
    'st_fin_liab':    'Zobowiązania finansowe ST',
    'trade_payables': 'Zobowiązania handlowe',
    'total_eq_liab':  'PASYWA RAZEM',
}


def fill_excel(template_path: str, output_path: str,
               data: dict, derived: dict, years=(2024, 2023),
               company_name: str = None, conv: float = None,
               unit_label: str = 'tys.'):
    """
    Wypełnia arkusz 'Tabele 3' wartościami z data/derived.

    conv        – przelicznik jednostki → mln PLN
                  (domyślnie CONV = 1/1000 dla danych w tys. PLN;
                   dla XML w PLN przekaż 1/1_000_000)
    unit_label  – etykieta jednostki do logów (domyślnie 'tys.')
    """
    if conv is None:
        conv = CONV

    wb = openpyxl.load_workbook(template_path)
    ws = wb['Tabele 3']

    if company_name:
        ws.cell(row=1, column=1, value=f'SPÓŁKA: {company_name}')

    filled, missing = [], []

    def write(row, col, val, lbl):
        yr = years[0] if col == COL_CURR else years[1]
        if val is not None:
            mln = round(val * conv, 3)
            ws.cell(row=row, column=col, value=mln)
            filled.append(
                f"  ✓  R{row:2d} | {lbl:<42s} {yr}: {val:>14,.0f} {unit_label} → {mln:>8.3f} mln")
        else:
            missing.append(
                f"  ✗  R{row:2d} | {lbl:<42s} {yr}: nie znaleziono")

    for field, row in ROWS.items():
        pair = data.get(field)
        lbl  = LABELS.get(field, field)
        if pair:
            write(row, COL_CURR, pair[0], lbl)
            write(row, COL_PREV, pair[1], lbl)
        else:
            missing.append(f"  ✗  R{row:2d} | {lbl:<42s} (brak danych)")

    for tag, col in [('curr', COL_CURR), ('prev', COL_PREV)]:
        yr = years[0] if col == COL_CURR else years[1]
        if f'ebitda_{tag}' in derived:
            write(10, col, derived[f'ebitda_{tag}'], f'EBITDA [{yr}, obliczone]')
        else:
            missing.append(f"  ✗  R10 | EBITDA [{yr}]: brak EBIT lub amortyzacji")

        if f'net_debt_{tag}' in derived:
            write(40, col, derived[f'net_debt_{tag}'], f'Dług netto [{yr}, obliczony]')
        else:
            missing.append(f"  ✗  R40 | Dług netto [{yr}]: brak składowych")

    wb.save(output_path)
    return filled, missing


# ══════════════════════════════════════════════════════════════════════════════
# RAPORTOWANIE
# ══════════════════════════════════════════════════════════════════════════════

def _print_summary(data: dict, derived: dict, years=(2024, 2023), unit: str = 'tys. PLN'):
    B = '\033[1m'; C = '\033[96m'; R = '\033[0m'
    y0, y1 = str(years[0]), str(years[1])
    print(f"\n{B}{C}📊 WYCIĄGNIĘTE DANE (weryfikacja, {unit}):{R}")
    print(f"\n  {'Pozycja':<44} {y0:>15} {y1:>15}")
    print("  " + "─" * 76)
    for field, pair in data.items():
        if pair and any(v is not None for v in pair):
            lbl = LABELS.get(field, field)
            v0 = f"{pair[0]:>15,.0f}" if pair[0] is not None else f"{'–':>15}"
            v1 = f"{pair[1]:>15,.0f}" if pair[1] is not None else f"{'–':>15}"
            print(f"  {lbl:<44} {v0} {v1}")
    if derived:
        print()
        for key, val in sorted(derived.items()):
            lbl = (key.replace('ebitda_curr', f'EBITDA ({y0})')
                      .replace('ebitda_prev', f'EBITDA ({y1})')
                      .replace('net_debt_curr', f'Dług netto ({y0})')
                      .replace('net_debt_prev', f'Dług netto ({y1})'))
            print(f"  {'[obliczone] ' + lbl:<44} {val:>15,.0f} {unit}")


def _section(title, items, color):
    R = '\033[0m'; B = '\033[1m'
    print(f"\n{B}{color}{title}{R}\n{'─'*70}")
    for it in items:
        print(it)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    src_path = sys.argv[1]
    if not Path(src_path).exists():
        print(f"ERROR: Plik nie istnieje: {src_path}")
        sys.exit(1)

    script_dir    = Path(__file__).parent
    template_path = script_dir / 'EXCEL - TEMPLATE.xlsx'
    if not template_path.exists():
        print(f"ERROR: Brak szablonu: {template_path}")
        sys.exit(1)

    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        output_path = str(script_dir / (Path(src_path).stem + '_filled.xlsx'))

    W = 70
    print(f"\n{'='*W}\n  Financial Report Extractor\n{'='*W}")
    print(f"  Źródło : {src_path}")
    print(f"  Szablon: {template_path}")
    print(f"  Wynik  : {output_path}")

    suffix = Path(src_path).suffix.lower()
    is_xml  = suffix == '.xml'
    is_pdf  = suffix == '.pdf'

    if is_xml:
        # ── Ścieżka XML (e-KRS: JednostkaInna / JednostkaMala) ───────────────
        print("\n[1/3] Parsowanie XML (e-KRS)...")
        data, company, (year_curr, year_prev) = extract_xml(src_path)
        print(f"      Spółka : {company or '–'}")
        print(f"      Okres  : {year_curr} (rok bieżący) / {year_prev} (rok ubiegły)")
        years    = (year_curr or 2024, year_prev or 2023)
        src_conv = 1 / 1_000_000   # PLN → mln PLN
        unit_lbl = 'PLN'
    elif is_pdf:
        # ── Ścieżka PDF (pdftotext -layout) ──────────────────────────────────
        print("\n[1/3] Ekstrakcja tekstu z PDF (pdftotext)...")
        data, company, (year_curr, year_prev) = extract_pdf(src_path)
        print(f"      Spółka : {company or '–'}")
        print(f"      Okres  : {year_curr} (rok bieżący) / {year_prev} (rok ubiegły)")
        years    = (year_curr or 2024, year_prev or 2023)
        src_conv = CONV            # tys. PLN → mln PLN  (standard dla PDFów MSSF)
        unit_lbl = 'tys. PLN'
    else:
        # ── Ścieżka XHTML (pdf2htmlEX) ────────────────────────────────────────
        print("\n[1/3] Ekstrakcja i rekonstrukcja tekstu z XHTML...")
        fe = FinancialExtractor(src_path)
        print(f"      {len(fe.frags):,} fragmentów | {len(fe.joined):,} znaków")
        data    = fe.extract_all()
        company = fe.detect_company()
        years   = (2024, 2023)
        src_conv = CONV            # tys. PLN → mln PLN
        unit_lbl = 'tys. PLN'
        if company:
            print(f"      Spółka: {company}")

    print("\n[2/3] Parsowanie danych finansowych...")
    derived = _compute_derived(data)
    _print_summary(data, derived, years=years, unit=unit_lbl)

    print("\n[3/3] Wypełnianie szablonu Excel...")
    shutil.copy2(str(template_path), output_path)
    filled, missing = fill_excel(
        str(template_path), output_path,
        data, derived, years=years,
        company_name=company, conv=src_conv, unit_label=unit_lbl)

    G = '\033[92m'; Y = '\033[93m'
    _section(f"✅ UZUPEŁNIONE ({len(filled)} pól):", filled, G)
    if missing:
        _section(f"⚠️  POMINIĘTE ({len(missing)} pól):", missing, Y)

    print(f"\n{'='*W}")
    print(f"  Zapisano : {output_path}")
    print(f"  Wynik    : {len(filled)} / {len(filled)+len(missing)} pól uzupełnionych")
    print(f"{'='*W}\n")

    if missing:
        print("  Pominięte pola uzupełnij ręcznie w arkuszu 'Tabele 3'.")
        print(f"  Jednostka w szablonie: mln PLN (dane źródłowe: {unit_lbl}).\n")


if __name__ == '__main__':
    main()
