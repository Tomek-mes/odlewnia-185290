# Odlewnia – wytopy (Web Online + MS Access + MySQL/Flask)

## Wersja webowa online (GitHub Pages – bez XAMPP)

Aplikacja działa bezpośrednio w przeglądarce pod adresem: **https://tomek-mes.github.io/odlewnia-185290/**

- **Brak wymaganego serwera / XAMPP:** baza danych działa lokalnie w przeglądarce w oparciu o **SQLite (WebAssembly / `sql.js`)** z automatycznym zapisem zmian w `localStorage`.
- **Pliki wersji online:** `index.html`, `web/schema-seed.js`, `web/core.js`, `web/views-wytopy.js`, `web/views-forms.js`, `web/views-reports.js`, `.nojekyll`.
- **Funkcje:** pełny rejestr wytopów z filtrami i kartami KPI, dodawanie/edycja/usuwanie wytopów, rejestracja próbek i analizy chemicznej (ocena `OK` / `POZA NORMĄ`), dodawanie odlewów z wyliczaniem uzysku, wszystkie 4 raporty Q1–Q4 na żywo, interaktywna **Konsola SQL**, eksport pliku `.sqlite` oraz przycisk **Resetuj bazę**.

---

# Odlewnia – wytopy (Microsoft Access `.accdb`)

Kompletny projekt relacyjnej bazy danych **Microsoft Access** dla zakładu odlewniczego, obejmujący ewidencję pieców topielnych, gatunków stopów, norm składu chemicznego, przeprowadzonych wytopów, próbek laboratoryjnych, wyników analizy spektrometrycznej oraz powstałych odlewów.

## Zawartość projektu

| Plik | Opis |
| --- | --- |
| `index.html`, `web/` | Statyczna aplikacja webowa na GitHub Pages działająca bez XAMPP (SQLite WASM `sql.js` + Bootstrap 5) |
| `odlewnia_mysql_flask/` | Wersja serwerowa w Pythonie (Flask + PyMySQL + MySQL/XAMPP) |
| `Odlewnia_Wytopy.accdb` | Gotowa, zweryfikowana baza danych Microsoft Access (7 tabel, 6 relacji z wymuszoną integralnością referencyjną, 4 zapisane kwerendy SQL) |
| `build_odlewnia_db.py` | Samodzielny skrypt w Pythonie (`win32com.client` / `DAO.DBEngine.120`), który od zera generuje bazę, schemat, dane testowe, kwerendy oraz uruchamia weryfikację |
| `Odlewnia_UI.bas` | Moduł VBA do zaimportowania w MS Access — automatycznie tworzy formularz główny `frm_Wytopy_Glowny` (lista + szczegóły + dodawanie/edycja + podformularze próbek, wyników i odlewów) oraz 4 sformatowane raporty `rpt_Q1`–`rpt_Q4` |
| `requirements.txt` | Zależności Pythona (`pywin32`) |
| `README.md` | Dokumentacja projektu, schemat ERD i instrukcja uruchomienia |

---

## Schemat relacyjny (ERD)

Baza jest znormalizowana do **3NF** i zawiera **7 tabel** połączonych **6 relacjami 1:N** z wymuszoną integralnością referencyjną (`dbRelationUpdateCascade`, blokada usuwania rekordów nadrzędnych posiadających rekordy podrzędne) oraz regułami walidacji na poziomie tabel i pól.

```mermaid
erDiagram
    Piece ||--o{ Wytopy : "realizuje (id_pieca)"
    GatunkiStopow ||--o{ SkladnikiNormy : "definiuje normy (id_gatunku)"
    GatunkiStopow ||--o{ Wytopy : "okresla stop (id_gatunku)"
    Wytopy ||--o{ Probki : "ma pobrane (id_wytopu)"
    Probki ||--o{ WynikiAnalizy : "zawiera wyniki (id_probki)"
    Wytopy ||--o{ Odlewy : "daje odlewy (id_wytopu)"

    Piece {
        COUNTER id PK
        TEXT symbol UK "np. PIEC-IND-01"
        TEXT nazwa
        TEXT typ
        DOUBLE pojemnosc_ton "> 0"
        TEXT status "Aktywny / W remoncie / Rezerwowy / Wylaczony"
    }

    GatunkiStopow {
        COUNTER id PK
        TEXT kod_gatunku UK "np. EN-GJL-200, L200"
        TEXT nazwa
        MEMO opis
    }

    SkladnikiNormy {
        COUNTER id PK
        LONG id_gatunku FK
        TEXT pierwiastek "C, Si, Mn, P, S, Mg, Cr, Ni"
        DOUBLE min_procent "0..100"
        DOUBLE max_procent "max >= min"
    }

    Wytopy {
        COUNTER id PK
        TEXT numer_wytopu UK "W-2026-001 .. W-2026-042"
        LONG id_gatunku FK
        LONG id_pieca FK
        DATETIME data_wytopu
        DOUBLE masa_kg "> 0"
        DOUBLE temperatura_spustu "1100..1850 C"
        TEXT uwagi
    }

    Probki {
        COUNTER id PK
        LONG id_wytopu FK
        DATETIME data_pobrania
        TEXT kod_probki UK "np. PR-2026-001-A"
        TEXT typ_probki "Piecowa kontrolna / Koncowa kadziowa"
    }

    WynikiAnalizy {
        COUNTER id PK
        LONG id_probki FK
        TEXT pierwiastek
        DOUBLE zawartosc_procent "0..100"
    }

    Odlewy {
        COUNTER id PK
        LONG id_wytopu FK
        TEXT nazwa_odlewu
        LONG liczba_sztuk "> 0"
        DOUBLE masa_jednostkowa_kg "> 0"
        TEXT status_kontroli "Zatwierdzony / Warunkowo / Brak / W kontroli"
    }
```

### Podsumowanie danych testowych (seed)

| Tabela | Liczba rekordów | Zakres danych |
| --- | ---: | --- |
| `Piece` | 5 | 3 piece indukcyjne (`PIEC-IND-01..03`) + 2 piece łukowe EAF (`PIEC-LUK-01..02`, w tym jeden w remoncie) |
| `GatunkiStopow` | 6 | `EN-GJL-200`, `EN-GJL-250`, `EN-GJS-400-15`, `EN-GJS-500-7`, `L200`, `LH18N9` |
| `SkladnikiNormy` | 30 | Po 5 kluczowych pierwiastków dla każdego gatunku wg norm PN-EN |
| `Wytopy` | 42 | Wytopy `W-2026-001` – `W-2026-042` rozłożone na wszystkie 5 pieców i 6 gatunków |
| `Probki` | 41 | 37 wytopów z próbkami (4 wytopy z podwójną próbką piecową/kadziową) + **5 wytopów bez próbki** |
| `WynikiAnalizy` | 205 | Pełny skład 5 pierwiastków dla każdej próbki, w tym **11 pomiarów poza normą** (8 wytopów) |
| `Odlewy` | 70 | Partie odlewów spójne z gatunkiem, uzyskiem (~66% masy wytopu) i statusem kontroli jakości |

---

## Uruchomienie skryptu Pythona (regeneracja bazy `.accdb`)

### Wymagania
- System **Windows** z zainstalowanym **Microsoft Access** lub **Microsoft Access Database Engine (ACE)** (64-bit lub 32-bit zgodny z architekturą Pythona).
- Python 3.10+ oraz środowisko wirtualne z pakietem `pywin32`.

### Kroki uruchomienia (PowerShell)

```powershell
# 1. (Opcjonalnie, jeśli nie istnieje) utworzenie środowiska wirtualnego i instalacja pywin32
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt

# 2. Wygenerowanie i automatyczna weryfikacja pliku Odlewnia_Wytopy.accdb
.\.venv\Scripts\python.exe build_odlewnia_db.py
```

Skrypt usunie poprzednią wersję pliku `Odlewnia_Wytopy.accdb` (jeśli nie jest otwarty w Accessie), zbuduje od nowa cały schemat, wstawi wszystkie rekordy, zapisze 4 kwerendy SQL i wypisze raport weryfikacyjny w konsoli. Można też przekazać własną ścieżkę docelową jako argument:

```powershell
.\.venv\Scripts\python.exe build_odlewnia_db.py "C:\sciezka\Moja_Odlewnia.accdb"
```

---

## Import formularzy i raportów VBA (`Odlewnia_UI.bas`)

Plik `Odlewnia_UI.bas` pozwala jednym uruchomieniem utworzyć w Accessie kompletny interfejs użytkownika:
- formularz główny **`frm_Wytopy_Glowny`** (lista wytopów po lewej, szczegóły z listami rozwijanymi gatunków i pieców, dodawanie/edycja/usuwanie z obsługą błędów integralności referencyjnej, 3 zsynchronizowane podformularze `sfrm_Probki`, `sfrm_WynikiAnalizy`, `sfrm_Odlewy` oraz przyciski podglądu raportów Q1–Q4),
- 4 sformatowane raporty: **`rpt_Q1_Wytopy_Poza_Norma`**, **`rpt_Q2_Suma_Ton_Wg_Gatunku`**, **`rpt_Q3_Srednia_Temp_Na_Piecu`**, **`rpt_Q4_Wytopy_Bez_Probki`**.

### Instrukcja importu w Microsoft Access
1. Otwórz plik `Odlewnia_Wytopy.accdb` w programie **Microsoft Access** (jeśli pojawi się żółty pasek ostrzeżenia zabezpieczeń, kliknij **Włącz zawartość**).
2. Otwórz edytor VBA skrótem **`Alt + F11`**.
3. W menu górnym wybierz **Plik → Importuj plik…** (`Ctrl + M`) i wskaż plik `Odlewnia_UI.bas`.
4. Rozwiń gałąź **Modules** i kliknij dwukrotnie moduł `Odlewnia_UI`.
5. Ustaw kursor wewnątrz procedury `UtworzCalyInterfejsOdlewni` i naciśnij **`F5`** (alternatywnie w oknie *Immediate* `Ctrl + G` wpisz `UtworzCalyInterfejsOdlewni` i naciśnij `Enter`).
6. Po komunikacie potwierdzającym formularz `frm_Wytopy_Glowny` otworzy się automatycznie.

---

## Weryfikacja kwerend raportowych

Wszystkie 4 kwerendy są zapisane bezpośrednio w pliku `Odlewnia_Wytopy.accdb` (w okienku nawigacji MS Access w sekcji **Kwerendy**) w natywnej składni **Access SQL**.

### 1. `Q1_Wytopy_Poza_Norma`
Wyszukuje wszystkie pomiary składu chemicznego wykraczające poza przedział `[min_procent, max_procent]` z tabeli `SkladnikiNormy` (zarówno `Poniżej min`, jak i `Powyżej max`).
- **Oczekiwany wynik:** **11 wierszy** obejmujących **8 wytopów**:
  - `W-2026-004` (`EN-GJL-200`): `C = 3,52%` (powyżej max `3,40%`), `Si = 1,78%` (poniżej min `1,90%`)
  - `W-2026-011` (`EN-GJS-400-15`): `Mg = 0,028%` (poniżej min `0,035%`)
  - `W-2026-014` (`EN-GJS-400-15`): `S = 0,029%` (powyżej max `0,020%`)
  - `W-2026-018` (`L200`): `C = 0,29%` (powyżej max `0,25%`)
  - `W-2026-023` (`EN-GJL-250`): `Mn = 0,51%` (poniżej min `0,60%`)
  - `W-2026-027` (`LH18N9`): `Cr = 16,95%` (poniżej min `17,50%`), `C = 0,09%` (powyżej max `0,07%`)
  - `W-2026-033` (`EN-GJS-500-7`): `Si = 2,74%` (powyżej max `2,60%`)
  - `W-2026-039` (`L200`): `P = 0,044%` (powyżej max `0,035%`), `Mn = 0,43%` (poniżej min `0,50%`)

### 2. `Q2_Suma_Ton_Wg_Gatunku`
Grupuje wytopy według gatunku stopu, zlicza liczbę wytopów oraz sumuje masę w kilogramach i tonach (`SUM(masa_kg) / 1000`).
- **Oczekiwany wynik (6 wierszy, łącznie 225,30 t):**
  - `L200`: 8 wytopów — **67,450 t**
  - `LH18N9`: 6 wytopów — **40,400 t**
  - `EN-GJL-200`: 8 wytopów — **34,300 t**
  - `EN-GJL-250`: 7 wytopów — **34,250 t**
  - `EN-GJS-400-15`: 7 wytopów — **25,150 t**
  - `EN-GJS-500-7`: 6 wytopów — **23,750 t**

### 3. `Q3_Srednia_Temp_Na_Piecu`
Oblicza średnią, minimalną i maksymalną temperaturę spustu (°C) oraz liczbę wytopów dla każdego pieca.
- **Oczekiwany wynik (5 wierszy):**
  - `PIEC-LUK-02` (W remoncie): 5 wytopów — śr. **1622,0 °C** (1602–1635 °C)
  - `PIEC-LUK-01` (Aktywny): 9 wytopów — śr. **1614,8 °C** (1598–1629 °C)
  - `PIEC-IND-02` (Aktywny): 10 wytopów — śr. **1435,5 °C** (1412–1451 °C)
  - `PIEC-IND-01` (Aktywny): 10 wytopów — śr. **1429,2 °C** (1398–1448 °C)
  - `PIEC-IND-03` (Aktywny): 8 wytopów — śr. **1407,9 °C** (1392–1425 °C)

### 4. `Q4_Wytopy_Bez_Probki`
Zwraca wytopy pozbawione wpisu w tabeli `Probki` za pomocą `LEFT JOIN Probki ... WHERE p.id IS NULL`.
- **Oczekiwany wynik (5 wytopów):** `W-2026-042`, `W-2026-037`, `W-2026-028`, `W-2026-019`, `W-2026-009`.

### Dodatkowa weryfikacja w MS Access
- **Relacje:** zakładka **Narzędzia bazy danych → Relacje** (kliknij *Wszystkie relacje*, aby zobaczyć wszystkie 6 powiązań `1 : ∞` z wymuszoną integralnością referencyjną).
- **Walidacja:** próba wpisania ujemnej masy wytopu, temperatury spoza zakresu 1100–1850 °C lub usunięcia pieca posiadającego wytopy zostanie automatycznie zablokowana przez silnik Accessa z komunikatem w języku polskim.