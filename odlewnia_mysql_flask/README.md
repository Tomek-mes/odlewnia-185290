# Odlewnia – wytopy (MySQL + Python Flask)

Kompletny projekt zaliczeniowy obejmujący znormalizowaną bazę danych **MySQL / MariaDB** (kompatybilną z **XAMPP**) oraz aplikację webową w **Pythonie (Flask + PyMySQL + Bootstrap 5)** z czystymi, parametryzowanymi zapytaniami SQL (bez ORM).

---

## Struktura projektu

```text
odlewnia_mysql_flask/
├── app.py                  # Trasy Flaska, walidacja formularzy i zapytania SQL
├── db.py                   # Warstwa połączenia z MySQL (PyMySQL + DictCursor)
├── config.py               # Konfiguracja połączenia (domyślnie XAMPP: root / brak hasła)
├── .env.example            # Przykładowy plik zmiennych środowiskowych
├── requirements.txt        # Zależności Pythona (Flask, PyMySQL, python-dotenv)
├── README.md               # Instrukcja uruchomienia i dokumentacja
├── sql/
│   ├── schema.sql          # Schemat 7 tabel, klucze obce (RI), indeksy i ograniczenia CHECK
│   ├── seed.sql            # Realistyczne dane testowe (42 wytopy, próbki, wyniki, odlewy)
│   └── reports.sql         # 4 skomentowane zapytania raportowe
└── templates/
    ├── base.html           # Szablon bazowy z nawigacją i komunikatami flash (Bootstrap 5 CDN)
    ├── wytopy_list.html    # Lista wytopów z filtrowaniem i podświetleniem niezgodności
    ├── wytop_detail.html   # Szczegóły wytopu (piec, gatunek, próbki, analiza OK/POZA NORMĄ, odlewy)
    ├── wytop_form.html     # Formularz dodawania i edycji wytopu
    ├── probka_form.html    # Formularz dodawania próbki i wyników analizy chemicznej
    ├── reports.html        # Zakładka Raporty (wyniki 4 zapytań z reports.sql na żywo)
    └── db_error.html       # Czytelna strona diagnostyczna przy braku połączenia z MySQL
```

---

## Schemat relacyjny bazy danych (3NF)

```mermaid
erDiagram
    piece ||--o{ wytopy : "realizuje (id_pieca)"
    gatunki_stopow ||--o{ normy_skladu : "definiuje (id_gatunku)"
    gatunki_stopow ||--o{ wytopy : "okresla stop (id_gatunku)"
    wytopy ||--o{ probki : "ma pobrane (id_wytopu)"
    probki ||--o{ wyniki_analizy : "zawiera (id_probki)"
    wytopy ||--o{ odlewy : "daje odlewy (id_wytopu)"

    piece {
        INT id PK
        VARCHAR symbol UK
        VARCHAR nazwa
        VARCHAR typ
        DECIMAL pojemnosc_ton
        ENUM status
    }

    gatunki_stopow {
        INT id PK
        VARCHAR kod_gatunku UK
        VARCHAR nazwa
        TEXT opis
    }

    normy_skladu {
        INT id PK
        INT id_gatunku FK
        VARCHAR pierwiastek
        DECIMAL min_procent
        DECIMAL max_procent
    }

    wytopy {
        INT id PK
        VARCHAR numer_wytopu UK
        INT id_gatunku FK
        INT id_pieca FK
        DATETIME data_wytopu
        DECIMAL masa_ton
        DECIMAL temperatura_spustu
        VARCHAR uwagi
    }

    probki {
        INT id PK
        INT id_wytopu FK
        VARCHAR kod_probki UK
        DATETIME data_pobrania
    }

    wyniki_analizy {
        INT id PK
        INT id_probki FK
        VARCHAR pierwiastek
        DECIMAL zawartosc_procent
    }

    odlewy {
        INT id PK
        INT id_wytopu FK
        VARCHAR nazwa_odlewu
        INT liczba_sztuk
        DECIMAL masa_jednostkowa_kg
    }
```

### Podsumowanie danych testowych (`sql/seed.sql`)
- `piece`: **5** pieców (3 indukcyjne + 2 łukowe EAF, w tym jeden w remoncie)
- `gatunki_stopow`: **6** gatunków (`EN-GJL-200`, `EN-GJL-250`, `EN-GJS-400-15`, `EN-GJS-500-7`, `L200`, `LH18N9`)
- `normy_skladu`: **30** pozycji (po 5 pierwiastków dla każdego gatunku)
- `wytopy`: **42** wytopy (`W-2026-001` – `W-2026-042`)
- `probki`: **41** próbek (37 wytopów z próbkami, w tym 4 z podwójną próbką; **5 wytopów bez próbki**: `W-2026-009`, `W-2026-019`, `W-2026-028`, `W-2026-037`, `W-2026-042`)
- `wyniki_analizy`: **205** wyników analizy chemicznej (w tym **11 wyników poza normą** w **8 wytopach** — zarówno poniżej min, jak i powyżej max)
- `odlewy`: **70** partii odlewów

---

## Instrukcja uruchomienia krok po kroku

### Krok 1: Utworzenie bazy danych w MySQL / XAMPP (phpMyAdmin)

#### Wariant A – phpMyAdmin (XAMPP)
1. Uruchom **XAMPP Control Panel** i włącz moduły **Apache** oraz **MySQL**.
2. Otwórz w przeglądarce `http://localhost/phpmyadmin`.
3. Przejdź do zakładki **Import** (górne menu):
   - Wybierz plik `sql/schema.sql` i kliknij **Importuj** (automatycznie utworzy bazę `odlewnia_wytopy` oraz wszystkie 7 tabel i relacje).
4. Kliknij bazę **`odlewnia_wytopy`** w lewym panelu, ponownie otwórz zakładkę **Import**:
   - Wybierz plik `sql/seed.sql` i kliknij **Importuj** (wstawi wszystkie dane testowe).
5. *(Opcjonalnie)* Aby sprawdzić zapytania ręcznie w phpMyAdmin, otwórz zakładkę **SQL** dla bazy `odlewnia_wytopy` i wklej zapytania z pliku `sql/reports.sql`.

#### Wariant B – wiersz poleceń MySQL (CLI)
```powershell
mysql -u root < sql/schema.sql
mysql -u root odlewnia_wytopy < sql/seed.sql
mysql -u root odlewnia_wytopy < sql/reports.sql
```

### Krok 2: Konfiguracja połączenia (opcjonalna)
Domyślna konfiguracja w `config.py` działa bez zmian dla standardowego XAMPP (`localhost:3306`, użytkownik `root`, puste hasło, baza `odlewnia_wytopy`).
Jeśli używasz innego hasła lub portu, skopiuj `.env.example` jako `.env` i uzupełnij dane:

```powershell
Copy-Item .env.example .env
```

### Krok 3: Instalacja zależności Pythona i uruchomienie Flaska
W katalogu `odlewnia_mysql_flask`:

```powershell
# 1. Utwórz środowisko wirtualne (jeśli jeszcze nie istnieje)
python -m venv .venv

# 2. Zainstaluj wymagane pakiety
.\.venv\Scripts\pip.exe install -r requirements.txt

# 3. Uruchom aplikację webową
.\.venv\Scripts\python.exe app.py
```

Po uruchomieniu otwórz w przeglądarce: **http://127.0.0.1:5000**

---

## Funkcjonalności aplikacji webowej

- **Lista wytopów (`/wytopy`)**: tabela z kartami KPI, filtrowaniem po gatunku, piecu oraz statusie analizy (`poza normą`, `brak próbki`, `w normie`), z wyraźnym podświetleniem wierszy (czerwony dla niezgodności składu, żółty dla braku próbki).
- **Szczegóły wytopu (`/wytopy/<id>`)**: pełne parametry wytopu, dane pieca i gatunku wraz z normami, lista próbek z tabelą analizy chemicznej oznaczającą każdy pierwiastek jako `OK` lub `POZA NORMĄ`, lista odlewów z automatycznym obliczeniem uzysku (%) oraz szybki formularz dodawania partii odlewów.
- **Dodawanie i edycja wytopu (`/wytopy/nowy`, `/wytopy/<id>/edytuj`)**: listy rozwijane dla pieców i gatunków, walidacja po stronie klienta i serwera (unikalny numer wytopu, masa > 0, temperatura 1100–1850 °C), komunikaty `flash`.
- **Dodawanie próbki i wyników analizy (`/wytopy/<id>/probki/dodaj`)**: formularz podpowiada pierwiastki wraz z zakresem normy dla wybranego gatunku i zapisuje próbkę oraz wyniki w jednej transakcji bazodanowej.
- **Raporty (`/raporty`)**: na żywo uruchamia wszystkie 4 zapytania z `sql/reports.sql`:
  1. Wytopy ze składem poza normą (**11 przekroczeń** w **8 wytopach**),
  2. Suma ton stopu wg gatunku (**6 gatunków**, łącznie **225,300 t**),
  3. Średnia temperatura spustu na każdym piecu (**5 pieców**),
  4. Wytopy bez pobranej próbki (**5 wytopów**).
