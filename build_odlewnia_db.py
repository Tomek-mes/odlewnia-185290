#!/usr/bin/env python3
"""
Generator bazy danych Microsoft Access (.accdb) dla projektu:
    "Odlewnia - wytopy"

Skrypt korzysta z silnika Microsoft Access Database Engine (DAO.DBEngine.120)
poprzez bibliotekę pywin32 (win32com.client) i wykonuje automatycznie:
  1. Utworzenie nowego pliku bazy `Odlewnia_Wytopy.accdb` (format ACCDB / ACE 12+).
  2. Zdefiniowanie 7 znormalizowanych tabel z kluczami głównymi, indeksami,
     regułami walidacji i opisami pól.
  3. Utworzenie 6 relacji (kluczy obcych) z wymuszoną integralnością referencyjną.
  4. Zasilenie bazy realistycznymi danymi odlewniczymi (42 wytopy, próbki, wyniki
     analizy spektrometrycznej z celowymi odchyleniami od normy oraz odlewy).
  5. Zapisanie 4 nazwanych kwerend raportowych w natywnej składni Access SQL.
  6. Weryfikację poprawności schematu, liczby rekordów i wyników wszystkich kwerend.

Wymagania (Windows):
  - Microsoft Access lub Microsoft Access Database Engine (ACE 64-bit / 32-bit,
    zgodny z architekturą używanego interpretera Pythona).
  - Pakiet `pywin32` zainstalowany w środowisku wirtualnym `.venv`.
"""

from __future__ import annotations

import datetime as dt
import gc
import sys
from pathlib import Path
from typing import Any

try:
    import pythoncom
    import pywintypes
    import win32com.client
except ImportError as exc:
    raise SystemExit(
        "Brak biblioteki pywin32. Zainstaluj ją w środowisku wirtualnym:\n"
        "  python -m venv .venv\n"
        "  .venv\\Scripts\\pip install pywin32"
    ) from exc


# =============================================================================
# Stałe DAO (Microsoft Office Access Database Engine)
# =============================================================================
DB_LANG_GENERAL = ";LANGID=0x0409;CP=1252;COUNTRY=0"
DB_VERSION_120 = 128          # Format .accdb (Access 2007+)
DB_OPEN_TABLE = 1
DB_OPEN_SNAPSHOT = 4

# Typy pól DAO
DB_LONG = 4
DB_DOUBLE = 7
DB_DATE = 8
DB_TEXT = 10
DB_MEMO = 12

# Atrybuty pól / relacji
DB_AUTO_INCR_FIELD = 16
DB_RELATION_UPDATE_CASCADE = 256  # Wymuszona integralność referencyjna + kaskadowa aktualizacja

OUTPUT_DB_NAME = "Odlewnia_Wytopy.accdb"


# =============================================================================
# Funkcje pomocnicze DAO
# =============================================================================
def set_dao_property(obj: Any, name: str, prop_type: int, value: Any) -> None:
    """Ustawia lub tworzy właściwość DAO (np. Description widoczny w Accessie)."""
    try:
        obj.Properties(name).Value = value
    except pywintypes.com_error:
        prop = obj.CreateProperty(name, prop_type, value)
        obj.Properties.Append(prop)


def add_field(
    tdf: Any,
    name: str,
    field_type: int,
    size: int = 0,
    *,
    auto_incr: bool = False,
    required: bool = True,
    allow_zero_length: bool = False,
    validation_rule: str | None = None,
    validation_text: str | None = None,
    description: str | None = None,
    default_value: str | None = None,
    descriptions_out: dict[str, str] | None = None,
) -> Any:
    """Dodaje pole do obiektu DAO TableDef wraz z metadanymi i walidacją."""
    fld = tdf.CreateField(name, field_type, size) if size else tdf.CreateField(name, field_type)
    if auto_incr:
        fld.Attributes = fld.Attributes | DB_AUTO_INCR_FIELD
    else:
        fld.Required = required
        if field_type in (DB_TEXT, DB_MEMO):
            fld.AllowZeroLength = allow_zero_length
    if validation_rule:
        fld.ValidationRule = validation_rule
    if validation_text:
        fld.ValidationText = validation_text
    if default_value is not None:
        fld.DefaultValue = default_value

    tdf.Fields.Append(fld)

    # Opisy pól (właściwość niestandardowa DAO) dopisujemy po dołączeniu tabeli do db.TableDefs
    if description and descriptions_out is not None:
        descriptions_out[name] = description
    return fld


def finalize_table(
    db: Any,
    tdf: Any,
    table_description: str,
    field_descriptions: dict[str, str],
) -> None:
    """Dołącza tabelę do bazy i dopisuje opisy tabeli oraz pól widoczne w MS Access."""
    tname = tdf.Name
    db.TableDefs.Append(tdf)
    saved_tdf = db.TableDefs(tname)
    set_dao_property(saved_tdf, "Description", DB_TEXT, table_description)
    for col_name, desc in field_descriptions.items():
        set_dao_property(saved_tdf.Fields(col_name), "Description", DB_TEXT, desc)


def add_index(
    tdf: Any,
    index_name: str,
    field_names: list[str],
    *,
    primary: bool = False,
    unique: bool = False,
) -> None:
    """Tworzy indeks (klucz główny, unikalny lub wyszukiwania) w DAO TableDef."""
    idx = tdf.CreateIndex(index_name)
    idx.Primary = primary
    idx.Unique = unique or primary
    for col in field_names:
        idx.Fields.Append(idx.CreateField(col))
    tdf.Indexes.Append(idx)


def add_relation(
    db: Any,
    rel_name: str,
    parent_table: str,
    parent_field: str,
    child_table: str,
    child_field: str,
    attributes: int = DB_RELATION_UPDATE_CASCADE,
) -> None:
    """Tworzy relację 1:N z wymuszoną integralnością referencyjną."""
    rel = db.CreateRelation(rel_name, parent_table, child_table, attributes)
    fld = rel.CreateField(parent_field)
    fld.ForeignName = child_field
    rel.Fields.Append(fld)
    db.Relations.Append(rel)


def insert_row(rs: Any, values: dict[str, Any]) -> int:
    """Wstawia rekord do otwartego DAO Recordset i zwraca wygenerowany AutoNumber id."""
    rs.AddNew()
    for col, val in values.items():
        if val is None:
            continue
        if isinstance(val, dt.datetime):
            rs.Fields(col).Value = pywintypes.Time(val.replace(tzinfo=dt.timezone.utc))
        else:
            rs.Fields(col).Value = val
    rs.Update()
    rs.Bookmark = rs.LastModified
    return int(rs.Fields("id").Value)


# =============================================================================
# 1. Definicja schematu (7 tabel + 6 relacji)
# =============================================================================
def create_schema(db: Any) -> None:
    """Tworzy wszystkie tabele, indeksy, reguły walidacji i relacje."""

    # --- Tabela 1: Piece ---
    t_piece = db.CreateTableDef("Piece")
    d_piece: dict[str, str] = {}
    add_field(t_piece, "id", DB_LONG, auto_incr=True, description="Identyfikator pieca (PK)", descriptions_out=d_piece)
    add_field(t_piece, "symbol", DB_TEXT, 30, description="Unikalny symbol pieca (np. PIEC-IND-01)", descriptions_out=d_piece)
    add_field(t_piece, "nazwa", DB_TEXT, 100, description="Pełna nazwa pieca topielnego", descriptions_out=d_piece)
    add_field(t_piece, "typ", DB_TEXT, 60, description="Typ technologiczny pieca (indukcyjny, łukowy itp.)", descriptions_out=d_piece)
    add_field(
        t_piece,
        "pojemnosc_ton",
        DB_DOUBLE,
        validation_rule="> 0",
        validation_text="Pojemność pieca musi być większa od 0 ton.",
        description="Nominalna pojemność wsadu [t]",
        descriptions_out=d_piece,
    )
    add_field(
        t_piece,
        "status",
        DB_TEXT,
        30,
        default_value='"Aktywny"',
        validation_rule='"Aktywny" Or "W remoncie" Or "Rezerwowy" Or "Wyłączony"',
        validation_text="Dozwolone statusy: Aktywny, W remoncie, Rezerwowy, Wyłączony.",
        description="Bieżący status eksploatacyjny pieca",
        descriptions_out=d_piece,
    )
    add_index(t_piece, "PK_Piece", ["id"], primary=True)
    add_index(t_piece, "UQ_Piece_Symbol", ["symbol"], unique=True)
    finalize_table(db, t_piece, "Słownik pieców topielnych w odlewni", d_piece)

    # --- Tabela 2: GatunkiStopow ---
    t_gatunki = db.CreateTableDef("GatunkiStopow")
    d_gatunki: dict[str, str] = {}
    add_field(t_gatunki, "id", DB_LONG, auto_incr=True, description="Identyfikator gatunku stopu (PK)", descriptions_out=d_gatunki)
    add_field(t_gatunki, "kod_gatunku", DB_TEXT, 30, description="Normowy kod gatunku (np. EN-GJL-200, L200)", descriptions_out=d_gatunki)
    add_field(t_gatunki, "nazwa", DB_TEXT, 100, description="Nazwa gatunku stopu", descriptions_out=d_gatunki)
    add_field(t_gatunki, "opis", DB_MEMO, required=False, allow_zero_length=True, description="Opis techniczny, norma i zastosowanie", descriptions_out=d_gatunki)
    add_index(t_gatunki, "PK_GatunkiStopow", ["id"], primary=True)
    add_index(t_gatunki, "UQ_Gatunki_Kod", ["kod_gatunku"], unique=True)
    finalize_table(db, t_gatunki, "Słownik gatunków wytapianych stopów (żeliwa, staliwa)", d_gatunki)

    # --- Tabela 3: SkladnikiNormy ---
    t_normy = db.CreateTableDef("SkladnikiNormy")
    d_normy: dict[str, str] = {}
    add_field(t_normy, "id", DB_LONG, auto_incr=True, description="Identyfikator pozycji normy (PK)", descriptions_out=d_normy)
    add_field(t_normy, "id_gatunku", DB_LONG, description="Klucz obcy do GatunkiStopow", descriptions_out=d_normy)
    add_field(t_normy, "pierwiastek", DB_TEXT, 10, description="Symbol pierwiastka chemicznego (C, Si, Mn, Cr, ...)", descriptions_out=d_normy)
    add_field(
        t_normy,
        "min_procent",
        DB_DOUBLE,
        validation_rule=">= 0 And <= 100",
        validation_text="Minimalna zawartość musi mieścić się w przedziale 0..100%.",
        description="Dolna granica normy zawartości [% wag.]",
        descriptions_out=d_normy,
    )
    add_field(
        t_normy,
        "max_procent",
        DB_DOUBLE,
        validation_rule=">= 0 And <= 100",
        validation_text="Maksymalna zawartość musi mieścić się w przedziale 0..100%.",
        description="Górna granica normy zawartości [% wag.]",
        descriptions_out=d_normy,
    )
    t_normy.ValidationRule = "[max_procent] >= [min_procent]"
    t_normy.ValidationText = "Wartość max_procent nie może być mniejsza niż min_procent."
    add_index(t_normy, "PK_SkladnikiNormy", ["id"], primary=True)
    add_index(t_normy, "UQ_Norma_Gatunek_Pierwiastek", ["id_gatunku", "pierwiastek"], unique=True)
    finalize_table(db, t_normy, "Wymagane przedziały składu chemicznego dla gatunków stopów", d_normy)

    # --- Tabela 4: Wytopy (tabela główna) ---
    t_wytopy = db.CreateTableDef("Wytopy")
    d_wytopy: dict[str, str] = {}
    add_field(t_wytopy, "id", DB_LONG, auto_incr=True, description="Identyfikator wytopu (PK)", descriptions_out=d_wytopy)
    add_field(t_wytopy, "numer_wytopu", DB_TEXT, 30, description="Unikalny numer produkcyjny wytopu (np. W-2026-001)", descriptions_out=d_wytopy)
    add_field(t_wytopy, "id_gatunku", DB_LONG, description="Klucz obcy do GatunkiStopow", descriptions_out=d_wytopy)
    add_field(t_wytopy, "id_pieca", DB_LONG, description="Klucz obcy do Piece", descriptions_out=d_wytopy)
    add_field(t_wytopy, "data_wytopu", DB_DATE, description="Data i godzina spustu wytopu", descriptions_out=d_wytopy)
    add_field(
        t_wytopy,
        "masa_kg",
        DB_DOUBLE,
        validation_rule="> 0",
        validation_text="Masa wytopu w kilogramach musi być większa od zera.",
        description="Masa ciekłego metalu z wytopu [kg]",
        descriptions_out=d_wytopy,
    )
    add_field(
        t_wytopy,
        "temperatura_spustu",
        DB_DOUBLE,
        validation_rule=">= 1100 And <= 1850",
        validation_text="Temperatura spustu musi mieścić się w przedziale 1100..1850 °C.",
        description="Zmierzona temperatura spustu metalu [°C]",
        descriptions_out=d_wytopy,
    )
    add_field(t_wytopy, "uwagi", DB_TEXT, 255, required=False, allow_zero_length=True, description="Uwagi technologiczne mistrza zmiany", descriptions_out=d_wytopy)
    add_index(t_wytopy, "PK_Wytopy", ["id"], primary=True)
    add_index(t_wytopy, "UQ_Wytopy_Numer", ["numer_wytopu"], unique=True)
    add_index(t_wytopy, "IX_Wytopy_Data", ["data_wytopu"])
    finalize_table(db, t_wytopy, "Tabela główna rejestrująca przeprowadzone wytopy stopów", d_wytopy)

    # --- Tabela 5: Probki ---
    t_probki = db.CreateTableDef("Probki")
    d_probki: dict[str, str] = {}
    add_field(t_probki, "id", DB_LONG, auto_incr=True, description="Identyfikator próbki (PK)", descriptions_out=d_probki)
    add_field(t_probki, "id_wytopu", DB_LONG, description="Klucz obcy do Wytopy", descriptions_out=d_probki)
    add_field(t_probki, "data_pobrania", DB_DATE, description="Data i godzina pobrania próbki", descriptions_out=d_probki)
    add_field(t_probki, "kod_probki", DB_TEXT, 40, description="Unikalny kod laboratoryjny próbki", descriptions_out=d_probki)
    add_field(
        t_probki,
        "typ_probki",
        DB_TEXT,
        40,
        default_value='"Końcowa kadziowa"',
        description="Etap pobrania (Piecowa kontrolna / Końcowa kadziowa)",
        descriptions_out=d_probki,
    )
    add_index(t_probki, "PK_Probki", ["id"], primary=True)
    add_index(t_probki, "UQ_Probki_Kod", ["kod_probki"], unique=True)
    finalize_table(db, t_probki, "Próbki pobrane z wytopów do badań spektrometrycznych", d_probki)

    # --- Tabela 6: WynikiAnalizy ---
    t_wyniki = db.CreateTableDef("WynikiAnalizy")
    d_wyniki: dict[str, str] = {}
    add_field(t_wyniki, "id", DB_LONG, auto_incr=True, description="Identyfikator wyniku pomiaru (PK)", descriptions_out=d_wyniki)
    add_field(t_wyniki, "id_probki", DB_LONG, description="Klucz obcy do Probki", descriptions_out=d_wyniki)
    add_field(t_wyniki, "pierwiastek", DB_TEXT, 10, description="Symbol badanego pierwiastka (C, Si, Mn, ...)", descriptions_out=d_wyniki)
    add_field(
        t_wyniki,
        "zawartosc_procent",
        DB_DOUBLE,
        validation_rule=">= 0 And <= 100",
        validation_text="Zawartość pierwiastka musi mieścić się w przedziale 0..100%.",
        description="Zmierzona zawartość pierwiastka [% wag.]",
        descriptions_out=d_wyniki,
    )
    add_index(t_wyniki, "PK_WynikiAnalizy", ["id"], primary=True)
    add_index(t_wyniki, "UQ_Wynik_Probka_Pierwiastek", ["id_probki", "pierwiastek"], unique=True)
    finalize_table(db, t_wyniki, "Wyniki laboratoryjnej analizy składu chemicznego próbek", d_wyniki)

    # --- Tabela 7: Odlewy ---
    t_odlewy = db.CreateTableDef("Odlewy")
    d_odlewy: dict[str, str] = {}
    add_field(t_odlewy, "id", DB_LONG, auto_incr=True, description="Identyfikator partii odlewów (PK)", descriptions_out=d_odlewy)
    add_field(t_odlewy, "id_wytopu", DB_LONG, description="Klucz obcy do Wytopy", descriptions_out=d_odlewy)
    add_field(t_odlewy, "nazwa_odlewu", DB_TEXT, 120, description="Nazwa / oznaczenie odlewu", descriptions_out=d_odlewy)
    add_field(
        t_odlewy,
        "liczba_sztuk",
        DB_LONG,
        validation_rule="> 0",
        validation_text="Liczba sztuk odlewów musi być większa od zera.",
        description="Liczba odlanych sztuk [szt.]",
        descriptions_out=d_odlewy,
    )
    add_field(
        t_odlewy,
        "masa_jednostkowa_kg",
        DB_DOUBLE,
        validation_rule="> 0",
        validation_text="Masa jednostkowa odlewu musi być większa od zera.",
        description="Masa jednego surowego odlewu [kg]",
        descriptions_out=d_odlewy,
    )
    add_field(
        t_odlewy,
        "status_kontroli",
        DB_TEXT,
        30,
        default_value='"Zatwierdzony"',
        validation_rule='"Zatwierdzony" Or "Warunkowo dopuszczony" Or "Brak (odrzut)" Or "W kontroli"',
        validation_text="Dozwolone statusy: Zatwierdzony, Warunkowo dopuszczony, Brak (odrzut), W kontroli.",
        description="Decyzja działu kontroli jakości",
        descriptions_out=d_odlewy,
    )
    add_index(t_odlewy, "PK_Odlewy", ["id"], primary=True)
    finalize_table(db, t_odlewy, "Odlewy wykonane z poszczególnych wytopów", d_odlewy)

    # --- Relacje z wymuszoną integralnością referencyjną ---
    add_relation(db, "FK_SkladnikiNormy_Gatunki", "GatunkiStopow", "id", "SkladnikiNormy", "id_gatunku")
    add_relation(db, "FK_Wytopy_Gatunki", "GatunkiStopow", "id", "Wytopy", "id_gatunku")
    add_relation(db, "FK_Wytopy_Piece", "Piece", "id", "Wytopy", "id_pieca")
    add_relation(db, "FK_Probki_Wytopy", "Wytopy", "id", "Probki", "id_wytopu")
    add_relation(db, "FK_WynikiAnalizy_Probki", "Probki", "id", "WynikiAnalizy", "id_probki")
    add_relation(db, "FK_Odlewy_Wytopy", "Wytopy", "id", "Odlewy", "id_wytopu")


# =============================================================================
# 2. Realistyczne dane testowe (seed)
# =============================================================================
PIECE_DATA = [
    ("PIEC-IND-01", "Piec indukcyjny tyglowy #1", "Indukcyjny średniej częstotliwości", 3.5, "Aktywny"),
    ("PIEC-IND-02", "Piec indukcyjny tyglowy #2", "Indukcyjny średniej częstotliwości", 5.0, "Aktywny"),
    ("PIEC-IND-03", "Piec indukcyjny kanałowy #3", "Indukcyjny sieciowy", 6.0, "Aktywny"),
    ("PIEC-LUK-01", "Piec łukowy elektryczny #1", "Łukowy elektryczny (EAF)", 10.0, "Aktywny"),
    ("PIEC-LUK-02", "Piec łukowy elektryczny #2", "Łukowy elektryczny (EAF)", 8.0, "W remoncie"),
]

GATUNKI_DATA = [
    (
        "EN-GJL-200",
        "Żeliwo szare płatkowe EN-GJL-200",
        "Żeliwo z grafitem płatkowym wg PN-EN 1561 (Rm >= 200 MPa). Korpusy pomp, obudowy przekładni, pokrywy. Temp. spustu: 1380-1430 °C.",
    ),
    (
        "EN-GJL-250",
        "Żeliwo szare płatkowe EN-GJL-250",
        "Żeliwo szare o podwyższonej wytrzymałości wg PN-EN 1561 (Rm >= 250 MPa). Tarcze hamulcowe, korpusy obrabiarek. Temp. spustu: 1390-1440 °C.",
    ),
    (
        "EN-GJS-400-15",
        "Żeliwo sferoidalne EN-GJS-400-15",
        "Żeliwo z grafitem kulkowym ferrytyczne wg PN-EN 1563 (Rm >= 400 MPa, A >= 15%). Piasty, armatura wodociągowa. Temp. spustu: 1410-1460 °C.",
    ),
    (
        "EN-GJS-500-7",
        "Żeliwo sferoidalne EN-GJS-500-7",
        "Żeliwo z grafitem kulkowym ferrytyczno-perlityczne wg PN-EN 1563 (Rm >= 500 MPa, A >= 7%). Wsporniki ciężkie, wały. Temp. spustu: 1410-1460 °C.",
    ),
    (
        "L200",
        "Staliwo węglowe konstrukcyjne L200",
        "Staliwo niestopowe konstrukcyjne (odpowiednik GE200 wg PN-EN 10293). Koła zębate, zawory wysokociśnieniowe. Temp. spustu: 1580-1630 °C.",
    ),
    (
        "LH18N9",
        "Staliwo odporne na korozję LH18N9",
        "Staliwo austenityczne chromowo-niklowe (odpowiednik GX5CrNi19-10). Wirniki pomp chemicznych, armatura kwasoodporna. Temp. spustu: 1590-1640 °C.",
    ),
]

# Normy składu chemicznego [% wag.]: gatunek -> lista (pierwiastek, min, max, nominal)
NORMY_DATA: dict[str, list[tuple[str, float, float, float]]] = {
    "EN-GJL-200": [
        ("C", 3.10, 3.40, 3.25),
        ("Si", 1.90, 2.30, 2.10),
        ("Mn", 0.50, 0.80, 0.65),
        ("P", 0.00, 0.20, 0.09),
        ("S", 0.00, 0.12, 0.06),
    ],
    "EN-GJL-250": [
        ("C", 3.00, 3.25, 3.12),
        ("Si", 1.70, 2.10, 1.90),
        ("Mn", 0.60, 0.90, 0.75),
        ("P", 0.00, 0.15, 0.07),
        ("S", 0.00, 0.12, 0.05),
    ],
    "EN-GJS-400-15": [
        ("C", 3.50, 3.80, 3.65),
        ("Si", 2.20, 2.70, 2.45),
        ("Mn", 0.10, 0.35, 0.22),
        ("Mg", 0.035, 0.060, 0.046),
        ("S", 0.00, 0.020, 0.011),
    ],
    "EN-GJS-500-7": [
        ("C", 3.45, 3.75, 3.60),
        ("Si", 2.10, 2.60, 2.35),
        ("Mn", 0.25, 0.55, 0.40),
        ("Mg", 0.035, 0.060, 0.048),
        ("S", 0.00, 0.020, 0.012),
    ],
    "L200": [
        ("C", 0.15, 0.25, 0.20),
        ("Si", 0.25, 0.55, 0.40),
        ("Mn", 0.50, 0.90, 0.70),
        ("P", 0.00, 0.035, 0.018),
        ("S", 0.00, 0.035, 0.016),
    ],
    "LH18N9": [
        ("C", 0.00, 0.07, 0.045),
        ("Si", 0.20, 1.50, 0.85),
        ("Mn", 0.50, 1.50, 1.05),
        ("Cr", 17.50, 20.00, 18.80),
        ("Ni", 8.50, 11.00, 9.60),
    ],
}

# 42 deterministyczne wytopy:
# (numer, kod_gatunku, symbol_pieca, data_iso, masa_kg, temp_C, uwagi)
WYTOPY_DATA = [
    ("W-2026-001", "EN-GJL-200",    "PIEC-IND-01", "2026-10-05 07:45", 2850.0, 1405.0, "Wytop stabilny, wsad stalowy + surówka"),
    ("W-2026-002", "EN-GJL-250",    "PIEC-IND-02", "2026-10-05 10:30", 4400.0, 1422.0, "Modyfikacja FeSi75 na strudze"),
    ("W-2026-003", "L200",          "PIEC-LUK-01", "2026-10-05 13:15", 8200.0, 1608.0, "Odtlenianie Al + FeMn w kadzi"),
    ("W-2026-004", "EN-GJL-200",    "PIEC-IND-03", "2026-10-06 08:20", 5100.0, 1392.0, "Nadmiar nawęglacza, niedobór FeSi - skład poza normą"),
    ("W-2026-005", "EN-GJS-400-15", "PIEC-IND-01", "2026-10-06 11:40", 3100.0, 1438.0, "Sferoidyzacja metodą sandwich (FeSiMg)"),
    ("W-2026-006", "LH18N9",        "PIEC-LUK-02", "2026-10-06 15:10", 6400.0, 1624.0, "Przedmuch argonem przez kształtkę porowatą"),
    ("W-2026-007", "EN-GJS-500-7",  "PIEC-IND-02", "2026-10-07 08:00", 4650.0, 1444.0, "Kontrola temperatury pirometrem zanurzeniowym"),
    ("W-2026-008", "EN-GJL-250",    "PIEC-IND-03", "2026-10-07 12:30", 5450.0, 1416.0, "Przebieg bez zakłóceń"),
    ("W-2026-009", "EN-GJL-200",    "PIEC-IND-01", "2026-10-08 07:50", 2600.0, 1398.0, "Awaria spektrometru - nie pobrano próbki"),
    ("W-2026-010", "L200",          "PIEC-LUK-01", "2026-10-08 11:20", 8750.0, 1615.0, "Standardowy wytop na odlewy zaworowe"),
    ("W-2026-011", "EN-GJS-400-15", "PIEC-IND-02", "2026-10-09 08:15", 4200.0, 1446.0, "Słaba reakcja sferoidyzacji - zaniżony Mg"),
    ("W-2026-012", "LH18N9",        "PIEC-LUK-02", "2026-10-09 13:45", 6800.0, 1631.0, "Wytop wysokostopowy przed planowanym postojem"),
    ("W-2026-013", "EN-GJL-200",    "PIEC-IND-03", "2026-10-12 07:30", 5300.0, 1408.0, "Praca ciągła na zmianie I"),
    ("W-2026-014", "EN-GJS-400-15", "PIEC-IND-01", "2026-10-12 11:10", 2950.0, 1435.0, "Zanieczyszczony złom obiegowy - podwyższona siarka"),
    ("W-2026-015", "EN-GJS-500-7",  "PIEC-IND-02", "2026-10-13 08:40", 4700.0, 1449.0, "Wytop na wsporniki łożyskowe"),
    ("W-2026-016", "L200",          "PIEC-LUK-02", "2026-10-13 14:00", 7100.0, 1602.0, "Spust do kadzi zatyczkowej"),
    ("W-2026-017", "EN-GJL-250",    "PIEC-IND-03", "2026-10-14 09:05", 5600.0, 1425.0, "Dobre parametry ciekłości"),
    ("W-2026-018", "L200",          "PIEC-LUK-01", "2026-10-14 14:20", 9100.0, 1621.0, "Przekroczony węgiel po nawęglaniu końcowym"),
    ("W-2026-019", "EN-GJL-250",    "PIEC-IND-02", "2026-10-15 08:10", 3900.0, 1412.0, "Wytop technologiczny po wymianie wymurówki - brak próbki"),
    ("W-2026-020", "EN-GJS-500-7",  "PIEC-IND-01", "2026-10-15 12:00", 3200.0, 1442.0, "Pobrano próbkę piecową i końcową"),
    ("W-2026-021", "LH18N9",        "PIEC-LUK-02", "2026-10-16 09:30", 6250.0, 1618.0, "Skład w normie, odlewy do przemysłu chemicznego"),
    ("W-2026-022", "EN-GJL-200",    "PIEC-IND-03", "2026-10-19 07:40", 5200.0, 1401.0, "Wsad z udziałem 35% złomu własnego"),
    ("W-2026-023", "EN-GJL-250",    "PIEC-IND-02", "2026-10-19 11:35", 4550.0, 1429.0, "Niedobór manganu - nie dodano pełnej porcji FeMn"),
    ("W-2026-024", "EN-GJS-400-15", "PIEC-IND-01", "2026-10-20 08:25", 3050.0, 1439.0, "Wytop poprawny, 100% sferoidalności"),
    ("W-2026-025", "L200",          "PIEC-LUK-01", "2026-10-20 13:50", 8500.0, 1612.0, "Spust na linię ciężkich odlewów"),
    ("W-2026-026", "EN-GJS-500-7",  "PIEC-IND-02", "2026-10-21 08:50", 4800.0, 1451.0, "Dwie próbki kontrolne - wyniki stabilne"),
    ("W-2026-027", "LH18N9",        "PIEC-LUK-02", "2026-10-21 15:00", 5900.0, 1635.0, "Ostatni wytop przed remontem pieca - ubytek Cr i wzrost C"),
    ("W-2026-028", "L200",          "PIEC-LUK-01", "2026-10-22 10:15", 7900.0, 1598.0, "Brak rejestracji próbki z powodu awarii czytnika kodów"),
    ("W-2026-029", "EN-GJL-200",    "PIEC-IND-01", "2026-10-23 07:55", 2900.0, 1409.0, "Standardowa produkcja korpusów pomp"),
    ("W-2026-030", "EN-GJL-250",    "PIEC-IND-03", "2026-10-26 08:30", 5750.0, 1421.0, "Wytop dla serii tarcz hamulcowych"),
    ("W-2026-031", "EN-GJS-400-15", "PIEC-IND-02", "2026-10-26 12:15", 4350.0, 1441.0, "Korekta krzemu przed spustem, pobrano 2 próbki"),
    ("W-2026-032", "LH18N9",        "PIEC-LUK-01", "2026-10-27 10:40", 7400.0, 1627.0, "Przeniesienie produkcji LH18N9 na PIEC-LUK-01"),
    ("W-2026-033", "EN-GJS-500-7",  "PIEC-IND-01", "2026-10-28 08:10", 3150.0, 1445.0, "Przekroczony krzem po nadmiernym modyfikowaniu"),
    ("W-2026-034", "EN-GJL-200",    "PIEC-IND-03", "2026-10-28 13:05", 5400.0, 1397.0, "Wytop ekonomiczny na korpusy żeliwne"),
    ("W-2026-035", "L200",          "PIEC-LUK-01", "2026-10-29 11:30", 9300.0, 1618.0, "Pełny wsad, 2 próbki spektrometryczne"),
    ("W-2026-036", "EN-GJS-400-15", "PIEC-IND-02", "2026-10-30 08:45", 4500.0, 1437.0, "Wytop poprawny, wysoka czystość metalurgiczna"),
    ("W-2026-037", "EN-GJL-200",    "PIEC-IND-03", "2026-11-02 07:35", 4950.0, 1403.0, "Próbka uszkodzona przy transporcie - nie zbadano"),
    ("W-2026-038", "EN-GJS-500-7",  "PIEC-IND-01", "2026-11-02 11:25", 3250.0, 1448.0, "Kontrola mikrostruktury pozytywna"),
    ("W-2026-039", "L200",          "PIEC-LUK-01", "2026-11-03 13:10", 8600.0, 1605.0, "Podwyższony fosfor i obniżony mangan w partii złomu"),
    ("W-2026-040", "LH18N9",        "PIEC-LUK-01", "2026-11-04 10:00", 7650.0, 1629.0, "Wytop na wirniki pomp przemysłowych"),
    ("W-2026-041", "EN-GJL-250",    "PIEC-IND-02", "2026-11-05 08:20", 4600.0, 1424.0, "Temperatura i skład zgodne z kartą technologiczną"),
    ("W-2026-042", "EN-GJS-400-15", "PIEC-IND-01", "2026-11-05 14:15", 3000.0, 1433.0, "Wytop świeżo zlany - oczekuje na pobranie próbki"),
]

# Wytopy celowo pozbawione próbek (do kwerendy Q4_Wytopy_Bez_Probki)
HEATS_WITHOUT_SAMPLE = {
    "W-2026-009",
    "W-2026-019",
    "W-2026-028",
    "W-2026-037",
    "W-2026-042",
}

# Wytopy z 2 próbkami (piecowa kontrolna + końcowa kadziowa)
HEATS_WITH_TWO_SAMPLES = {
    "W-2026-020",
    "W-2026-026",
    "W-2026-031",
    "W-2026-035",
}

# Celowe odchylenia poza normą (poniżej min oraz powyżej max) do Q1_Wytopy_Poza_Norma
OUT_OF_SPEC_OVERRIDES: dict[str, dict[str, float]] = {
    "W-2026-004": {"C": 3.52, "Si": 1.78},      # EN-GJL-200: C > 3.40, Si < 1.90
    "W-2026-011": {"Mg": 0.028},                # EN-GJS-400-15: Mg < 0.035
    "W-2026-014": {"S": 0.029},                 # EN-GJS-400-15: S > 0.020
    "W-2026-018": {"C": 0.29},                  # L200: C > 0.25
    "W-2026-023": {"Mn": 0.51},                 # EN-GJL-250: Mn < 0.60
    "W-2026-027": {"Cr": 16.95, "C": 0.09},     # LH18N9: Cr < 17.50, C > 0.07
    "W-2026-033": {"Si": 2.74},                 # EN-GJS-500-7: Si > 2.60
    "W-2026-039": {"P": 0.044, "Mn": 0.43},     # L200: P > 0.035, Mn < 0.50
}

# Szablony odlewów przypisanych do gatunków: gatunek -> lista (nazwa, masa_jednostkowa_kg)
ODLEWY_CATALOG: dict[str, list[tuple[str, float]]] = {
    "EN-GJL-200": [
        ("Korpus pompy odśrodkowej DN150", 82.5),
        ("Obudowa przekładni ślimakowej P-40", 64.0),
        ("Pokrywa łożyskowa żeliwna typ K2", 28.5),
    ],
    "EN-GJL-250": [
        ("Tarcza hamulcowa przemysłowa Ø420", 46.0),
        ("Korpus wrzeciennika tokarki CNC", 215.0),
        ("Bęben hamulcowy ciężki BH-380", 74.0),
    ],
    "EN-GJS-400-15": [
        ("Piasta koła napędowego PK-120", 52.0),
        ("Korpus zasuwy wodociągowej DN200", 95.0),
        ("Króciec kołnierzowy wysokociśnieniowy", 34.5),
    ],
    "EN-GJS-500-7": [
        ("Wspornik łożyskowy ciężki WL-80", 68.0),
        ("Koło przekładniowe surowe Z42", 112.0),
        ("Dźwignia wahacza prasy hydraulicznej", 88.0),
    ],
    "L200": [
        ("Obudowa zaworu wysokociśnieniowego PN100", 240.0),
        ("Koło zębate surowe moduł M12 Z54", 310.0),
        ("Szczęka kruszarki kamieni typ SK-60", 185.0),
    ],
    "LH18N9": [
        ("Wirnik pompy chemicznej WP-90", 76.0),
        ("Korpus zaworu kwasoodpornego DN125", 132.0),
        ("Mieszadło reaktora przemysłowego MR-4", 158.0),
    ],
}


def deterministic_in_spec_value(min_v: float, max_v: float, nominal: float, heat_idx: int, elem_idx: int) -> float:
    """Generuje realistyczną wartość w normie z niewielkim rozrzutem procesowym."""
    span = max_v - min_v
    # Deterministyczny czynnik z zakresu [-0.28, +0.28] szerokości tolerancji
    phase = ((heat_idx * 7 + elem_idx * 13) % 11) - 5  # -5 .. +5
    offset = (phase / 5.0) * 0.28 * span
    val = nominal + offset
    margin = span * 0.08
    val = max(min_v + margin, min(max_v - margin, val))
    decimals = 3 if max_v < 0.25 else 2
    return round(val, decimals)


def seed_database(db: Any) -> None:
    """Wstawia pełny, spójny zestaw danych testowych do wszystkich 7 tabel."""
    piece_ids: dict[str, int] = {}
    gatunki_ids: dict[str, int] = {}

    # 1. Piece
    rs_piece = db.OpenRecordset("Piece", DB_OPEN_TABLE)
    try:
        for symbol, nazwa, typ, pojemnosc, status in PIECE_DATA:
            piece_ids[symbol] = insert_row(
                rs_piece,
                {
                    "symbol": symbol,
                    "nazwa": nazwa,
                    "typ": typ,
                    "pojemnosc_ton": pojemnosc,
                    "status": status,
                },
            )
    finally:
        rs_piece.Close()

    # 2. GatunkiStopow
    rs_gatunki = db.OpenRecordset("GatunkiStopow", DB_OPEN_TABLE)
    try:
        for kod, nazwa, opis in GATUNKI_DATA:
            gatunki_ids[kod] = insert_row(
                rs_gatunki,
                {"kod_gatunku": kod, "nazwa": nazwa, "opis": opis},
            )
    finally:
        rs_gatunki.Close()

    # 3. SkladnikiNormy
    rs_normy = db.OpenRecordset("SkladnikiNormy", DB_OPEN_TABLE)
    try:
        for kod_gatunku, skladniki in NORMY_DATA.items():
            id_gat = gatunki_ids[kod_gatunku]
            for pierwiastek, min_p, max_p, _nom in skladniki:
                insert_row(
                    rs_normy,
                    {
                        "id_gatunku": id_gat,
                        "pierwiastek": pierwiastek,
                        "min_procent": min_p,
                        "max_procent": max_p,
                    },
                )
    finally:
        rs_normy.Close()

    # 4. Wytopy + 5. Probki + 6. WynikiAnalizy + 7. Odlewy
    rs_wytopy = db.OpenRecordset("Wytopy", DB_OPEN_TABLE)
    rs_probki = db.OpenRecordset("Probki", DB_OPEN_TABLE)
    rs_wyniki = db.OpenRecordset("WynikiAnalizy", DB_OPEN_TABLE)
    rs_odlewy = db.OpenRecordset("Odlewy", DB_OPEN_TABLE)

    try:
        for idx, (numer, kod_gat, sym_pieca, data_str, masa_kg, temp_c, uwagi) in enumerate(WYTOPY_DATA, start=1):
            data_wytopu = dt.datetime.strptime(data_str, "%Y-%m-%d %H:%M")
            wytop_id = insert_row(
                rs_wytopy,
                {
                    "numer_wytopu": numer,
                    "id_gatunku": gatunki_ids[kod_gat],
                    "id_pieca": piece_ids[sym_pieca],
                    "data_wytopu": data_wytopu,
                    "masa_kg": masa_kg,
                    "temperatura_spustu": temp_c,
                    "uwagi": uwagi,
                },
            )

            # Próbki i wyniki analizy (z wyłączeniem wytopów z HEATS_WITHOUT_SAMPLE)
            if numer not in HEATS_WITHOUT_SAMPLE:
                sample_specs = [("A", -18, "Końcowa kadziowa")]
                if numer in HEATS_WITH_TWO_SAMPLES:
                    sample_specs = [
                        ("A", -35, "Piecowa kontrolna"),
                        ("B", -10, "Końcowa kadziowa"),
                    ]

                overrides = OUT_OF_SPEC_OVERRIDES.get(numer, {})
                for sample_pos, (suffix, offset_min, typ_probki) in enumerate(sample_specs):
                    kod_probki = f"PR-{numer[2:]}-{suffix}"
                    probka_id = insert_row(
                        rs_probki,
                        {
                            "id_wytopu": wytop_id,
                            "data_pobrania": data_wytopu + dt.timedelta(minutes=offset_min),
                            "kod_probki": kod_probki,
                            "typ_probki": typ_probki,
                        },
                    )

                    for elem_idx, (pierwiastek, min_p, max_p, nominal) in enumerate(NORMY_DATA[kod_gat], start=1):
                        if pierwiastek in overrides and sample_pos == len(sample_specs) - 1:
                            val = overrides[pierwiastek]
                        else:
                            val = deterministic_in_spec_value(
                                min_p, max_p, nominal, idx + sample_pos * 3, elem_idx
                            )
                        insert_row(
                            rs_wyniki,
                            {
                                "id_probki": probka_id,
                                "pierwiastek": pierwiastek,
                                "zawartosc_procent": val,
                            },
                        )

            # Odlewy powstałe z wytopu (realistyczny uzysk ~60-72% masy wytopu)
            catalog = ODLEWY_CATALOG[kod_gat]
            num_batches = 2 if idx % 3 != 0 else 1
            target_total_kg = masa_kg * 0.66
            per_batch_kg = target_total_kg / num_batches

            if numer in OUT_OF_SPEC_OVERRIDES:
                status_odlewu = "Brak (odrzut)" if len(OUT_OF_SPEC_OVERRIDES[numer]) > 1 else "Warunkowo dopuszczony"
            elif numer in HEATS_WITHOUT_SAMPLE:
                status_odlewu = "W kontroli"
            else:
                status_odlewu = "Zatwierdzony"

            for b in range(num_batches):
                nazwa_odlewu, masa_jedn = catalog[(idx + b) % len(catalog)]
                liczba_szt = max(2, int(round(per_batch_kg / masa_jedn)))
                insert_row(
                    rs_odlewy,
                    {
                        "id_wytopu": wytop_id,
                        "nazwa_odlewu": nazwa_odlewu,
                        "liczba_sztuk": liczba_szt,
                        "masa_jednostkowa_kg": masa_jedn,
                        "status_kontroli": status_odlewu,
                    },
                )
    finally:
        rs_odlewy.Close()
        rs_wyniki.Close()
        rs_probki.Close()
        rs_wytopy.Close()


# =============================================================================
# 3. Kwerendy raportowe (natywna składnia Access SQL)
# =============================================================================
QUERIES: list[tuple[str, str, str]] = [
    (
        "Q1_Wytopy_Poza_Norma",
        "Wytopy, których wyniki analizy chemicznej wykraczają poza dopuszczalny zakres normy (min-max).",
        """
SELECT
    w.numer_wytopu,
    w.data_wytopu,
    g.kod_gatunku,
    g.nazwa AS nazwa_gatunku,
    p.kod_probki,
    wa.pierwiastek,
    wa.zawartosc_procent AS wynik_procent,
    sn.min_procent,
    sn.max_procent,
    IIf(wa.zawartosc_procent < sn.min_procent, 'Poniżej min', 'Powyżej max') AS odchylenie
FROM (((Wytopy AS w
    INNER JOIN GatunkiStopow AS g ON w.id_gatunku = g.id)
    INNER JOIN SkladnikiNormy AS sn ON sn.id_gatunku = g.id)
    INNER JOIN Probki AS p ON p.id_wytopu = w.id)
    INNER JOIN WynikiAnalizy AS wa ON wa.id_probki = p.id
WHERE wa.pierwiastek = sn.pierwiastek
  AND (wa.zawartosc_procent < sn.min_procent OR wa.zawartosc_procent > sn.max_procent)
ORDER BY w.data_wytopu DESC, w.numer_wytopu, wa.pierwiastek;
""".strip(),
    ),
    (
        "Q2_Suma_Ton_Wg_Gatunku",
        "Łączna masa wytopionego stopu (w tonach i kilogramach) oraz liczba wytopów wg gatunku.",
        """
SELECT
    g.kod_gatunku,
    g.nazwa AS nazwa_gatunku,
    Count(w.id) AS liczba_wytopow,
    Round(IIf(Sum(w.masa_kg) Is Null, 0, Sum(w.masa_kg)), 1) AS suma_kg,
    Round(IIf(Sum(w.masa_kg) Is Null, 0, Sum(w.masa_kg)) / 1000, 3) AS suma_ton
FROM GatunkiStopow AS g
LEFT JOIN Wytopy AS w ON g.id = w.id_gatunku
GROUP BY g.kod_gatunku, g.nazwa
ORDER BY IIf(Sum(w.masa_kg) Is Null, 0, Sum(w.masa_kg)) DESC;
""".strip(),
    ),
    (
        "Q3_Srednia_Temp_Na_Piecu",
        "Średnia, minimalna i maksymalna temperatura spustu na każdym piecu topielnym.",
        """
SELECT
    pc.symbol,
    pc.nazwa AS nazwa_pieca,
    pc.typ,
    pc.status,
    Count(w.id) AS liczba_wytopow,
    Round(Avg(w.temperatura_spustu), 1) AS srednia_temp_C,
    Min(w.temperatura_spustu) AS min_temp_C,
    Max(w.temperatura_spustu) AS max_temp_C
FROM Piece AS pc
LEFT JOIN Wytopy AS w ON pc.id = w.id_pieca
GROUP BY pc.symbol, pc.nazwa, pc.typ, pc.status
ORDER BY Avg(w.temperatura_spustu) DESC;
""".strip(),
    ),
    (
        "Q4_Wytopy_Bez_Probki",
        "Wytopy, dla których nie zarejestrowano żadnej próbki laboratoryjnej (LEFT JOIN ... IS NULL).",
        """
SELECT
    w.numer_wytopu,
    w.data_wytopu,
    g.kod_gatunku,
    pc.symbol AS symbol_pieca,
    w.masa_kg,
    w.temperatura_spustu,
    w.uwagi
FROM ((Wytopy AS w
    INNER JOIN GatunkiStopow AS g ON w.id_gatunku = g.id)
    INNER JOIN Piece AS pc ON w.id_pieca = pc.id)
    LEFT JOIN Probki AS p ON w.id = p.id_wytopu
WHERE p.id IS NULL
ORDER BY w.data_wytopu DESC, w.numer_wytopu;
""".strip(),
    ),
]


def create_queries(db: Any) -> None:
    """Zapisuje 4 nazwane kwerendy raportowe w bazie Access."""
    for name, description, sql in QUERIES:
        qdf = db.CreateQueryDef(name, sql)
        set_dao_property(qdf, "Description", DB_TEXT, description)


# =============================================================================
# 4. Weryfikacja utworzonej bazy i wydruk raportu
# =============================================================================
def verify_database(db: Any) -> None:
    """Weryfikuje tabele, relacje oraz uruchamia wszystkie 4 zapisane kwerendy."""
    print("\n=== PODSUMOWANIE TABEL ===")
    user_tables = ["Piece", "GatunkiStopow", "SkladnikiNormy", "Wytopy", "Probki", "WynikiAnalizy", "Odlewy"]
    for tname in user_tables:
        rs = db.OpenRecordset(f"SELECT COUNT(*) AS cnt FROM [{tname}]", DB_OPEN_SNAPSHOT)
        count = rs.Fields("cnt").Value
        rs.Close()
        print(f"  - {tname:<16}: {count:>4} rekordów")

    print("\n=== RELACJE (WYMUSZONA INTEGRALNOŚĆ REFERENCYJNA) ===")
    for rel in db.Relations:
        if not rel.Name.startswith("MSys"):
            parent_col = rel.Fields(0).Name
            child_col = rel.Fields(0).ForeignName
            enforced = (rel.Attributes & 2) == 0  # brak dbRelationDontEnforce
            print(
                f"  - {rel.Name:<28}: {rel.Table}.{parent_col} -> "
                f"{rel.ForeignTable}.{child_col} (RI={'TAK' if enforced else 'NIE'})"
            )

    print("\n=== WERYFIKACJA KWEREND RAPORTOWYCH ===")
    for qname, _desc, _sql in QUERIES:
        rs = db.OpenRecordset(qname, DB_OPEN_SNAPSHOT)
        headers = [rs.Fields(i).Name for i in range(rs.Fields.Count)]
        rows = []
        while not rs.EOF:
            row = []
            for i in range(rs.Fields.Count):
                val = rs.Fields(i).Value
                if isinstance(val, pywintypes.TimeType):
                    val = val.strftime("%Y-%m-%d %H:%M")
                elif isinstance(val, float):
                    val = round(val, 3)
                row.append(val)
            rows.append(row)
            rs.MoveNext()
        rs.Close()

        print(f"\n[{qname}] -> liczba wierszy: {len(rows)}")
        print("  " + " | ".join(headers))
        print("  " + "-" * min(110, max(40, len(" | ".join(headers)) + 20)))
        for row in rows:
            print("  " + " | ".join(str(x) for x in row))


# =============================================================================
# Główny punkt wejścia
# =============================================================================
def build_database(db_path: Path) -> None:
    pythoncom.CoInitialize()
    engine = None
    db = None
    try:
        if db_path.exists():
            db_path.unlink()

        engine = win32com.client.Dispatch("DAO.DBEngine.120")
        print(f"Silnik DAO.DBEngine.120 gotowy (wersja {engine.Version}).")
        print(f"Tworzenie bazy danych: {db_path}")

        db = engine.CreateDatabase(str(db_path), DB_LANG_GENERAL, DB_VERSION_120)
        create_schema(db)
        seed_database(db)
        create_queries(db)
        verify_database(db)

        print(f"\nSUKCES: Baza danych została utworzona i zweryfikowana: {db_path}")
    finally:
        if db is not None:
            db.Close()
        db = None
        engine = None
        gc.collect()
        pythoncom.CoUninitialize()


def main() -> int:
    base_dir = Path(__file__).resolve().parent
    target = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else base_dir / OUTPUT_DB_NAME
    build_database(target)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
