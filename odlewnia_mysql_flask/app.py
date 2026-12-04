"""
Aplikacja webowa Flask dla projektu zaliczeniowego: "Odlewnia - wytopy".

Używa czystego Flaska oraz bezpośrednich, czytelnych zapytań SQL (PyMySQL)
z pełną parametryzacją (%s), bez ciężkiego ORM.
"""

from __future__ import annotations

import datetime as dt
from decimal import Decimal, InvalidOperation
from typing import Any

import pymysql
from flask import Flask, flash, redirect, render_template, request, url_for

import db
from config import Config

app = Flask(__name__)
app.config.from_object(Config)


# =============================================================================
# Zapytania raportowe (identyczne z sql/reports.sql)
# =============================================================================
REPORT_1_POZA_NORMA_SQL = """
    SELECT
        w.id AS id_wytopu,
        w.numer_wytopu,
        w.data_wytopu,
        g.kod_gatunku,
        g.nazwa AS nazwa_gatunku,
        p.kod_probki,
        wa.pierwiastek,
        wa.zawartosc_procent,
        ns.min_procent,
        ns.max_procent,
        CASE
            WHEN wa.zawartosc_procent < ns.min_procent THEN 'Poniżej min'
            ELSE 'Powyżej max'
        END AS odchylenie
    FROM wytopy AS w
    INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
    INNER JOIN probki AS p ON p.id_wytopu = w.id
    INNER JOIN wyniki_analizy AS wa ON wa.id_probki = p.id
    INNER JOIN normy_skladu AS ns
        ON ns.id_gatunku = w.id_gatunku
       AND ns.pierwiastek = wa.pierwiastek
    WHERE wa.zawartosc_procent < ns.min_procent
       OR wa.zawartosc_procent > ns.max_procent
    ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC, wa.pierwiastek ASC
"""

REPORT_2_SUMA_TON_SQL = """
    SELECT
        g.kod_gatunku,
        g.nazwa AS nazwa_gatunku,
        COUNT(w.id) AS liczba_wytopow,
        ROUND(COALESCE(SUM(w.masa_ton), 0), 3) AS suma_ton
    FROM gatunki_stopow AS g
    LEFT JOIN wytopy AS w ON w.id_gatunku = g.id
    GROUP BY g.id, g.kod_gatunku, g.nazwa
    ORDER BY suma_ton DESC, g.kod_gatunku ASC
"""

REPORT_3_SREDNIA_TEMP_SQL = """
    SELECT
        pc.symbol,
        pc.nazwa AS nazwa_pieca,
        pc.typ,
        pc.status,
        COUNT(w.id) AS liczba_wytopow,
        ROUND(AVG(w.temperatura_spustu), 1) AS srednia_temp_c,
        MIN(w.temperatura_spustu) AS min_temp_c,
        MAX(w.temperatura_spustu) AS max_temp_c
    FROM piece AS pc
    LEFT JOIN wytopy AS w ON w.id_pieca = pc.id
    GROUP BY pc.id, pc.symbol, pc.nazwa, pc.typ, pc.status
    ORDER BY srednia_temp_c DESC, pc.symbol ASC
"""

REPORT_4_BEZ_PROBKI_SQL = """
    SELECT
        w.id AS id_wytopu,
        w.numer_wytopu,
        w.data_wytopu,
        g.kod_gatunku,
        pc.symbol AS symbol_pieca,
        w.masa_ton,
        w.temperatura_spustu,
        w.uwagi
    FROM wytopy AS w
    INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
    INNER JOIN piece AS pc ON pc.id = w.id_pieca
    LEFT JOIN probki AS p ON p.id_wytopu = w.id
    WHERE p.id IS NULL
    ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC
"""


# =============================================================================
# Funkcje pomocnicze i walidacja
# =============================================================================
def get_lookup_lists() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Pobiera słowniki gatunków stopów oraz pieców do list rozwijanych."""
    gatunki = db.fetch_all(
        "SELECT id, kod_gatunku, nazwa FROM gatunki_stopow ORDER BY kod_gatunku ASC"
    )
    piece = db.fetch_all(
        "SELECT id, symbol, nazwa, pojemnosc_ton, status FROM piece ORDER BY symbol ASC"
    )
    return gatunki, piece


def parse_decimal(raw: str, field_label: str) -> tuple[Decimal | None, str | None]:
    """Parsuje liczbę dziesiętną akceptując kropkę i przecinek."""
    cleaned = (raw or "").strip().replace(",", ".")
    if not cleaned:
        return None, f"Pole „{field_label}” jest wymagane."
    try:
        return Decimal(cleaned), None
    except InvalidOperation:
        return None, f"Pole „{field_label}” musi być poprawną liczbą."


def parse_datetime_local(raw: str, field_label: str) -> tuple[dt.datetime | None, str | None]:
    """Parsuje datę z pola HTML <input type='datetime-local'>."""
    cleaned = (raw or "").strip()
    if not cleaned:
        return None, f"Pole „{field_label}” jest wymagane."
    for fmt in ("%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return dt.datetime.strptime(cleaned, fmt), None
        except ValueError:
            continue
    return None, f"Pole „{field_label}” ma niepoprawny format daty i godziny."


def validate_wytop_form(form_data: Any) -> tuple[dict[str, Any], list[str]]:
    """Waliduje dane formularza dodawania/edycji wytopu."""
    errors: list[str] = []

    numer_wytopu = (form_data.get("numer_wytopu") or "").strip()
    id_gatunku_raw = (form_data.get("id_gatunku") or "").strip()
    id_pieca_raw = (form_data.get("id_pieca") or "").strip()
    data_raw = (form_data.get("data_wytopu") or "").strip()
    masa_raw = (form_data.get("masa_ton") or "").strip()
    temp_raw = (form_data.get("temperatura_spustu") or "").strip()
    uwagi = (form_data.get("uwagi") or "").strip() or None

    if not numer_wytopu:
        errors.append("Numer wytopu jest wymagany.")
    elif len(numer_wytopu) > 30:
        errors.append("Numer wytopu może mieć maksymalnie 30 znaków.")

    id_gatunku = int(id_gatunku_raw) if id_gatunku_raw.isdigit() else None
    if not id_gatunku:
        errors.append("Wybierz gatunek stopu.")

    id_pieca = int(id_pieca_raw) if id_pieca_raw.isdigit() else None
    if not id_pieca:
        errors.append("Wybierz piec topielny.")

    data_wytopu, err_date = parse_datetime_local(data_raw, "Data i godzina wytopu")
    if err_date:
        errors.append(err_date)

    masa_ton, err_masa = parse_decimal(masa_raw, "Masa wytopu [t]")
    if err_masa:
        errors.append(err_masa)
    elif masa_ton is not None and masa_ton <= 0:
        errors.append("Masa wytopu musi być większa od 0 ton.")

    temp_spustu, err_temp = parse_decimal(temp_raw, "Temperatura spustu [°C]")
    if err_temp:
        errors.append(err_temp)
    elif temp_spustu is not None and not (Decimal("1100") <= temp_spustu <= Decimal("1850")):
        errors.append("Temperatura spustu musi mieścić się w przedziale 1100–1850 °C.")

    if uwagi and len(uwagi) > 255:
        errors.append("Uwagi mogą mieć maksymalnie 255 znaków.")

    cleaned = {
        "numer_wytopu": numer_wytopu,
        "id_gatunku": id_gatunku,
        "id_pieca": id_pieca,
        "data_wytopu": data_wytopu,
        "data_wytopu_input": data_raw,
        "masa_ton": masa_ton,
        "masa_ton_input": masa_raw,
        "temperatura_spustu": temp_spustu,
        "temperatura_spustu_input": temp_raw,
        "uwagi": uwagi or "",
    }
    return cleaned, errors


# =============================================================================
# Obsługa błędów połączenia z MySQL
# =============================================================================
@app.errorhandler(pymysql.MySQLError)
def handle_mysql_error(err: pymysql.MySQLError):
    return (
        render_template(
            "db_error.html",
            error_message=str(err),
            config=Config,
        ),
        500,
    )


# =============================================================================
# Trasy (Views)
# =============================================================================
@app.route("/")
def index():
    return redirect(url_for("lista_wytopow"))


@app.route("/wytopy")
def lista_wytopow():
    """Lista wszystkich wytopów z filtrowaniem i podświetleniem niezgodności."""
    gatunek_id = request.args.get("gatunek_id", type=int)
    piec_id = request.args.get("piec_id", type=int)
    status_filtru = (request.args.get("status") or "").strip()

    where_clauses: list[str] = []
    params: list[Any] = []

    if gatunek_id:
        where_clauses.append("w.id_gatunku = %s")
        params.append(gatunek_id)
    if piec_id:
        where_clauses.append("w.id_pieca = %s")
        params.append(piec_id)

    having_clause = ""
    if status_filtru == "poza_norma":
        having_clause = "HAVING liczba_odchylen > 0"
    elif status_filtru == "brak_probki":
        having_clause = "HAVING liczba_probek = 0"
    elif status_filtru == "ok":
        having_clause = "HAVING liczba_probek > 0 AND liczba_odchylen = 0"

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    sql = f"""
        SELECT
            w.id,
            w.numer_wytopu,
            w.data_wytopu,
            w.masa_ton,
            w.temperatura_spustu,
            w.uwagi,
            g.kod_gatunku,
            g.nazwa AS nazwa_gatunku,
            pc.symbol AS symbol_pieca,
            pc.nazwa AS nazwa_pieca,
            COUNT(DISTINCT p.id) AS liczba_probek,
            SUM(
                CASE
                    WHEN wa.id IS NOT NULL
                     AND ns.id IS NOT NULL
                     AND (wa.zawartosc_procent < ns.min_procent
                          OR wa.zawartosc_procent > ns.max_procent)
                    THEN 1 ELSE 0
                END
            ) AS liczba_odchylen
        FROM wytopy AS w
        INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
        INNER JOIN piece AS pc ON pc.id = w.id_pieca
        LEFT JOIN probki AS p ON p.id_wytopu = w.id
        LEFT JOIN wyniki_analizy AS wa ON wa.id_probki = p.id
        LEFT JOIN normy_skladu AS ns
            ON ns.id_gatunku = w.id_gatunku
           AND ns.pierwiastek = wa.pierwiastek
        {where_sql}
        GROUP BY
            w.id, w.numer_wytopu, w.data_wytopu, w.masa_ton,
            w.temperatura_spustu, w.uwagi,
            g.kod_gatunku, g.nazwa, pc.symbol, pc.nazwa
        {having_clause}
        ORDER BY w.data_wytopu DESC, w.numer_wytopu DESC
    """
    wytopy = db.fetch_all(sql, params)
    gatunki, piece = get_lookup_lists()

    # Szybkie metryki zbiorcze na podstawie aktualnie wyświetlonych wytopów
    stats = {
        "liczba_wytopow": len(wytopy),
        "suma_ton": sum((Decimal(str(r["masa_ton"])) for r in wytopy), Decimal("0")),
        "poza_norma": sum(1 for r in wytopy if (r["liczba_odchylen"] or 0) > 0),
        "bez_probki": sum(1 for r in wytopy if (r["liczba_probek"] or 0) == 0),
    }

    return render_template(
        "wytopy_list.html",
        wytopy=wytopy,
        gatunki=gatunki,
        piece=piece,
        wybrany_gatunek=gatunek_id,
        wybrany_piec=piec_id,
        wybrany_status=status_filtru,
        stats=stats,
    )


@app.route("/wytopy/<int:wytop_id>")
def szczegoly_wytopu(wytop_id: int):
    """Widok szczegółów wytopu: dane podstawowe, normy, próbki z analizą i odlewy."""
    wytop = db.fetch_one(
        """
        SELECT
            w.*,
            g.kod_gatunku,
            g.nazwa AS nazwa_gatunku,
            g.opis AS opis_gatunku,
            pc.symbol AS symbol_pieca,
            pc.nazwa AS nazwa_pieca,
            pc.typ AS typ_pieca,
            pc.pojemnosc_ton AS pojemnosc_pieca,
            pc.status AS status_pieca
        FROM wytopy AS w
        INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
        INNER JOIN piece AS pc ON pc.id = w.id_pieca
        WHERE w.id = %s
        """,
        (wytop_id,),
    )
    if not wytop:
        flash("Nie znaleziono wytopu o podanym identyfikatorze.", "warning")
        return redirect(url_for("lista_wytopow"))

    normy = db.fetch_all(
        """
        SELECT pierwiastek, min_procent, max_procent
        FROM normy_skladu
        WHERE id_gatunku = %s
        ORDER BY pierwiastek ASC
        """,
        (wytop["id_gatunku"],),
    )

    probki = db.fetch_all(
        """
        SELECT id, kod_probki, data_pobrania
        FROM probki
        WHERE id_wytopu = %s
        ORDER BY data_pobrania ASC, kod_probki ASC
        """,
        (wytop_id,),
    )

    wyniki_rows = db.fetch_all(
        """
        SELECT
            wa.id,
            wa.id_probki,
            wa.pierwiastek,
            wa.zawartosc_procent,
            ns.min_procent,
            ns.max_procent,
            CASE
                WHEN ns.id IS NULL THEN 'BRAK NORMY'
                WHEN wa.zawartosc_procent < ns.min_procent THEN 'PONIŻEJ MIN'
                WHEN wa.zawartosc_procent > ns.max_procent THEN 'POWYŻEJ MAX'
                ELSE 'OK'
            END AS status_normy
        FROM wyniki_analizy AS wa
        INNER JOIN probki AS p ON p.id = wa.id_probki
        LEFT JOIN normy_skladu AS ns
            ON ns.id_gatunku = %s
           AND ns.pierwiastek = wa.pierwiastek
        WHERE p.id_wytopu = %s
        ORDER BY wa.id_probki ASC, wa.pierwiastek ASC
        """,
        (wytop["id_gatunku"], wytop_id),
    )

    wyniki_by_probka: dict[int, list[dict[str, Any]]] = {p["id"]: [] for p in probki}
    ma_odchylenia = False
    for row in wyniki_rows:
        wyniki_by_probka.setdefault(row["id_probki"], []).append(row)
        if row["status_normy"] in ("PONIŻEJ MIN", "POWYŻEJ MAX"):
            ma_odchylenia = True

    odlewy = db.fetch_all(
        """
        SELECT
            id,
            nazwa_odlewu,
            liczba_sztuk,
            masa_jednostkowa_kg,
            ROUND(liczba_sztuk * masa_jednostkowa_kg, 2) AS masa_laczna_kg
        FROM odlewy
        WHERE id_wytopu = %s
        ORDER BY id ASC
        """,
        (wytop_id,),
    )

    suma_odlewow_kg = sum((Decimal(str(o["masa_laczna_kg"])) for o in odlewy), Decimal("0"))
    masa_wytopu_kg = Decimal(str(wytop["masa_ton"])) * Decimal("1000")
    uzysk_procent = round((suma_odlewow_kg / masa_wytopu_kg) * Decimal("100"), 1) if masa_wytopu_kg > 0 else Decimal("0")

    return render_template(
        "wytop_detail.html",
        wytop=wytop,
        normy=normy,
        probki=probki,
        wyniki_by_probka=wyniki_by_probka,
        ma_odchylenia=ma_odchylenia,
        odlewy=odlewy,
        suma_odlewow_kg=suma_odlewow_kg,
        uzysk_procent=uzysk_procent,
    )


@app.route("/wytopy/nowy", methods=["GET", "POST"])
def dodaj_wytop():
    """Formularz dodawania nowego wytopu."""
    gatunki, piece = get_lookup_lists()

    if request.method == "POST":
        cleaned, errors = validate_wytop_form(request.form)
        if not errors:
            try:
                new_id = db.execute_write(
                    """
                    INSERT INTO wytopy (
                        numer_wytopu, id_gatunku, id_pieca, data_wytopu,
                        masa_ton, temperatura_spustu, uwagi
                    )
                    VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """,
                    (
                        cleaned["numer_wytopu"],
                        cleaned["id_gatunku"],
                        cleaned["id_pieca"],
                        cleaned["data_wytopu"],
                        cleaned["masa_ton"],
                        cleaned["temperatura_spustu"],
                        cleaned["uwagi"] or None,
                    ),
                )
                flash(f"Dodano nowy wytop {cleaned['numer_wytopu']}.", "success")
                return redirect(url_for("szczegoly_wytopu", wytop_id=new_id))
            except pymysql.IntegrityError as exc:
                if "uq_wytopy_numer" in str(exc) or exc.args[0] == 1062:
                    errors.append(f"Wytop o numerze „{cleaned['numer_wytopu']}” już istnieje w bazie.")
                else:
                    errors.append(f"Błąd integralności bazy danych: {exc.args[1]}")

        for msg in errors:
            flash(msg, "danger")
        return render_template(
            "wytop_form.html",
            tryb="nowy",
            form_data=cleaned,
            gatunki=gatunki,
            piece=piece,
        )

    domyslna_data = dt.datetime.now().strftime("%Y-%m-%dT%H:%M")
    return render_template(
        "wytop_form.html",
        tryb="nowy",
        form_data={"data_wytopu_input": domyslna_data},
        gatunki=gatunki,
        piece=piece,
    )


@app.route("/wytopy/<int:wytop_id>/edytuj", methods=["GET", "POST"])
def edytuj_wytop(wytop_id: int):
    """Formularz edycji istniejącego wytopu."""
    wytop = db.fetch_one("SELECT * FROM wytopy WHERE id = %s", (wytop_id,))
    if not wytop:
        flash("Nie znaleziono wytopu do edycji.", "warning")
        return redirect(url_for("lista_wytopow"))

    gatunki, piece = get_lookup_lists()

    if request.method == "POST":
        cleaned, errors = validate_wytop_form(request.form)
        if not errors:
            try:
                db.execute_write(
                    """
                    UPDATE wytopy
                    SET numer_wytopu = %s,
                        id_gatunku = %s,
                        id_pieca = %s,
                        data_wytopu = %s,
                        masa_ton = %s,
                        temperatura_spustu = %s,
                        uwagi = %s
                    WHERE id = %s
                    """,
                    (
                        cleaned["numer_wytopu"],
                        cleaned["id_gatunku"],
                        cleaned["id_pieca"],
                        cleaned["data_wytopu"],
                        cleaned["masa_ton"],
                        cleaned["temperatura_spustu"],
                        cleaned["uwagi"] or None,
                        wytop_id,
                    ),
                )
                flash(f"Zaktualizowano dane wytopu {cleaned['numer_wytopu']}.", "success")
                return redirect(url_for("szczegoly_wytopu", wytop_id=wytop_id))
            except pymysql.IntegrityError as exc:
                if "uq_wytopy_numer" in str(exc) or exc.args[0] == 1062:
                    errors.append(f"Wytop o numerze „{cleaned['numer_wytopu']}” już istnieje w bazie.")
                else:
                    errors.append(f"Błąd integralności bazy danych: {exc.args[1]}")

        for msg in errors:
            flash(msg, "danger")
        cleaned["id"] = wytop_id
        return render_template(
            "wytop_form.html",
            tryb="edycja",
            wytop_id=wytop_id,
            form_data=cleaned,
            gatunki=gatunki,
            piece=piece,
        )

    data_val = wytop["data_wytopu"]
    data_str = data_val.strftime("%Y-%m-%dT%H:%M") if isinstance(data_val, dt.datetime) else str(data_val)[:16].replace(" ", "T")
    form_data = {
        "id": wytop["id"],
        "numer_wytopu": wytop["numer_wytopu"],
        "id_gatunku": wytop["id_gatunku"],
        "id_pieca": wytop["id_pieca"],
        "data_wytopu_input": data_str,
        "masa_ton_input": str(wytop["masa_ton"]),
        "temperatura_spustu_input": str(wytop["temperatura_spustu"]),
        "uwagi": wytop["uwagi"] or "",
    }
    return render_template(
        "wytop_form.html",
        tryb="edycja",
        wytop_id=wytop_id,
        form_data=form_data,
        gatunki=gatunki,
        piece=piece,
    )


@app.route("/wytopy/<int:wytop_id>/usun", methods=["POST"])
def usun_wytop(wytop_id: int):
    """Usuwa wytop wraz z powiązanymi próbkami i odlewami (ON DELETE CASCADE)."""
    wytop = db.fetch_one("SELECT numer_wytopu FROM wytopy WHERE id = %s", (wytop_id,))
    if not wytop:
        flash("Nie znaleziono wytopu do usunięcia.", "warning")
        return redirect(url_for("lista_wytopow"))

    db.execute_write("DELETE FROM wytopy WHERE id = %s", (wytop_id,))
    flash(f"Usunięto wytop {wytop['numer_wytopu']}.", "info")
    return redirect(url_for("lista_wytopow"))


@app.route("/wytopy/<int:wytop_id>/probki/dodaj", methods=["GET", "POST"])
def dodaj_probke(wytop_id: int):
    """Dodaje nową próbkę oraz wyniki analizy chemicznej dla wybranego wytopu."""
    wytop = db.fetch_one(
        """
        SELECT w.*, g.kod_gatunku, g.nazwa AS nazwa_gatunku
        FROM wytopy AS w
        INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
        WHERE w.id = %s
        """,
        (wytop_id,),
    )
    if not wytop:
        flash("Nie znaleziono wytopu.", "warning")
        return redirect(url_for("lista_wytopow"))

    normy = db.fetch_all(
        """
        SELECT pierwiastek, min_procent, max_procent
        FROM normy_skladu
        WHERE id_gatunku = %s
        ORDER BY pierwiastek ASC
        """,
        (wytop["id_gatunku"],),
    )

    if request.method == "POST":
        errors: list[str] = []
        kod_probki = (request.form.get("kod_probki") or "").strip()
        data_raw = (request.form.get("data_pobrania") or "").strip()

        if not kod_probki:
            errors.append("Kod próbki jest wymagany.")
        elif len(kod_probki) > 40:
            errors.append("Kod próbki może mieć maksymalnie 40 znaków.")

        data_pobrania, err_date = parse_datetime_local(data_raw, "Data pobrania próbki")
        if err_date:
            errors.append(err_date)

        # Zbieranie wyników pierwiastków z normy gatunku
        wyniki_do_zapisu: list[tuple[str, Decimal]] = []
        entered_values: dict[str, str] = {}
        for norma in normy:
            el = norma["pierwiastek"]
            raw_val = (request.form.get(f"el_{el}") or "").strip()
            entered_values[el] = raw_val
            if not raw_val:
                continue
            val, err_num = parse_decimal(raw_val, f"Zawartość {el} [%]")
            if err_num:
                errors.append(err_num)
            elif val is not None and not (Decimal("0") <= val <= Decimal("100")):
                errors.append(f"Zawartość pierwiastka {el} musi mieścić się w zakresie 0–100%.")
            elif val is not None:
                wyniki_do_zapisu.append((el, val))

        # Opcjonalny dodatkowy pierwiastek spoza normy
        extra_el = (request.form.get("extra_pierwiastek") or "").strip()
        extra_val_raw = (request.form.get("extra_wartosc") or "").strip()
        if extra_el or extra_val_raw:
            if not extra_el:
                errors.append("Podaj symbol dodatkowego pierwiastka.")
            else:
                val, err_num = parse_decimal(extra_val_raw, f"Zawartość {extra_el} [%]")
                if err_num:
                    errors.append(err_num)
                elif val is not None and not (Decimal("0") <= val <= Decimal("100")):
                    errors.append(f"Zawartość pierwiastka {extra_el} musi mieścić się w zakresie 0–100%.")
                elif val is not None:
                    wyniki_do_zapisu.append((extra_el, val))

        if not wyniki_do_zapisu:
            errors.append("Wprowadź co najmniej jeden wynik analizy chemicznej.")

        if not errors:
            try:
                with db.get_connection() as conn:
                    with conn.cursor() as cur:
                        cur.execute(
                            """
                            INSERT INTO probki (id_wytopu, kod_probki, data_pobrania)
                            VALUES (%s, %s, %s)
                            """,
                            (wytop_id, kod_probki, data_pobrania),
                        )
                        probka_id = cur.lastrowid
                        for pierwiastek, zawartosc in wyniki_do_zapisu:
                            cur.execute(
                                """
                                INSERT INTO wyniki_analizy (id_probki, pierwiastek, zawartosc_procent)
                                VALUES (%s, %s, %s)
                                """,
                                (probka_id, pierwiastek, zawartosc),
                            )
                    conn.commit()
                flash(
                    f"Dodano próbkę {kod_probki} wraz z {len(wyniki_do_zapisu)} wynikami analizy.",
                    "success",
                )
                return redirect(url_for("szczegoly_wytopu", wytop_id=wytop_id))
            except pymysql.IntegrityError as exc:
                if "uq_probki_kod" in str(exc) or exc.args[0] == 1062:
                    errors.append(f"Próbka o kodzie „{kod_probki}” (lub zduplikowany pierwiastek) już istnieje.")
                else:
                    errors.append(f"Błąd zapisu próbki: {exc.args[1]}")

        for msg in errors:
            flash(msg, "danger")
        return render_template(
            "probka_form.html",
            wytop=wytop,
            normy=normy,
            kod_probki=kod_probki,
            data_pobrania=data_raw,
            entered_values=entered_values,
            extra_pierwiastek=extra_el,
            extra_wartosc=extra_val_raw,
        )

    # Sugerowany kod kolejnej próbki dla wytopu (np. PR-2026-042-A / -B)
    istniejace = db.fetch_one("SELECT COUNT(*) AS cnt FROM probki WHERE id_wytopu = %s", (wytop_id,))
    nr = (istniejace["cnt"] if istniejace else 0)
    litera = chr(ord("A") + min(nr, 25))
    domyslny_kod = f"PR-{wytop['numer_wytopu'].lstrip('W-')}-{litera}"
    data_w = wytop["data_wytopu"]
    domyslna_data = (
        data_w.strftime("%Y-%m-%dT%H:%M")
        if isinstance(data_w, dt.datetime)
        else dt.datetime.now().strftime("%Y-%m-%dT%H:%M")
    )

    return render_template(
        "probka_form.html",
        wytop=wytop,
        normy=normy,
        kod_probki=domyslny_kod,
        data_pobrania=domyslna_data,
        entered_values={},
        extra_pierwiastek="",
        extra_wartosc="",
    )


@app.route("/wytopy/<int:wytop_id>/odlewy/dodaj", methods=["POST"])
def dodaj_odlew(wytop_id: int):
    """Dodaje partię odlewów do istniejącego wytopu."""
    nazwa_odlewu = (request.form.get("nazwa_odlewu") or "").strip()
    sztuki_raw = (request.form.get("liczba_sztuk") or "").strip()
    masa_raw = (request.form.get("masa_jednostkowa_kg") or "").strip()

    errors: list[str] = []
    if not nazwa_odlewu:
        errors.append("Nazwa odlewu jest wymagana.")
    liczba_sztuk = int(sztuki_raw) if sztuki_raw.isdigit() else 0
    if liczba_sztuk <= 0:
        errors.append("Liczba sztuk musi być dodatnią liczbą całkowitą.")
    masa_kg, err_m = parse_decimal(masa_raw, "Masa jednostkowa [kg]")
    if err_m:
        errors.append(err_m)
    elif masa_kg is not None and masa_kg <= 0:
        errors.append("Masa jednostkowa musi być większa od zera.")

    if errors:
        for msg in errors:
            flash(msg, "danger")
        return redirect(url_for("szczegoly_wytopu", wytop_id=wytop_id))

    db.execute_write(
        """
        INSERT INTO odlewy (id_wytopu, nazwa_odlewu, liczba_sztuk, masa_jednostkowa_kg)
        VALUES (%s, %s, %s, %s)
        """,
        (wytop_id, nazwa_odlewu, liczba_sztuk, masa_kg),
    )
    flash(f"Dodano odlew „{nazwa_odlewu}” ({liczba_sztuk} szt.).", "success")
    return redirect(url_for("szczegoly_wytopu", wytop_id=wytop_id))


@app.route("/raporty")
def raporty():
    """Zakładka Raporty: uruchamia na żywo wszystkie 4 zapytania z reports.sql."""
    q1_poza_norma = db.fetch_all(REPORT_1_POZA_NORMA_SQL)
    q2_suma_ton = db.fetch_all(REPORT_2_SUMA_TON_SQL)
    q3_srednia_temp = db.fetch_all(REPORT_3_SREDNIA_TEMP_SQL)
    q4_bez_probki = db.fetch_all(REPORT_4_BEZ_PROBKI_SQL)

    laczna_masa_ton = sum((Decimal(str(r["suma_ton"])) for r in q2_suma_ton), Decimal("0"))

    return render_template(
        "reports.html",
        q1_poza_norma=q1_poza_norma,
        q2_suma_ton=q2_suma_ton,
        q3_srednia_temp=q3_srednia_temp,
        q4_bez_probki=q4_bez_probki,
        laczna_masa_ton=laczna_masa_ton,
    )


if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)
