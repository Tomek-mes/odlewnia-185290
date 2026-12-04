-- ============================================================================
-- Projekt: Odlewnia - wytopy (MySQL / MariaDB / XAMPP)
-- Plik:    sql/reports.sql
-- Opis:    4 wymagane zapytania raportowe zgodne z zakładką "Raporty" w Flasku
-- ============================================================================

USE odlewnia_wytopy;

-- ----------------------------------------------------------------------------
-- RAPORT 1: Które wytopy mają skład chemiczny poza normą?
-- Zwraca numer wytopu, datę, gatunek, kod próbki, pierwiastek, zmierzony wynik,
-- dopuszczalny zakres normy (min-max) oraz kierunek odchylenia.
-- ----------------------------------------------------------------------------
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
ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC, wa.pierwiastek ASC;


-- ----------------------------------------------------------------------------
-- RAPORT 2: Ile ton stopu każdego gatunku wytopiono?
-- Grupuje wytopy według gatunku stopu i sumuje masę w tonach (z użyciem
-- LEFT JOIN, aby uwzględnić także gatunki o zerowej produkcji).
-- ----------------------------------------------------------------------------
SELECT
    g.kod_gatunku,
    g.nazwa AS nazwa_gatunku,
    COUNT(w.id) AS liczba_wytopow,
    ROUND(COALESCE(SUM(w.masa_ton), 0), 3) AS suma_ton
FROM gatunki_stopow AS g
LEFT JOIN wytopy AS w ON w.id_gatunku = g.id
GROUP BY g.id, g.kod_gatunku, g.nazwa
ORDER BY suma_ton DESC, g.kod_gatunku ASC;


-- ----------------------------------------------------------------------------
-- RAPORT 3: Jaka jest średnia temperatura spustu na każdym piecu?
-- Wyznacza średnią, minimalną i maksymalną temperaturę spustu (°C) oraz liczbę
-- zrealizowanych wytopów dla każdego pieca topielnego.
-- ----------------------------------------------------------------------------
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
ORDER BY srednia_temp_c DESC, pc.symbol ASC;


-- ----------------------------------------------------------------------------
-- RAPORT 4: Z których wytopów nie pobrano próbki?
-- Wykorzystuje LEFT JOIN na tabeli probki z warunkiem p.id IS NULL.
-- ----------------------------------------------------------------------------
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
ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC;
