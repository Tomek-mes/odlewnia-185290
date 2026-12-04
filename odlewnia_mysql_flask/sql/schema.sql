-- ============================================================================
-- Projekt: Odlewnia - wytopy (MySQL / MariaDB / XAMPP)
-- Plik:    sql/schema.sql
-- Opis:    Tworzenie bazy danych oraz znormalizowanego schematu (7 tabel, 3NF)
--          z kluczami obcymi, integralnością referencyjną i walidacją CHECK.
-- ============================================================================

CREATE DATABASE IF NOT EXISTS odlewnia_wytopy
    CHARACTER SET utf8mb4
    COLLATE utf8mb4_unicode_ci;

USE odlewnia_wytopy;

SET NAMES utf8mb4;
SET FOREIGN_KEY_CHECKS = 0;

DROP TABLE IF EXISTS odlewy;
DROP TABLE IF EXISTS wyniki_analizy;
DROP TABLE IF EXISTS probki;
DROP TABLE IF EXISTS wytopy;
DROP TABLE IF EXISTS normy_skladu;
DROP TABLE IF EXISTS gatunki_stopow;
DROP TABLE IF EXISTS piece;

SET FOREIGN_KEY_CHECKS = 1;

-- ----------------------------------------------------------------------------
-- 1. Piece topielne
-- ----------------------------------------------------------------------------
CREATE TABLE piece (
    id              INT AUTO_INCREMENT PRIMARY KEY,
    symbol          VARCHAR(30)   NOT NULL,
    nazwa           VARCHAR(100)  NOT NULL,
    typ             VARCHAR(60)   NOT NULL,
    pojemnosc_ton   DECIMAL(6,2)  NOT NULL,
    status          ENUM('Aktywny', 'W remoncie', 'Rezerwowy', 'Wyłączony')
                    NOT NULL DEFAULT 'Aktywny',
    CONSTRAINT uq_piece_symbol UNIQUE (symbol),
    CONSTRAINT chk_piece_pojemnosc CHECK (pojemnosc_ton > 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 2. Gatunki stopów (żeliwa, staliwa)
-- ----------------------------------------------------------------------------
CREATE TABLE gatunki_stopow (
    id              INT AUTO_INCREMENT PRIMARY KEY,
    kod_gatunku     VARCHAR(30)   NOT NULL,
    nazwa           VARCHAR(100)  NOT NULL,
    opis            TEXT          NULL,
    CONSTRAINT uq_gatunki_kod UNIQUE (kod_gatunku)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 3. Normy składu chemicznego dla poszczególnych gatunków stopów
-- ----------------------------------------------------------------------------
CREATE TABLE normy_skladu (
    id              INT AUTO_INCREMENT PRIMARY KEY,
    id_gatunku      INT           NOT NULL,
    pierwiastek     VARCHAR(10)   NOT NULL,
    min_procent     DECIMAL(6,3)  NOT NULL,
    max_procent     DECIMAL(6,3)  NOT NULL,
    CONSTRAINT uq_norma_gatunek_pierwiastek UNIQUE (id_gatunku, pierwiastek),
    CONSTRAINT chk_norma_min CHECK (min_procent >= 0 AND min_procent <= 100),
    CONSTRAINT chk_norma_max CHECK (max_procent >= 0 AND max_procent <= 100),
    CONSTRAINT chk_norma_zakres CHECK (max_procent >= min_procent),
    CONSTRAINT fk_normy_gatunek
        FOREIGN KEY (id_gatunku) REFERENCES gatunki_stopow(id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 4. Wytopy (tabela główna)
-- ----------------------------------------------------------------------------
CREATE TABLE wytopy (
    id                  INT AUTO_INCREMENT PRIMARY KEY,
    numer_wytopu        VARCHAR(30)   NOT NULL,
    id_gatunku          INT           NOT NULL,
    id_pieca            INT           NOT NULL,
    data_wytopu         DATETIME      NOT NULL,
    masa_ton            DECIMAL(8,3)  NOT NULL,
    temperatura_spustu  DECIMAL(6,1)  NOT NULL,
    uwagi               VARCHAR(255)  NULL,
    CONSTRAINT uq_wytopy_numer UNIQUE (numer_wytopu),
    CONSTRAINT chk_wytopy_masa CHECK (masa_ton > 0),
    CONSTRAINT chk_wytopy_temp CHECK (temperatura_spustu BETWEEN 1100.0 AND 1850.0),
    INDEX ix_wytopy_data (data_wytopu),
    INDEX ix_wytopy_gatunek (id_gatunku),
    INDEX ix_wytopy_piec (id_pieca),
    CONSTRAINT fk_wytopy_gatunek
        FOREIGN KEY (id_gatunku) REFERENCES gatunki_stopow(id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT,
    CONSTRAINT fk_wytopy_piec
        FOREIGN KEY (id_pieca) REFERENCES piece(id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 5. Próbki pobrane z wytopów do badań laboratoryjnych
-- ----------------------------------------------------------------------------
CREATE TABLE probki (
    id              INT AUTO_INCREMENT PRIMARY KEY,
    id_wytopu       INT          NOT NULL,
    kod_probki      VARCHAR(40)  NOT NULL,
    data_pobrania   DATETIME     NOT NULL,
    CONSTRAINT uq_probki_kod UNIQUE (kod_probki),
    INDEX ix_probki_wytop (id_wytopu),
    CONSTRAINT fk_probki_wytop
        FOREIGN KEY (id_wytopu) REFERENCES wytopy(id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 6. Wyniki spektrometrycznej analizy składu chemicznego próbek
-- ----------------------------------------------------------------------------
CREATE TABLE wyniki_analizy (
    id                  INT AUTO_INCREMENT PRIMARY KEY,
    id_probki           INT           NOT NULL,
    pierwiastek         VARCHAR(10)   NOT NULL,
    zawartosc_procent   DECIMAL(6,3)  NOT NULL,
    CONSTRAINT uq_wynik_probka_pierwiastek UNIQUE (id_probki, pierwiastek),
    CONSTRAINT chk_wynik_zakres CHECK (zawartosc_procent >= 0 AND zawartosc_procent <= 100),
    CONSTRAINT fk_wyniki_probka
        FOREIGN KEY (id_probki) REFERENCES probki(id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ----------------------------------------------------------------------------
-- 7. Odlewy wykonane z poszczególnych wytopów
-- ----------------------------------------------------------------------------
CREATE TABLE odlewy (
    id                   INT AUTO_INCREMENT PRIMARY KEY,
    id_wytopu            INT           NOT NULL,
    nazwa_odlewu         VARCHAR(120)  NOT NULL,
    liczba_sztuk         INT           NOT NULL,
    masa_jednostkowa_kg  DECIMAL(8,2)  NOT NULL,
    CONSTRAINT chk_odlewy_sztuki CHECK (liczba_sztuk > 0),
    CONSTRAINT chk_odlewy_masa CHECK (masa_jednostkowa_kg > 0),
    INDEX ix_odlewy_wytop (id_wytopu),
    CONSTRAINT fk_odlewy_wytop
        FOREIGN KEY (id_wytopu) REFERENCES wytopy(id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
