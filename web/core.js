/* global initSqlJs */
"use strict";

(() => {
    const STORAGE_KEY = "odlewnia_wytopy_sqlite_v1";
    const SQLJS_CDN_BASE = "https://cdn.jsdelivr.net/npm/sql.js@1.14.0/dist/";

    // =========================================================================
    // Zapytania raportowe (zgodne z odlewnia_mysql_flask/sql/reports.sql)
    // =========================================================================
    const REPORT_1_POZA_NORMA_SQL = `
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
ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC, wa.pierwiastek ASC`.trim();

    const REPORT_2_SUMA_TON_SQL = `
SELECT
    g.kod_gatunku,
    g.nazwa AS nazwa_gatunku,
    COUNT(w.id) AS liczba_wytopow,
    ROUND(COALESCE(SUM(w.masa_ton), 0), 3) AS suma_ton
FROM gatunki_stopow AS g
LEFT JOIN wytopy AS w ON w.id_gatunku = g.id
GROUP BY g.id, g.kod_gatunku, g.nazwa
ORDER BY suma_ton DESC, g.kod_gatunku ASC`.trim();

    const REPORT_3_SREDNIA_TEMP_SQL = `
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
ORDER BY srednia_temp_c DESC, pc.symbol ASC`.trim();

    const REPORT_4_BEZ_PROBKI_SQL = `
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
ORDER BY w.data_wytopu DESC, w.numer_wytopu ASC`.trim();

    const MELT_LIST_BASE_SQL = `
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
    COALESCE(SUM(
        CASE
            WHEN wa.id IS NOT NULL
             AND ns.id IS NOT NULL
             AND (wa.zawartosc_procent < ns.min_procent
                  OR wa.zawartosc_procent > ns.max_procent)
            THEN 1 ELSE 0
        END
    ), 0) AS liczba_odchylen
FROM wytopy AS w
INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
INNER JOIN piece AS pc ON pc.id = w.id_pieca
LEFT JOIN probki AS p ON p.id_wytopu = w.id
LEFT JOIN wyniki_analizy AS wa ON wa.id_probki = p.id
LEFT JOIN normy_skladu AS ns
    ON ns.id_gatunku = w.id_gatunku
   AND ns.pierwiastek = wa.pierwiastek`.trim();

    let SQL = null;
    let db = null;
    let flashQueue = [];

    // =========================================================================
    // Pomocniki HTML, formatowania i walidacji
    // =========================================================================
    function escapeHtml(value) {
        if (value === null || value === undefined) return "";
        return String(value)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function fmtNum(val, decimals) {
        if (val === null || val === undefined || val === "") return "—";
        const num = Number(val);
        if (!Number.isFinite(num)) return escapeHtml(val);
        return num.toFixed(decimals);
    }

    function fmtDateTime(val) {
        if (!val) return "";
        return String(val).replace("T", " ").slice(0, 16);
    }

    function toDatetimeLocalValue(val) {
        if (!val) return "";
        return String(val).trim().replace(" ", "T").slice(0, 16);
    }

    function nowDatetimeLocal() {
        const d = new Date();
        const pad = (n) => String(n).padStart(2, "0");
        return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
    }

    function parseDecimalInput(raw, fieldLabel) {
        const cleaned = String(raw ?? "").trim().replace(",", ".");
        if (!cleaned) {
            return { value: null, error: `Pole „${fieldLabel}” jest wymagane.` };
        }
        if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(cleaned)) {
            return { value: null, error: `Pole „${fieldLabel}” musi być poprawną liczbą.` };
        }
        const num = Number(cleaned);
        if (!Number.isFinite(num)) {
            return { value: null, error: `Pole „${fieldLabel}” musi być poprawną liczbą.` };
        }
        return { value: num, error: null };
    }

    function parseDatetimeLocalInput(raw, fieldLabel) {
        const cleaned = String(raw ?? "").trim();
        if (!cleaned) {
            return { value: null, error: `Pole „${fieldLabel}” jest wymagane.` };
        }
        const m = cleaned.match(/^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2})(?::(\d{2}))?$/);
        if (!m) {
            return { value: null, error: `Pole „${fieldLabel}” ma niepoprawny format daty i godziny.` };
        }
        const sec = m[3] || "00";
        return { value: `${m[1]} ${m[2]}:${sec}`, error: null };
    }

    function pushFlash(message, category = "info") {
        flashQueue.push({ message, category });
    }

    function consumeFlashesHtml() {
        if (!flashQueue.length) return "";
        const items = flashQueue.splice(0, flashQueue.length);
        return items
            .map(
                (item) => `
                <div class="alert alert-${escapeHtml(item.category)} alert-dismissible fade show shadow-sm" role="alert">
                    ${escapeHtml(item.message)}
                    <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Zamknij"></button>
                </div>`
            )
            .join("");
    }

    // =========================================================================
    // Warstwa SQLite (sql.js) + localStorage
    // =========================================================================
    function uint8ToBase64(bytes) {
        let binary = "";
        const chunkSize = 0x8000;
        for (let i = 0; i < bytes.length; i += chunkSize) {
            const slice = bytes.subarray(i, i + chunkSize);
            binary += String.fromCharCode.apply(null, slice);
        }
        return btoa(binary);
    }

    function base64ToUint8(b64) {
        const binary = atob(b64);
        const len = binary.length;
        const bytes = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
            bytes[i] = binary.charCodeAt(i);
        }
        return bytes;
    }

    function saveDbToStorage() {
        if (!db) return;
        try {
            const exported = db.export();
            localStorage.setItem(STORAGE_KEY, uint8ToBase64(exported));
        } catch (err) {
            console.warn("Nie udało się zapisać bazy w localStorage:", err);
        }
    }

    function createFreshDatabase() {
        const fresh = new SQL.Database();
        fresh.run("PRAGMA foreign_keys = ON;");
        fresh.run(window.ODLEWNIA_SCHEMA_SQL);
        fresh.run(window.ODLEWNIA_SEED_SQL);
        return fresh;
    }

    async function initDatabase() {
        SQL = await initSqlJs({
            locateFile: (file) => SQLJS_CDN_BASE + file,
        });

        let saved = null;
        try {
            saved = localStorage.getItem(STORAGE_KEY);
        } catch (err) {
            saved = null;
        }

        if (saved) {
            try {
                const bytes = base64ToUint8(saved);
                db = new SQL.Database(bytes);
                db.run("PRAGMA foreign_keys = ON;");
                // Szybka weryfikacja spójności załadowanej bazy
                queryOne("SELECT COUNT(*) AS cnt FROM wytopy");
                return;
            } catch (err) {
                console.warn("Odtworzenie bazy z localStorage nie powiodło się, tworzenie świeżej bazy:", err);
                try {
                    localStorage.removeItem(STORAGE_KEY);
                } catch (_) {
                    // ignore
                }
            }
        }

        db = createFreshDatabase();
        saveDbToStorage();
    }

    function queryAll(sql, params = []) {
        const stmt = db.prepare(sql);
        try {
            if (params && params.length) {
                stmt.bind(params);
            }
            const rows = [];
            while (stmt.step()) {
                rows.push(stmt.getAsObject());
            }
            return rows;
        } finally {
            stmt.free();
        }
    }

    function queryOne(sql, params = []) {
        const rows = queryAll(sql, params);
        return rows.length ? rows[0] : null;
    }

    function executeWrite(sql, params = []) {
        const stmt = db.prepare(sql);
        try {
            if (params && params.length) {
                stmt.bind(params);
            }
            stmt.step();
        } finally {
            stmt.free();
        }
        const row = queryOne("SELECT last_insert_rowid() AS id");
        saveDbToStorage();
        return row ? Number(row.id) : 0;
    }

    function executeTransaction(callback) {
        db.run("BEGIN TRANSACTION;");
        try {
            const result = callback();
            db.run("COMMIT;");
            saveDbToStorage();
            return result;
        } catch (err) {
            try {
                db.run("ROLLBACK;");
            } catch (_) {
                // ignore
            }
            throw err;
        }
    }

    function getLookupLists() {
        const gatunki = queryAll("SELECT id, kod_gatunku, nazwa FROM gatunki_stopow ORDER BY kod_gatunku ASC");
        const piece = queryAll("SELECT id, symbol, nazwa, pojemnosc_ton, status FROM piece ORDER BY symbol ASC");
        return { gatunki, piece };
    }

    function resetDatabase() {
        if (!window.confirm("Czy przywrócić bazę danych do stanu początkowego (42 wytopy testowe)? Wszystkie własne zmiany zapisane w przeglądarce zostaną utracone.")) {
            return;
        }
        try {
            localStorage.removeItem(STORAGE_KEY);
        } catch (_) {
            // ignore
        }
        if (db) {
            db.close();
        }
        db = createFreshDatabase();
        saveDbToStorage();
        pushFlash("Przywrócono początkową bazę danych (42 wytopy, 41 próbek, 205 wyników, 70 odlewów).", "info");
        navigate("#/wytopy", true);
    }

    function downloadSqlite() {
        if (!db) return;
        const data = db.export();
        const blob = new Blob([data], { type: "application/x-sqlite3" });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = url;
        link.download = "odlewnia_wytopy.sqlite";
        document.body.appendChild(link);
        link.click();
        link.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    // =========================================================================
    // Router i nawigacja
    // =========================================================================
    function navigate(hash, forceRender = false) {
        const normalized = hash.startsWith("#") ? hash : `#${hash}`;
        if (window.location.hash === normalized) {
            if (forceRender) {
                window.Odlewnia.renderRoute();
            }
        } else {
            window.location.hash = normalized;
        }
    }

    function parseHash() {
        const raw = window.location.hash || "#/wytopy";
        const withoutHash = raw.startsWith("#") ? raw.slice(1) : raw;
        const [pathPart, queryPart] = withoutHash.split("?");
        const path = pathPart || "/wytopy";
        const params = new URLSearchParams(queryPart || "");
        return { path, params };
    }

    function updateActiveNav(routeKey) {
        document.querySelectorAll("[data-nav]").forEach((el) => {
            el.classList.toggle("active", el.getAttribute("data-nav") === routeKey);
        });
    }

    function renderHtml(html, activeNavKey) {
        const container = document.getElementById("app");
        container.innerHTML = consumeFlashesHtml() + html;
        updateActiveNav(activeNavKey);
        window.scrollTo({ top: 0, behavior: "instant" });
    }

    window.Odlewnia = {
        REPORT_1_POZA_NORMA_SQL,
        REPORT_2_SUMA_TON_SQL,
        REPORT_3_SREDNIA_TEMP_SQL,
        REPORT_4_BEZ_PROBKI_SQL,
        MELT_LIST_BASE_SQL,
        escapeHtml,
        fmtNum,
        fmtDateTime,
        toDatetimeLocalValue,
        nowDatetimeLocal,
        parseDecimalInput,
        parseDatetimeLocalInput,
        pushFlash,
        consumeFlashesHtml,
        getDb: () => db,
        saveDbToStorage,
        initDatabase,
        queryAll,
        queryOne,
        executeWrite,
        executeTransaction,
        getLookupLists,
        resetDatabase,
        downloadSqlite,
        navigate,
        parseHash,
        updateActiveNav,
        renderHtml,
    };
})();
