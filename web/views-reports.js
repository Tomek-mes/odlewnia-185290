"use strict";

(() => {
    const {
        REPORT_1_POZA_NORMA_SQL, REPORT_2_SUMA_TON_SQL,
        REPORT_3_SREDNIA_TEMP_SQL, REPORT_4_BEZ_PROBKI_SQL,
        escapeHtml, fmtNum, fmtDateTime, pushFlash, getDb,
        saveDbToStorage, initDatabase, queryAll, resetDatabase,
        downloadSqlite, navigate, parseHash, renderHtml,
    } = window.Odlewnia;

    let lastSqlConsoleState = {
        query: REPORT_1_POZA_NORMA_SQL,
        columns: [],
        rows: [],
        error: null,
        executed: false,
        info: null,
    };

    // =========================================================================
    // Widok 5: Raporty Q1–Q4 (#/raporty)
    // =========================================================================
    function sqlDetailsBlock(sql) {
        return `
            <div class="card-footer bg-light py-2">
                <details class="small">
                    <summary class="text-muted fw-semibold">Pokaż zapytanie SQL</summary>
                    <pre class="bg-dark text-light rounded p-2 mt-2 mb-0 small" style="white-space: pre-wrap;">${escapeHtml(sql)}</pre>
                </details>
            </div>`;
    }

    function renderRaporty() {
        const q1 = queryAll(REPORT_1_POZA_NORMA_SQL);
        const q2 = queryAll(REPORT_2_SUMA_TON_SQL);
        const q3 = queryAll(REPORT_3_SREDNIA_TEMP_SQL);
        const q4 = queryAll(REPORT_4_BEZ_PROBKI_SQL);
        const lacznaMasaTon = q2.reduce((acc, r) => acc + Number(r.suma_ton || 0), 0);

        const q1Rows = q1.length
            ? q1
                  .map(
                      (r) => `
                    <tr>
                        <td class="fw-semibold"><a href="#/wytopy/${r.id_wytopu}">${escapeHtml(r.numer_wytopu)}</a></td>
                        <td>${escapeHtml(fmtDateTime(r.data_wytopu))}</td>
                        <td><span class="badge bg-secondary">${escapeHtml(r.kod_gatunku)}</span></td>
                        <td>${escapeHtml(r.kod_probki)}</td>
                        <td class="fw-bold">${escapeHtml(r.pierwiastek)}</td>
                        <td class="text-end fw-bold text-danger">${fmtNum(r.zawartosc_procent, 3)}</td>
                        <td class="text-center">${fmtNum(r.min_procent, 3)} – ${fmtNum(r.max_procent, 3)}</td>
                        <td class="text-center">
                            <span class="badge ${r.odchylenie === "Poniżej min" ? "bg-primary" : "bg-danger"}">
                                ${escapeHtml(r.odchylenie)}
                            </span>
                        </td>
                    </tr>`
                  )
                  .join("")
            : `<tr><td colspan="8" class="text-center text-muted py-3">Wszystkie zbadane wytopy mieszczą się w normie.</td></tr>`;

        const q2Rows = q2
            .map(
                (r) => `
                <tr>
                    <td class="fw-bold">${escapeHtml(r.kod_gatunku)}</td>
                    <td class="small">${escapeHtml(r.nazwa_gatunku)}</td>
                    <td class="text-end">${r.liczba_wytopow}</td>
                    <td class="text-end fw-semibold">${fmtNum(r.suma_ton, 3)}</td>
                </tr>`
            )
            .join("");

        const q3Rows = q3
            .map(
                (r) => `
                <tr>
                    <td>
                        <div class="fw-bold">${escapeHtml(r.symbol)}</div>
                        <div class="text-muted small">${escapeHtml(r.typ)}</div>
                    </td>
                    <td>
                        <span class="badge ${r.status === "Aktywny" ? "bg-success" : "bg-warning text-dark"}">
                            ${escapeHtml(r.status)}
                        </span>
                    </td>
                    <td class="text-end">${r.liczba_wytopow}</td>
                    <td class="text-end fw-bold">${r.srednia_temp_c !== null ? fmtNum(r.srednia_temp_c, 1) : "—"}</td>
                    <td class="text-end small text-muted">
                        ${r.min_temp_c !== null ? `${fmtNum(r.min_temp_c, 0)}–${fmtNum(r.max_temp_c, 0)}` : "—"}
                    </td>
                </tr>`
            )
            .join("");

        const q4Rows = q4.length
            ? q4
                  .map(
                      (r) => `
                    <tr>
                        <td class="fw-semibold"><a href="#/wytopy/${r.id_wytopu}">${escapeHtml(r.numer_wytopu)}</a></td>
                        <td>${escapeHtml(fmtDateTime(r.data_wytopu))}</td>
                        <td><span class="badge bg-secondary">${escapeHtml(r.kod_gatunku)}</span></td>
                        <td>${escapeHtml(r.symbol_pieca)}</td>
                        <td class="text-end">${fmtNum(r.masa_ton, 3)}</td>
                        <td class="text-end">${fmtNum(r.temperatura_spustu, 1)}</td>
                        <td class="small text-muted">${escapeHtml(r.uwagi || "—")}</td>
                        <td class="text-end">
                            <a href="#/wytopy/${r.id_wytopu}/probki/dodaj" class="btn btn-sm btn-outline-success">Dodaj próbkę</a>
                        </td>
                    </tr>`
                  )
                  .join("")
            : `<tr><td colspan="8" class="text-center text-muted py-3">Wszystkie wytopy posiadają pobrane próbki.</td></tr>`;

        const html = `
            <div class="mb-4">
                <h1 class="h3 mb-1"><i class="bi bi-bar-chart-line me-2 text-primary"></i>Raporty odlewni (na żywo w SQLite WASM)</h1>
                <p class="text-muted small mb-0">
                    Wyniki 4 zapytań analitycznych odpowiadających dokładnie skryptowi <code>sql/reports.sql</code>, wykonywanych bezpośrednio w przeglądarce.
                </p>
            </div>

            <div class="card shadow-sm mb-4">
                <div class="card-header bg-danger text-white d-flex justify-content-between align-items-center">
                    <span class="fw-semibold">1. Wytopy ze składem chemicznym poza normą</span>
                    <span class="badge bg-light text-danger">${q1.length} przekroczeń</span>
                </div>
                <div class="table-responsive">
                    <table class="table table-hover table-sm align-middle mb-0">
                        <thead class="table-light">
                            <tr>
                                <th>Nr wytopu</th>
                                <th>Data spustu</th>
                                <th>Gatunek</th>
                                <th>Kod próbki</th>
                                <th>Pierwiastek</th>
                                <th class="text-end">Wynik [%]</th>
                                <th class="text-center">Norma (min–max) [%]</th>
                                <th class="text-center">Odchylenie</th>
                            </tr>
                        </thead>
                        <tbody>${q1Rows}</tbody>
                    </table>
                </div>
                ${sqlDetailsBlock(REPORT_1_POZA_NORMA_SQL)}
            </div>

            <div class="row g-4 mb-4">
                <div class="col-lg-6">
                    <div class="card shadow-sm h-100">
                        <div class="card-header bg-primary text-white d-flex justify-content-between align-items-center">
                            <span class="fw-semibold">2. Suma ton stopu wg gatunku</span>
                            <span class="badge bg-light text-primary">Łącznie: ${fmtNum(lacznaMasaTon, 3)} t</span>
                        </div>
                        <div class="table-responsive">
                            <table class="table table-striped table-sm align-middle mb-0">
                                <thead class="table-light">
                                    <tr>
                                        <th>Kod gatunku</th>
                                        <th>Nazwa</th>
                                        <th class="text-end">Wytopy</th>
                                        <th class="text-end">Suma [t]</th>
                                    </tr>
                                </thead>
                                <tbody>${q2Rows}</tbody>
                            </table>
                        </div>
                        ${sqlDetailsBlock(REPORT_2_SUMA_TON_SQL)}
                    </div>
                </div>

                <div class="col-lg-6">
                    <div class="card shadow-sm h-100">
                        <div class="card-header bg-dark text-white d-flex justify-content-between align-items-center">
                            <span class="fw-semibold">3. Średnia temperatura spustu na piecu</span>
                            <span class="badge bg-light text-dark">${q3.length} pieców</span>
                        </div>
                        <div class="table-responsive">
                            <table class="table table-striped table-sm align-middle mb-0">
                                <thead class="table-light">
                                    <tr>
                                        <th>Symbol pieca</th>
                                        <th>Status</th>
                                        <th class="text-end">Wytopy</th>
                                        <th class="text-end">Śr. temp. [°C]</th>
                                        <th class="text-end">Zakres [°C]</th>
                                    </tr>
                                </thead>
                                <tbody>${q3Rows}</tbody>
                            </table>
                        </div>
                        ${sqlDetailsBlock(REPORT_3_SREDNIA_TEMP_SQL)}
                    </div>
                </div>
            </div>

            <div class="card shadow-sm">
                <div class="card-header bg-warning text-dark d-flex justify-content-between align-items-center">
                    <span class="fw-semibold">4. Wytopy bez pobranej próbki (LEFT JOIN ... IS NULL)</span>
                    <span class="badge bg-dark">${q4.length} wytopów</span>
                </div>
                <div class="table-responsive">
                    <table class="table table-hover table-sm align-middle mb-0">
                        <thead class="table-light">
                            <tr>
                                <th>Nr wytopu</th>
                                <th>Data spustu</th>
                                <th>Gatunek</th>
                                <th>Piec</th>
                                <th class="text-end">Masa [t]</th>
                                <th class="text-end">Temp. [°C]</th>
                                <th>Uwagi</th>
                                <th class="text-end">Akcja</th>
                            </tr>
                        </thead>
                        <tbody>${q4Rows}</tbody>
                    </table>
                </div>
                ${sqlDetailsBlock(REPORT_4_BEZ_PROBKI_SQL)}
            </div>
        `;

        renderHtml(html, "raporty");
    }

    // =========================================================================
    // Widok 6: Interaktywna Konsola SQL (#/sql)
    // =========================================================================
    const SQL_PRESETS = [
        { label: "Q1: Poza normą", sql: REPORT_1_POZA_NORMA_SQL },
        { label: "Q2: Suma ton", sql: REPORT_2_SUMA_TON_SQL },
        { label: "Q3: Śr. temp. pieców", sql: REPORT_3_SREDNIA_TEMP_SQL },
        { label: "Q4: Bez próbki", sql: REPORT_4_BEZ_PROBKI_SQL },
        { label: "piece", sql: "SELECT * FROM piece ORDER BY id;" },
        { label: "gatunki_stopow", sql: "SELECT * FROM gatunki_stopow ORDER BY id;" },
        { label: "normy_skladu", sql: "SELECT ns.*, g.kod_gatunku FROM normy_skladu ns JOIN gatunki_stopow g ON g.id = ns.id_gatunku ORDER BY g.id, ns.pierwiastek;" },
        { label: "wytopy", sql: "SELECT * FROM wytopy ORDER BY id DESC LIMIT 50;" },
        { label: "probki", sql: "SELECT * FROM probki ORDER BY id DESC LIMIT 50;" },
        { label: "wyniki_analizy", sql: "SELECT * FROM wyniki_analizy ORDER BY id DESC LIMIT 50;" },
        { label: "odlewy", sql: "SELECT * FROM odlewy ORDER BY id DESC LIMIT 50;" },
    ];

    function runSqlConsoleQuery(sqlText) {
        const trimmed = String(sqlText || "").trim();
        lastSqlConsoleState.query = sqlText;
        lastSqlConsoleState.error = null;
        lastSqlConsoleState.info = null;
        lastSqlConsoleState.columns = [];
        lastSqlConsoleState.rows = [];
        lastSqlConsoleState.executed = true;

        if (!trimmed) {
            lastSqlConsoleState.error = "Wpisz zapytanie SQL przed uruchomieniem.";
            return;
        }

        try {
            const results = getDb().exec(trimmed);
            saveDbToStorage();
            if (results.length) {
                const last = results[results.length - 1];
                lastSqlConsoleState.columns = last.columns;
                lastSqlConsoleState.rows = last.values;
                lastSqlConsoleState.info = `Zwrócono ${last.values.length} wierszy.`;
            } else {
                lastSqlConsoleState.info = "Zapytanie wykonano pomyślnie (brak wierszy wynikowych).";
            }
        } catch (err) {
            lastSqlConsoleState.error = String(err && err.message ? err.message : err);
        }
    }

    function renderSqlConsole() {
        if (!lastSqlConsoleState.executed) {
            runSqlConsoleQuery(lastSqlConsoleState.query);
        }

        const presetsHtml = SQL_PRESETS.map(
            (p, idx) =>
                `<button type="button" class="btn btn-sm btn-outline-secondary" data-preset-idx="${idx}">${escapeHtml(p.label)}</button>`
        ).join("");

        let resultSection = "";
        if (lastSqlConsoleState.error) {
            resultSection = `
                <div class="alert alert-danger mb-0">
                    <i class="bi bi-x-octagon-fill me-1"></i><strong>Błąd SQL:</strong> ${escapeHtml(lastSqlConsoleState.error)}
                </div>`;
        } else if (lastSqlConsoleState.columns.length) {
            const head = lastSqlConsoleState.columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("");
            const body = lastSqlConsoleState.rows
                .map(
                    (row) =>
                        `<tr>${row
                            .map((cell) =>
                                cell === null
                                    ? `<td class="text-muted fst-italic">NULL</td>`
                                    : `<td>${escapeHtml(cell)}</td>`
                            )
                            .join("")}</tr>`
                )
                .join("");

            resultSection = `
                <div class="card shadow-sm">
                    <div class="card-header bg-white d-flex justify-content-between align-items-center">
                        <span class="fw-semibold">Wyniki zapytania</span>
                        <span class="badge bg-primary">${lastSqlConsoleState.rows.length} wierszy</span>
                    </div>
                    <div class="table-responsive">
                        <table class="table table-striped table-hover table-sm align-middle mb-0">
                            <thead class="table-dark"><tr>${head}</tr></thead>
                            <tbody>${body}</tbody>
                        </table>
                    </div>
                </div>`;
        } else {
            resultSection = `<div class="alert alert-info mb-0">${escapeHtml(lastSqlConsoleState.info || "Brak wyników.")}</div>`;
        }

        const html = `
            <div class="d-flex flex-wrap justify-content-between align-items-center mb-3 gap-2">
                <div>
                    <h1 class="h3 mb-0"><i class="bi bi-terminal me-2 text-primary"></i>Konsola SQL (SQLite w przeglądarce)</h1>
                    <p class="text-muted small mb-0">Testuj własne zapytania <code>SELECT</code>, <code>JOIN</code> lub przeglądaj wszystkie 7 tabel bazy.</p>
                </div>
                <button type="button" id="btn-download-sqlite" class="btn btn-outline-dark">
                    <i class="bi bi-download me-1"></i>Pobierz bazę (.sqlite)
                </button>
            </div>

            <div class="card shadow-sm mb-4">
                <div class="card-body">
                    <div class="mb-2 small fw-semibold text-muted">Szybkie zapytania i tabele:</div>
                    <div class="d-flex flex-wrap gap-1 mb-3">${presetsHtml}</div>

                    <form id="sql-console-form">
                        <label for="sql-input" class="form-label fw-semibold">Zapytanie SQL</label>
                        <textarea id="sql-input" rows="7" class="form-control font-monospace small mb-3" spellcheck="false">${escapeHtml(lastSqlConsoleState.query)}</textarea>
                        <div class="d-flex flex-wrap justify-content-between align-items-center gap-2">
                            <span class="text-muted small">${lastSqlConsoleState.info && !lastSqlConsoleState.error ? escapeHtml(lastSqlConsoleState.info) : ""}</span>
                            <button type="submit" class="btn btn-primary">
                                <i class="bi bi-play-fill me-1"></i>Wykonaj SQL
                            </button>
                        </div>
                    </form>
                </div>
            </div>

            ${resultSection}
        `;

        renderHtml(html, "sql");

        document.getElementById("btn-download-sqlite").addEventListener("click", downloadSqlite);

        document.querySelectorAll("[data-preset-idx]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const idx = Number(btn.getAttribute("data-preset-idx"));
                const preset = SQL_PRESETS[idx];
                if (preset) {
                    runSqlConsoleQuery(preset.sql);
                    renderSqlConsole();
                }
            });
        });

        document.getElementById("sql-console-form").addEventListener("submit", (e) => {
            e.preventDefault();
            const sqlText = document.getElementById("sql-input").value;
            runSqlConsoleQuery(sqlText);
            renderSqlConsole();
        });
    }

    // =========================================================================
    // Dyspozytor routera
    // =========================================================================
    function renderRoute() {
        if (!getDb()) return;
        const { path, params } = parseHash();

        if (path === "/" || path === "/wytopy") {
            window.Odlewnia.renderWytopyList(params);
            return;
        }
        if (path === "/wytopy/nowy") {
            window.Odlewnia.renderWytopForm("nowy");
            return;
        }
        if (path === "/raporty") {
            renderRaporty();
            return;
        }
        if (path === "/sql") {
            renderSqlConsole();
            return;
        }

        let m = path.match(/^\/wytopy\/(\d+)$/);
        if (m) {
            window.Odlewnia.renderWytopDetail(Number(m[1]));
            return;
        }

        m = path.match(/^\/wytopy\/(\d+)\/edytuj$/);
        if (m) {
            window.Odlewnia.renderWytopForm("edycja", Number(m[1]));
            return;
        }

        m = path.match(/^\/wytopy\/(\d+)\/probki\/dodaj$/);
        if (m) {
            window.Odlewnia.renderProbkaForm(Number(m[1]));
            return;
        }

        pushFlash("Nieznana ścieżka — przekierowano na listę wytopów.", "warning");
        navigate("#/wytopy", true);
    }

    window.Odlewnia.renderRoute = renderRoute;

    // =========================================================================
    // Start aplikacji
    // =========================================================================
    document.addEventListener("DOMContentLoaded", async () => {
        const resetBtn = document.getElementById("btn-reset-db");
        if (resetBtn) {
            resetBtn.addEventListener("click", resetDatabase);
        }

        window.addEventListener("hashchange", renderRoute);

        try {
            await initDatabase();
            if (!window.location.hash) {
                window.location.hash = "#/wytopy";
            } else {
                renderRoute();
            }
        } catch (err) {
            const container = document.getElementById("app");
            container.innerHTML = `
                <div class="alert alert-danger shadow-sm">
                    <h1 class="h5 mb-2"><i class="bi bi-exclamation-octagon-fill me-2"></i>Nie udało się uruchomić bazy SQLite w przeglądarce</h1>
                    <p class="mb-2">Sprawdź połączenie z internetem (aplikacja pobiera silnik <code>sql.js</code> WebAssembly z jsDelivr CDN).</p>
                    <pre class="bg-light p-2 rounded small mb-0">${escapeHtml(err && err.message ? err.message : err)}</pre>
                </div>`;
        }
    });
})();
