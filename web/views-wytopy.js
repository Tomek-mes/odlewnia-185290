"use strict";

(() => {
    const {
        MELT_LIST_BASE_SQL, escapeHtml, fmtNum, fmtDateTime,
        parseDecimalInput, pushFlash, queryAll, queryOne,
        executeWrite, getLookupLists, navigate, renderHtml,
    } = window.Odlewnia;

    // =========================================================================
    // Widok 1: Lista wytopów (#/wytopy)
    // =========================================================================
    function renderWytopyList(queryParams) {
        const gatunekRaw = (queryParams.get("gatunek_id") || "").trim();
        const piecRaw = (queryParams.get("piec_id") || "").trim();
        const statusFiltru = (queryParams.get("status") || "").trim();

        const gatunekId = /^\d+$/.test(gatunekRaw) ? Number(gatunekRaw) : null;
        const piecId = /^\d+$/.test(piecRaw) ? Number(piecRaw) : null;

        const whereClauses = [];
        const params = [];
        if (gatunekId) {
            whereClauses.push("w.id_gatunku = ?");
            params.push(gatunekId);
        }
        if (piecId) {
            whereClauses.push("w.id_pieca = ?");
            params.push(piecId);
        }

        let havingClause = "";
        if (statusFiltru === "poza_norma") {
            havingClause = "HAVING liczba_odchylen > 0";
        } else if (statusFiltru === "brak_probki") {
            havingClause = "HAVING liczba_probek = 0";
        } else if (statusFiltru === "ok") {
            havingClause = "HAVING liczba_probek > 0 AND liczba_odchylen = 0";
        }

        const whereSql = whereClauses.length ? `WHERE ${whereClauses.join(" AND ")}` : "";
        const sql = `
            ${MELT_LIST_BASE_SQL}
            ${whereSql}
            GROUP BY
                w.id, w.numer_wytopu, w.data_wytopu, w.masa_ton,
                w.temperatura_spustu, w.uwagi,
                g.kod_gatunku, g.nazwa, pc.symbol, pc.nazwa
            ${havingClause}
            ORDER BY w.data_wytopu DESC, w.numer_wytopu DESC
        `;

        const wytopy = queryAll(sql, params);
        const { gatunki, piece } = getLookupLists();

        const stats = {
            liczba_wytopow: wytopy.length,
            suma_ton: wytopy.reduce((acc, r) => acc + Number(r.masa_ton || 0), 0),
            poza_norma: wytopy.filter((r) => Number(r.liczba_odchylen || 0) > 0).length,
            bez_probki: wytopy.filter((r) => Number(r.liczba_probek || 0) === 0).length,
        };

        const rowsHtml = wytopy.length
            ? wytopy
                  .map((w) => {
                      const odch = Number(w.liczba_odchylen || 0);
                      const prob = Number(w.liczba_probek || 0);
                      const rowClass = odch > 0 ? "table-danger" : prob === 0 ? "table-warning" : "";
                      let statusBadge = "";
                      if (odch > 0) {
                          statusBadge = `<span class="badge bg-danger"><i class="bi bi-exclamation-triangle-fill me-1"></i>POZA NORMĄ (${odch})</span>`;
                      } else if (prob === 0) {
                          statusBadge = `<span class="badge bg-warning text-dark"><i class="bi bi-hourglass-split me-1"></i>Brak próbki</span>`;
                      } else {
                          statusBadge = `<span class="badge bg-success"><i class="bi bi-check-circle-fill me-1"></i>W normie</span>`;
                      }
                      return `
                        <tr class="${rowClass}">
                            <td class="fw-semibold">
                                <a href="#/wytopy/${w.id}" class="text-decoration-none">${escapeHtml(w.numer_wytopu)}</a>
                            </td>
                            <td>${escapeHtml(fmtDateTime(w.data_wytopu))}</td>
                            <td>
                                <span class="badge bg-secondary">${escapeHtml(w.kod_gatunku)}</span>
                                <span class="d-none d-xl-inline text-muted small ms-1">${escapeHtml(w.nazwa_gatunku)}</span>
                            </td>
                            <td>${escapeHtml(w.symbol_pieca)}</td>
                            <td class="text-end">${fmtNum(w.masa_ton, 3)}</td>
                            <td class="text-end">${fmtNum(w.temperatura_spustu, 1)}</td>
                            <td class="text-center">${prob}</td>
                            <td class="text-center">${statusBadge}</td>
                            <td class="text-end text-nowrap">
                                <a href="#/wytopy/${w.id}" class="btn btn-sm btn-outline-primary">Szczegóły</a>
                                <a href="#/wytopy/${w.id}/edytuj" class="btn btn-sm btn-outline-secondary">Edytuj</a>
                            </td>
                        </tr>`;
                  })
                  .join("")
            : `<tr><td colspan="9" class="text-center text-muted py-4">Brak wytopów spełniających wybrane kryteria filtrowania.</td></tr>`;

        const html = `
            <div class="d-flex flex-wrap justify-content-between align-items-center mb-3 gap-2">
                <div>
                    <h1 class="h3 mb-0">Rejestr wytopów</h1>
                    <p class="text-muted small mb-0">Przegląd przeprowadzonych wytopów z kontrolą zgodności składu chemicznego.</p>
                </div>
                <div class="d-flex flex-wrap gap-2">
                    <a href="#/raporty" class="btn btn-outline-secondary">
                        <i class="bi bi-file-earmark-bar-graph me-1"></i>Raporty
                    </a>
                    <a href="#/sql" class="btn btn-outline-dark">
                        <i class="bi bi-terminal me-1"></i>Konsola SQL
                    </a>
                    <a href="#/wytopy/nowy" class="btn btn-primary">
                        <i class="bi bi-plus-lg me-1"></i>Dodaj wytop
                    </a>
                </div>
            </div>

            <div class="row g-3 mb-4">
                <div class="col-6 col-md-3">
                    <div class="card shadow-sm kpi-card h-100">
                        <div class="card-body py-3">
                            <div class="text-muted small">Wyświetlane wytopy</div>
                            <div class="fs-4 fw-bold">${stats.liczba_wytopow}</div>
                        </div>
                    </div>
                </div>
                <div class="col-6 col-md-3">
                    <div class="card shadow-sm kpi-card kpi-success h-100">
                        <div class="card-body py-3">
                            <div class="text-muted small">Łączna masa stopu</div>
                            <div class="fs-4 fw-bold">${fmtNum(stats.suma_ton, 3)} t</div>
                        </div>
                    </div>
                </div>
                <div class="col-6 col-md-3">
                    <div class="card shadow-sm kpi-card kpi-danger h-100">
                        <div class="card-body py-3">
                            <div class="text-muted small">Skład poza normą</div>
                            <div class="fs-4 fw-bold text-danger">${stats.poza_norma}</div>
                        </div>
                    </div>
                </div>
                <div class="col-6 col-md-3">
                    <div class="card shadow-sm kpi-card kpi-warning h-100">
                        <div class="card-body py-3">
                            <div class="text-muted small">Bez pobranej próbki</div>
                            <div class="fs-4 fw-bold text-warning-emphasis">${stats.bez_probki}</div>
                        </div>
                    </div>
                </div>
            </div>

            <div class="card shadow-sm mb-4">
                <div class="card-body">
                    <form id="filter-form" class="row g-3 align-items-end">
                        <div class="col-md-4">
                            <label for="gatunek_id" class="form-label small fw-semibold">Gatunek stopu</label>
                            <select id="gatunek_id" name="gatunek_id" class="form-select">
                                <option value="">-- Wszystkie gatunki --</option>
                                ${gatunki
                                    .map(
                                        (g) =>
                                            `<option value="${g.id}" ${gatunekId === g.id ? "selected" : ""}>${escapeHtml(g.kod_gatunku)} – ${escapeHtml(g.nazwa)}</option>`
                                    )
                                    .join("")}
                            </select>
                        </div>
                        <div class="col-md-3">
                            <label for="piec_id" class="form-label small fw-semibold">Piec topielny</label>
                            <select id="piec_id" name="piec_id" class="form-select">
                                <option value="">-- Wszystkie piece --</option>
                                ${piece
                                    .map(
                                        (pc) =>
                                            `<option value="${pc.id}" ${piecId === pc.id ? "selected" : ""}>${escapeHtml(pc.symbol)} (${escapeHtml(pc.status)})</option>`
                                    )
                                    .join("")}
                            </select>
                        </div>
                        <div class="col-md-3">
                            <label for="status" class="form-label small fw-semibold">Status analizy</label>
                            <select id="status" name="status" class="form-select">
                                <option value="" ${!statusFiltru ? "selected" : ""}>-- Wszystkie --</option>
                                <option value="poza_norma" ${statusFiltru === "poza_norma" ? "selected" : ""}>Tylko poza normą</option>
                                <option value="brak_probki" ${statusFiltru === "brak_probki" ? "selected" : ""}>Tylko bez próbki</option>
                                <option value="ok" ${statusFiltru === "ok" ? "selected" : ""}>Tylko w normie (OK)</option>
                            </select>
                        </div>
                        <div class="col-md-2 d-flex gap-2">
                            <button type="submit" class="btn btn-dark w-100">
                                <i class="bi bi-funnel me-1"></i>Filtruj
                            </button>
                            <a href="#/wytopy" class="btn btn-outline-secondary" title="Wyczyść filtry">
                                <i class="bi bi-x-lg"></i>
                            </a>
                        </div>
                    </form>
                </div>
            </div>

            <div class="card shadow-sm">
                <div class="table-responsive">
                    <table class="table table-hover align-middle mb-0">
                        <thead class="table-dark">
                            <tr>
                                <th>Nr wytopu</th>
                                <th>Data spustu</th>
                                <th>Gatunek</th>
                                <th>Piec</th>
                                <th class="text-end">Masa [t]</th>
                                <th class="text-end">Temp. [°C]</th>
                                <th class="text-center">Próbki</th>
                                <th class="text-center">Status składu</th>
                                <th class="text-end">Akcje</th>
                            </tr>
                        </thead>
                        <tbody>${rowsHtml}</tbody>
                    </table>
                </div>
            </div>
        `;

        renderHtml(html, "wytopy");

        document.getElementById("filter-form").addEventListener("submit", (e) => {
            e.preventDefault();
            const fd = new FormData(e.currentTarget);
            const p = new URLSearchParams();
            for (const key of ["gatunek_id", "piec_id", "status"]) {
                const v = String(fd.get(key) || "").trim();
                if (v) p.set(key, v);
            }
            const qs = p.toString();
            navigate(qs ? `#/wytopy?${qs}` : "#/wytopy", true);
        });
    }

    // =========================================================================
    // Widok 2: Szczegóły wytopu (#/wytopy/<id>)
    // =========================================================================
    function renderWytopDetail(wytopId) {
        const wytop = queryOne(
            `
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
            WHERE w.id = ?
            `,
            [wytopId]
        );

        if (!wytop) {
            pushFlash("Nie znaleziono wytopu o podanym identyfikatorze.", "warning");
            navigate("#/wytopy", true);
            return;
        }

        const normy = queryAll(
            "SELECT pierwiastek, min_procent, max_procent FROM normy_skladu WHERE id_gatunku = ? ORDER BY pierwiastek ASC",
            [wytop.id_gatunku]
        );

        const probki = queryAll(
            "SELECT id, kod_probki, data_pobrania FROM probki WHERE id_wytopu = ? ORDER BY data_pobrania ASC, kod_probki ASC",
            [wytopId]
        );

        const wynikiRows = queryAll(
            `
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
                ON ns.id_gatunku = ?
               AND ns.pierwiastek = wa.pierwiastek
            WHERE p.id_wytopu = ?
            ORDER BY wa.id_probki ASC, wa.pierwiastek ASC
            `,
            [wytop.id_gatunku, wytopId]
        );

        const wynikiByProbka = new Map();
        for (const p of probki) {
            wynikiByProbka.set(p.id, []);
        }
        let maOdchylenia = false;
        for (const row of wynikiRows) {
            if (!wynikiByProbka.has(row.id_probki)) {
                wynikiByProbka.set(row.id_probki, []);
            }
            wynikiByProbka.get(row.id_probki).push(row);
            if (row.status_normy === "PONIŻEJ MIN" || row.status_normy === "POWYŻEJ MAX") {
                maOdchylenia = true;
            }
        }

        const odlewy = queryAll(
            `
            SELECT
                id,
                nazwa_odlewu,
                liczba_sztuk,
                masa_jednostkowa_kg,
                ROUND(liczba_sztuk * masa_jednostkowa_kg, 2) AS masa_laczna_kg
            FROM odlewy
            WHERE id_wytopu = ?
            ORDER BY id ASC
            `,
            [wytopId]
        );

        const sumaOdlewowKg = odlewy.reduce((acc, o) => acc + Number(o.masa_laczna_kg || 0), 0);
        const masaWytopuKg = Number(wytop.masa_ton) * 1000;
        const uzyskProcent = masaWytopuKg > 0 ? ((sumaOdlewowKg / masaWytopuKg) * 100).toFixed(1) : "0.0";

        let headerBadge = `<span class="badge bg-success fs-6">Skład w normie</span>`;
        if (maOdchylenia) {
            headerBadge = `<span class="badge bg-danger fs-6">POZA NORMĄ</span>`;
        } else if (!probki.length) {
            headerBadge = `<span class="badge bg-warning text-dark fs-6">Brak próbki</span>`;
        }

        const probkiHtml = !probki.length
            ? `<div class="alert alert-warning mb-0">
                    <i class="bi bi-exclamation-circle me-1"></i>
                    Dla tego wytopu nie zarejestrowano jeszcze żadnej próbki laboratoryjnej.
                    <a href="#/wytopy/${wytop.id}/probki/dodaj" class="alert-link">Dodaj próbkę teraz</a>.
               </div>`
            : probki
                  .map((p) => {
                      const rows = wynikiByProbka.get(p.id) || [];
                      const bodyRows = rows.length
                          ? rows
                                .map((wRow) => {
                                    const bad = wRow.status_normy === "PONIŻEJ MIN" || wRow.status_normy === "POWYŻEJ MAX";
                                    let ocena = `<span class="badge bg-secondary">Poza normą gatunku</span>`;
                                    if (wRow.status_normy === "OK") {
                                        ocena = `<span class="badge bg-success">OK</span>`;
                                    } else if (bad) {
                                        ocena = `<span class="badge bg-danger">POZA NORMĄ (${escapeHtml(wRow.status_normy)})</span>`;
                                    }
                                    return `
                                        <tr class="${bad ? "table-danger" : ""}">
                                            <td class="fw-bold">${escapeHtml(wRow.pierwiastek)}</td>
                                            <td class="text-end fw-semibold">${fmtNum(wRow.zawartosc_procent, 3)}</td>
                                            <td class="text-end">${wRow.min_procent !== null ? fmtNum(wRow.min_procent, 3) : "—"}</td>
                                            <td class="text-end">${wRow.max_procent !== null ? fmtNum(wRow.max_procent, 3) : "—"}</td>
                                            <td class="text-center">${ocena}</td>
                                        </tr>`;
                                })
                                .join("")
                          : `<tr><td colspan="5" class="text-center text-muted py-2">Brak wpisanych wyników analizy dla tej próbki.</td></tr>`;

                      return `
                        <div class="border rounded mb-3">
                            <div class="bg-light px-3 py-2 border-bottom d-flex justify-content-between align-items-center">
                                <div><strong>Próbka ${escapeHtml(p.kod_probki)}</strong></div>
                                <span class="text-muted small">Data pobrania: ${escapeHtml(fmtDateTime(p.data_pobrania))}</span>
                            </div>
                            <div class="table-responsive">
                                <table class="table table-sm align-middle mb-0">
                                    <thead class="table-light">
                                        <tr>
                                            <th>Pierwiastek</th>
                                            <th class="text-end">Wynik [%]</th>
                                            <th class="text-end">Norma min [%]</th>
                                            <th class="text-end">Norma max [%]</th>
                                            <th class="text-center">Ocena</th>
                                        </tr>
                                    </thead>
                                    <tbody>${bodyRows}</tbody>
                                </table>
                            </div>
                        </div>`;
                  })
                  .join("");

        const odlewyRowsHtml = odlewy.length
            ? odlewy
                  .map(
                      (o) => `
                    <tr>
                        <td>${escapeHtml(o.nazwa_odlewu)}</td>
                        <td class="text-end">${o.liczba_sztuk}</td>
                        <td class="text-end">${fmtNum(o.masa_jednostkowa_kg, 2)}</td>
                        <td class="text-end fw-semibold">${fmtNum(o.masa_laczna_kg, 2)}</td>
                    </tr>`
                  )
                  .join("")
            : `<tr><td colspan="4" class="text-center text-muted py-3">Brak zarejestrowanych odlewów dla tego wytopu.</td></tr>`;

        const html = `
            <div class="d-flex flex-wrap justify-content-between align-items-center mb-3 gap-2">
                <div>
                    <nav aria-label="breadcrumb">
                        <ol class="breadcrumb small mb-1">
                            <li class="breadcrumb-item"><a href="#/wytopy">Lista wytopów</a></li>
                            <li class="breadcrumb-item active">${escapeHtml(wytop.numer_wytopu)}</li>
                        </ol>
                    </nav>
                    <h1 class="h3 mb-0 d-flex align-items-center gap-2">
                        Wytop ${escapeHtml(wytop.numer_wytopu)}
                        ${headerBadge}
                    </h1>
                </div>
                <div class="d-flex flex-wrap gap-2">
                    <a href="#/wytopy/${wytop.id}/probki/dodaj" class="btn btn-success">
                        <i class="bi bi-eyedropper me-1"></i>Dodaj próbkę i analizę
                    </a>
                    <a href="#/wytopy/${wytop.id}/edytuj" class="btn btn-outline-primary">
                        <i class="bi bi-pencil-square me-1"></i>Edytuj wytop
                    </a>
                    <button type="button" id="btn-delete-wytop" class="btn btn-outline-danger">
                        <i class="bi bi-trash me-1"></i>Usuń
                    </button>
                </div>
            </div>

            <div class="row g-3 mb-4">
                <div class="col-lg-4">
                    <div class="card shadow-sm h-100">
                        <div class="card-header bg-dark text-white fw-semibold">
                            <i class="bi bi-info-circle me-1"></i>Parametry wytopu
                        </div>
                        <div class="card-body">
                            <dl class="row mb-0">
                                <dt class="col-6 text-muted">Data spustu:</dt>
                                <dd class="col-6">${escapeHtml(fmtDateTime(wytop.data_wytopu))}</dd>
                                <dt class="col-6 text-muted">Masa stopu:</dt>
                                <dd class="col-6 fw-semibold">${fmtNum(wytop.masa_ton, 3)} t</dd>
                                <dt class="col-6 text-muted">Temp. spustu:</dt>
                                <dd class="col-6 fw-semibold">${fmtNum(wytop.temperatura_spustu, 1)} °C</dd>
                                <dt class="col-12 text-muted mt-2">Uwagi technologiczne:</dt>
                                <dd class="col-12 mb-0">${escapeHtml(wytop.uwagi || "— brak uwag —")}</dd>
                            </dl>
                        </div>
                    </div>
                </div>

                <div class="col-lg-4">
                    <div class="card shadow-sm h-100">
                        <div class="card-header bg-secondary text-white fw-semibold">
                            <i class="bi bi-fire me-1"></i>Piec topielny
                        </div>
                        <div class="card-body">
                            <dl class="row mb-0">
                                <dt class="col-5 text-muted">Symbol:</dt>
                                <dd class="col-7 fw-semibold">${escapeHtml(wytop.symbol_pieca)}</dd>
                                <dt class="col-5 text-muted">Nazwa:</dt>
                                <dd class="col-7">${escapeHtml(wytop.nazwa_pieca)}</dd>
                                <dt class="col-5 text-muted">Typ:</dt>
                                <dd class="col-7">${escapeHtml(wytop.typ_pieca)}</dd>
                                <dt class="col-5 text-muted">Pojemność:</dt>
                                <dd class="col-7">${fmtNum(wytop.pojemnosc_pieca, 2)} t</dd>
                                <dt class="col-5 text-muted">Status:</dt>
                                <dd class="col-7 mb-0">
                                    <span class="badge ${wytop.status_pieca === "Aktywny" ? "bg-success" : "bg-warning text-dark"}">
                                        ${escapeHtml(wytop.status_pieca)}
                                    </span>
                                </dd>
                            </dl>
                        </div>
                    </div>
                </div>

                <div class="col-lg-4">
                    <div class="card shadow-sm h-100">
                        <div class="card-header bg-primary text-white fw-semibold">
                            <i class="bi bi-layers me-1"></i>Gatunek stopu i norma
                        </div>
                        <div class="card-body">
                            <div class="fw-bold">${escapeHtml(wytop.kod_gatunku)} – ${escapeHtml(wytop.nazwa_gatunku)}</div>
                            <p class="small text-muted mb-2">${escapeHtml(wytop.opis_gatunku)}</p>
                            <div class="d-flex flex-wrap gap-1">
                                ${normy
                                    .map(
                                        (n) => `<span class="badge bg-light text-dark border">
                                            <strong>${escapeHtml(n.pierwiastek)}:</strong> ${fmtNum(n.min_procent, 3)}–${fmtNum(n.max_procent, 3)}%
                                        </span>`
                                    )
                                    .join("")}
                            </div>
                        </div>
                    </div>
                </div>
            </div>

            <div class="card shadow-sm mb-4">
                <div class="card-header d-flex justify-content-between align-items-center bg-white">
                    <h2 class="h5 mb-0">
                        <i class="bi bi-eyedropper me-1 text-primary"></i>Próbki i wyniki analizy chemicznej (${probki.length})
                    </h2>
                    <a href="#/wytopy/${wytop.id}/probki/dodaj" class="btn btn-sm btn-success">
                        <i class="bi bi-plus-lg me-1"></i>Dodaj próbkę
                    </a>
                </div>
                <div class="card-body">${probkiHtml}</div>
            </div>

            <div class="card shadow-sm">
                <div class="card-header bg-white d-flex flex-wrap justify-content-between align-items-center gap-2">
                    <h2 class="h5 mb-0">
                        <i class="bi bi-box-seam me-1 text-primary"></i>Odlewy powstałe z wytopu (${odlewy.length})
                    </h2>
                    <span class="badge bg-light text-dark border fs-6">
                        Masa odlewów: ${fmtNum(sumaOdlewowKg, 1)} kg (uzysk: ${uzyskProcent}%)
                    </span>
                </div>
                <div class="table-responsive">
                    <table class="table table-striped align-middle mb-0">
                        <thead class="table-light">
                            <tr>
                                <th>Nazwa odlewu</th>
                                <th class="text-end">Liczba sztuk</th>
                                <th class="text-end">Masa jednostkowa [kg]</th>
                                <th class="text-end">Masa łączna [kg]</th>
                            </tr>
                        </thead>
                        <tbody>${odlewyRowsHtml}</tbody>
                    </table>
                </div>
                <div class="card-footer bg-light">
                    <form id="odlew-form" class="row g-2 align-items-end" novalidate>
                        <div class="col-md-5">
                            <label class="form-label small fw-semibold mb-1">Dodaj nową partię odlewów – nazwa</label>
                            <input type="text" name="nazwa_odlewu" class="form-control form-control-sm" placeholder="np. Korpus pompy DN150" required>
                        </div>
                        <div class="col-md-2">
                            <label class="form-label small fw-semibold mb-1">Liczba sztuk</label>
                            <input type="number" name="liczba_sztuk" min="1" class="form-control form-control-sm" placeholder="np. 12" required>
                        </div>
                        <div class="col-md-3">
                            <label class="form-label small fw-semibold mb-1">Masa jednostkowa [kg]</label>
                            <input type="number" step="0.01" min="0.01" name="masa_jednostkowa_kg" class="form-control form-control-sm" placeholder="np. 82.50" required>
                        </div>
                        <div class="col-md-2">
                            <button type="submit" class="btn btn-sm btn-primary w-100">
                                <i class="bi bi-plus-lg me-1"></i>Dodaj odlew
                            </button>
                        </div>
                    </form>
                </div>
            </div>
        `;

        renderHtml(html, "wytopy");

        document.getElementById("btn-delete-wytop").addEventListener("click", () => {
            if (!window.confirm(`Czy na pewno usunąć wytop ${wytop.numer_wytopu} wraz z próbkami i odlewami?`)) {
                return;
            }
            executeWrite("DELETE FROM wytopy WHERE id = ?", [wytopId]);
            pushFlash(`Usunięto wytop ${wytop.numer_wytopu}.`, "info");
            navigate("#/wytopy", true);
        });

        document.getElementById("odlew-form").addEventListener("submit", (e) => {
            e.preventDefault();
            const fd = new FormData(e.currentTarget);
            const nazwaOdlewu = String(fd.get("nazwa_odlewu") || "").trim();
            const sztukiRaw = String(fd.get("liczba_sztuk") || "").trim();
            const masaRaw = String(fd.get("masa_jednostkowa_kg") || "").trim();

            const errors = [];
            if (!nazwaOdlewu) {
                errors.push("Nazwa odlewu jest wymagana.");
            }
            const liczbaSztuk = /^\d+$/.test(sztukiRaw) ? Number(sztukiRaw) : 0;
            if (liczbaSztuk <= 0) {
                errors.push("Liczba sztuk musi być dodatnią liczbą całkowitą.");
            }
            const parsedMasa = parseDecimalInput(masaRaw, "Masa jednostkowa [kg]");
            if (parsedMasa.error) {
                errors.push(parsedMasa.error);
            } else if (parsedMasa.value <= 0) {
                errors.push("Masa jednostkowa musi być większa od zera.");
            }

            if (errors.length) {
                errors.forEach((msg) => pushFlash(msg, "danger"));
                renderWytopDetail(wytopId);
                return;
            }

            executeWrite(
                "INSERT INTO odlewy (id_wytopu, nazwa_odlewu, liczba_sztuk, masa_jednostkowa_kg) VALUES (?, ?, ?, ?)",
                [wytopId, nazwaOdlewu, liczbaSztuk, parsedMasa.value]
            );
            pushFlash(`Dodano odlew „${nazwaOdlewu}” (${liczbaSztuk} szt.).`, "success");
            renderWytopDetail(wytopId);
        });
    }

    Object.assign(window.Odlewnia, { renderWytopyList, renderWytopDetail });
})();
