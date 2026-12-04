"use strict";

(() => {
    const {
        escapeHtml, fmtNum, toDatetimeLocalValue, nowDatetimeLocal,
        parseDecimalInput, parseDatetimeLocalInput, pushFlash, getDb,
        queryAll, queryOne, executeWrite, executeTransaction,
        getLookupLists, navigate, renderHtml,
    } = window.Odlewnia;

    // =========================================================================
    // Widok 3: Dodawanie i edycja wytopu (#/wytopy/nowy, #/wytopy/<id>/edytuj)
    // =========================================================================
    function validateWytopForm(fd) {
        const errors = [];
        const numerWytopu = String(fd.get("numer_wytopu") || "").trim();
        const idGatunkuRaw = String(fd.get("id_gatunku") || "").trim();
        const idPiecaRaw = String(fd.get("id_pieca") || "").trim();
        const dataRaw = String(fd.get("data_wytopu") || "").trim();
        const masaRaw = String(fd.get("masa_ton") || "").trim();
        const tempRaw = String(fd.get("temperatura_spustu") || "").trim();
        const uwagi = String(fd.get("uwagi") || "").trim();

        if (!numerWytopu) {
            errors.push("Numer wytopu jest wymagany.");
        } else if (numerWytopu.length > 30) {
            errors.push("Numer wytopu może mieć maksymalnie 30 znaków.");
        }

        const idGatunku = /^\d+$/.test(idGatunkuRaw) ? Number(idGatunkuRaw) : null;
        if (!idGatunku) {
            errors.push("Wybierz gatunek stopu.");
        }

        const idPieca = /^\d+$/.test(idPiecaRaw) ? Number(idPiecaRaw) : null;
        if (!idPieca) {
            errors.push("Wybierz piec topielny.");
        }

        const parsedDate = parseDatetimeLocalInput(dataRaw, "Data i godzina wytopu");
        if (parsedDate.error) {
            errors.push(parsedDate.error);
        }

        const parsedMasa = parseDecimalInput(masaRaw, "Masa wytopu [t]");
        if (parsedMasa.error) {
            errors.push(parsedMasa.error);
        } else if (parsedMasa.value <= 0) {
            errors.push("Masa wytopu musi być większa od 0 ton.");
        }

        const parsedTemp = parseDecimalInput(tempRaw, "Temperatura spustu [°C]");
        if (parsedTemp.error) {
            errors.push(parsedTemp.error);
        } else if (parsedTemp.value < 1100 || parsedTemp.value > 1850) {
            errors.push("Temperatura spustu musi mieścić się w przedziale 1100–1850 °C.");
        }

        if (uwagi && uwagi.length > 255) {
            errors.push("Uwagi mogą mieć maksymalnie 255 znaków.");
        }

        return {
            cleaned: {
                numer_wytopu: numerWytopu,
                id_gatunku: idGatunku,
                id_pieca: idPieca,
                data_wytopu: parsedDate.value,
                data_wytopu_input: dataRaw,
                masa_ton: parsedMasa.value,
                masa_ton_input: masaRaw,
                temperatura_spustu: parsedTemp.value,
                temperatura_spustu_input: tempRaw,
                uwagi: uwagi,
            },
            errors,
        };
    }

    function renderWytopForm(tryb, wytopId = null, overrideFormData = null) {
        let formData = overrideFormData;
        if (!formData) {
            if (tryb === "edycja") {
                const wytop = queryOne("SELECT * FROM wytopy WHERE id = ?", [wytopId]);
                if (!wytop) {
                    pushFlash("Nie znaleziono wytopu do edycji.", "warning");
                    navigate("#/wytopy", true);
                    return;
                }
                formData = {
                    id: wytop.id,
                    numer_wytopu: wytop.numer_wytopu,
                    id_gatunku: Number(wytop.id_gatunku),
                    id_pieca: Number(wytop.id_pieca),
                    data_wytopu_input: toDatetimeLocalValue(wytop.data_wytopu),
                    masa_ton_input: String(wytop.masa_ton),
                    temperatura_spustu_input: String(wytop.temperatura_spustu),
                    uwagi: wytop.uwagi || "",
                };
            } else {
                formData = {
                    numer_wytopu: "",
                    id_gatunku: null,
                    id_pieca: null,
                    data_wytopu_input: nowDatetimeLocal(),
                    masa_ton_input: "",
                    temperatura_spustu_input: "",
                    uwagi: "",
                };
            }
        }

        const { gatunki, piece } = getLookupLists();
        const isEdit = tryb === "edycja";
        const cancelUrl = isEdit ? `#/wytopy/${wytopId}` : "#/wytopy";

        const html = `
            <div class="row justify-content-center">
                <div class="col-lg-8">
                    <div class="card shadow-sm">
                        <div class="card-header bg-dark text-white">
                            <h1 class="h5 mb-0">
                                ${
                                    isEdit
                                        ? `<i class="bi bi-pencil-square me-2"></i>Edycja wytopu ${escapeHtml(formData.numer_wytopu)}`
                                        : `<i class="bi bi-plus-circle me-2"></i>Dodawanie nowego wytopu`
                                }
                            </h1>
                        </div>
                        <div class="card-body">
                            <form id="wytop-form" novalidate>
                                <div class="row g-3">
                                    <div class="col-md-6">
                                        <label for="numer_wytopu" class="form-label fw-semibold">Numer wytopu *</label>
                                        <input type="text" id="numer_wytopu" name="numer_wytopu" class="form-control"
                                               maxlength="30" required placeholder="np. W-2026-043"
                                               value="${escapeHtml(formData.numer_wytopu || "")}">
                                    </div>
                                    <div class="col-md-6">
                                        <label for="data_wytopu" class="form-label fw-semibold">Data i godzina spustu *</label>
                                        <input type="datetime-local" id="data_wytopu" name="data_wytopu" class="form-control" required
                                               value="${escapeHtml(formData.data_wytopu_input || "")}">
                                    </div>
                                    <div class="col-md-6">
                                        <label for="id_gatunku" class="form-label fw-semibold">Gatunek stopu *</label>
                                        <select id="id_gatunku" name="id_gatunku" class="form-select" required>
                                            <option value="">-- Wybierz gatunek --</option>
                                            ${gatunki
                                                .map(
                                                    (g) =>
                                                        `<option value="${g.id}" ${Number(formData.id_gatunku) === g.id ? "selected" : ""}>${escapeHtml(g.kod_gatunku)} – ${escapeHtml(g.nazwa)}</option>`
                                                )
                                                .join("")}
                                        </select>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="id_pieca" class="form-label fw-semibold">Piec topielny *</label>
                                        <select id="id_pieca" name="id_pieca" class="form-select" required>
                                            <option value="">-- Wybierz piec --</option>
                                            ${piece
                                                .map(
                                                    (pc) =>
                                                        `<option value="${pc.id}" ${Number(formData.id_pieca) === pc.id ? "selected" : ""}>${escapeHtml(pc.symbol)} – ${escapeHtml(pc.nazwa)} (${fmtNum(pc.pojemnosc_ton, 1)} t, ${escapeHtml(pc.status)})</option>`
                                                )
                                                .join("")}
                                        </select>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="masa_ton" class="form-label fw-semibold">Masa wytopu [t] *</label>
                                        <input type="number" id="masa_ton" name="masa_ton" class="form-control"
                                               step="0.001" min="0.001" required placeholder="np. 3.250"
                                               value="${escapeHtml(formData.masa_ton_input || "")}">
                                        <div class="form-text">Podaj masę w tonach (np. 2.850 t = 2850 kg).</div>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="temperatura_spustu" class="form-label fw-semibold">Temperatura spustu [°C] *</label>
                                        <input type="number" id="temperatura_spustu" name="temperatura_spustu" class="form-control"
                                               step="0.1" min="1100" max="1850" required placeholder="np. 1425.0"
                                               value="${escapeHtml(formData.temperatura_spustu_input || "")}">
                                        <div class="form-text">Dopuszczalny zakres technologiczny: 1100–1850 °C.</div>
                                    </div>
                                    <div class="col-12">
                                        <label for="uwagi" class="form-label fw-semibold">Uwagi technologiczne</label>
                                        <textarea id="uwagi" name="uwagi" class="form-control" rows="3" maxlength="255"
                                                  placeholder="Opcjonalne uwagi mistrza zmiany...">${escapeHtml(formData.uwagi || "")}</textarea>
                                    </div>
                                </div>
                                <hr class="my-4">
                                <div class="d-flex justify-content-between">
                                    <a href="${cancelUrl}" class="btn btn-outline-secondary">Anuluj</a>
                                    <button type="submit" class="btn btn-primary px-4">
                                        <i class="bi bi-check-lg me-1"></i>${isEdit ? "Zapisz zmiany" : "Utwórz wytop"}
                                    </button>
                                </div>
                            </form>
                        </div>
                    </div>
                </div>
            </div>
        `;

        renderHtml(html, isEdit ? "wytopy" : "nowy");

        document.getElementById("wytop-form").addEventListener("submit", (e) => {
            e.preventDefault();
            const { cleaned, errors } = validateWytopForm(new FormData(e.currentTarget));
            if (!errors.length) {
                try {
                    if (isEdit) {
                        executeWrite(
                            `
                            UPDATE wytopy
                            SET numer_wytopu = ?,
                                id_gatunku = ?,
                                id_pieca = ?,
                                data_wytopu = ?,
                                masa_ton = ?,
                                temperatura_spustu = ?,
                                uwagi = ?
                            WHERE id = ?
                            `,
                            [
                                cleaned.numer_wytopu,
                                cleaned.id_gatunku,
                                cleaned.id_pieca,
                                cleaned.data_wytopu,
                                cleaned.masa_ton,
                                cleaned.temperatura_spustu,
                                cleaned.uwagi || null,
                                wytopId,
                            ]
                        );
                        pushFlash(`Zaktualizowano dane wytopu ${cleaned.numer_wytopu}.`, "success");
                        navigate(`#/wytopy/${wytopId}`, true);
                        return;
                    }
                    const newId = executeWrite(
                        `
                        INSERT INTO wytopy (
                            numer_wytopu, id_gatunku, id_pieca, data_wytopu,
                            masa_ton, temperatura_spustu, uwagi
                        ) VALUES (?, ?, ?, ?, ?, ?, ?)
                        `,
                        [
                            cleaned.numer_wytopu,
                            cleaned.id_gatunku,
                            cleaned.id_pieca,
                            cleaned.data_wytopu,
                            cleaned.masa_ton,
                            cleaned.temperatura_spustu,
                            cleaned.uwagi || null,
                        ]
                    );
                    pushFlash(`Dodano nowy wytop ${cleaned.numer_wytopu}.`, "success");
                    navigate(`#/wytopy/${newId}`, true);
                    return;
                } catch (err) {
                    const msg = String(err && err.message ? err.message : err);
                    if (msg.includes("UNIQUE") && msg.includes("numer_wytopu")) {
                        errors.push(`Wytop o numerze „${cleaned.numer_wytopu}” już istnieje w bazie.`);
                    } else {
                        errors.push(`Błąd integralności bazy danych: ${msg}`);
                    }
                }
            }

            errors.forEach((msg) => pushFlash(msg, "danger"));
            renderWytopForm(tryb, wytopId, cleaned);
        });
    }

    // =========================================================================
    // Widok 4: Dodawanie próbki i analizy (#/wytopy/<id>/probki/dodaj)
    // =========================================================================
    function renderProbkaForm(wytopId, overrideState = null) {
        const wytop = queryOne(
            `
            SELECT w.*, g.kod_gatunku, g.nazwa AS nazwa_gatunku
            FROM wytopy AS w
            INNER JOIN gatunki_stopow AS g ON g.id = w.id_gatunku
            WHERE w.id = ?
            `,
            [wytopId]
        );

        if (!wytop) {
            pushFlash("Nie znaleziono wytopu.", "warning");
            navigate("#/wytopy", true);
            return;
        }

        const normy = queryAll(
            "SELECT pierwiastek, min_procent, max_procent FROM normy_skladu WHERE id_gatunku = ? ORDER BY pierwiastek ASC",
            [wytop.id_gatunku]
        );

        let state = overrideState;
        if (!state) {
            const istniejace = queryOne("SELECT COUNT(*) AS cnt FROM probki WHERE id_wytopu = ?", [wytopId]);
            const nr = istniejace ? Number(istniejace.cnt || 0) : 0;
            const litera = String.fromCharCode("A".charCodeAt(0) + Math.min(nr, 25));
            const strippedNum = String(wytop.numer_wytopu).replace(/^W+/, "").replace(/^-+/, "");
            state = {
                kod_probki: `PR-${strippedNum}-${litera}`,
                data_pobrania: toDatetimeLocalValue(wytop.data_wytopu) || nowDatetimeLocal(),
                entered_values: {},
                extra_pierwiastek: "",
                extra_wartosc: "",
            };
        }

        const rowsHtml = normy
            .map((n) => {
                const midpoint = ((Number(n.min_procent) + Number(n.max_procent)) / 2).toFixed(3);
                const val = state.entered_values[n.pierwiastek] ?? "";
                return `
                    <tr>
                        <td class="fw-bold">${escapeHtml(n.pierwiastek)}</td>
                        <td class="text-center">${fmtNum(n.min_procent, 3)}</td>
                        <td class="text-center">${fmtNum(n.max_procent, 3)}</td>
                        <td>
                            <input type="number" step="0.001" min="0" max="100"
                                   name="el_${escapeHtml(n.pierwiastek)}"
                                   class="form-control form-control-sm"
                                   placeholder="np. ${midpoint}"
                                   value="${escapeHtml(val)}">
                        </td>
                    </tr>`;
            })
            .join("");

        const html = `
            <div class="row justify-content-center">
                <div class="col-lg-8">
                    <div class="card shadow-sm">
                        <div class="card-header bg-success text-white">
                            <h1 class="h5 mb-0">
                                <i class="bi bi-eyedropper me-2"></i>Nowa próbka i analiza chemiczna dla wytopu ${escapeHtml(wytop.numer_wytopu)}
                            </h1>
                        </div>
                        <div class="card-body">
                            <div class="alert alert-light border small mb-3">
                                <strong>Gatunek stopu:</strong> ${escapeHtml(wytop.kod_gatunku)} – ${escapeHtml(wytop.nazwa_gatunku)}.
                                Poniżej wyświetlono pierwiastki wraz z dopuszczalnym zakresem normy (min–max).
                            </div>

                            <form id="probka-form" novalidate>
                                <div class="row g-3 mb-4">
                                    <div class="col-md-6">
                                        <label for="kod_probki" class="form-label fw-semibold">Kod próbki *</label>
                                        <input type="text" id="kod_probki" name="kod_probki" class="form-control"
                                               maxlength="40" required value="${escapeHtml(state.kod_probki)}">
                                    </div>
                                    <div class="col-md-6">
                                        <label for="data_pobrania" class="form-label fw-semibold">Data i godzina pobrania *</label>
                                        <input type="datetime-local" id="data_pobrania" name="data_pobrania" class="form-control"
                                               required value="${escapeHtml(state.data_pobrania)}">
                                    </div>
                                </div>

                                <h2 class="h6 fw-bold mb-2">Wyniki analizy spektrometrycznej [% wag.]</h2>
                                <div class="table-responsive mb-3">
                                    <table class="table table-bordered align-middle">
                                        <thead class="table-light">
                                            <tr>
                                                <th>Pierwiastek</th>
                                                <th class="text-center">Norma min [%]</th>
                                                <th class="text-center">Norma max [%]</th>
                                                <th style="width: 220px;">Zmierzona zawartość [%]</th>
                                            </tr>
                                        </thead>
                                        <tbody>${rowsHtml}</tbody>
                                    </table>
                                </div>

                                <div class="row g-2 align-items-end mb-4">
                                    <div class="col-md-5">
                                        <label class="form-label small text-muted mb-1">Opcjonalny dodatkowy pierwiastek (symbol)</label>
                                        <input type="text" name="extra_pierwiastek" maxlength="10" class="form-control form-control-sm"
                                               placeholder="np. Cu, Mo, Ti" value="${escapeHtml(state.extra_pierwiastek)}">
                                    </div>
                                    <div class="col-md-4">
                                        <label class="form-label small text-muted mb-1">Zawartość [%]</label>
                                        <input type="number" step="0.001" min="0" max="100" name="extra_wartosc"
                                               class="form-control form-control-sm" placeholder="np. 0.150"
                                               value="${escapeHtml(state.extra_wartosc)}">
                                    </div>
                                </div>

                                <div class="d-flex justify-content-between">
                                    <a href="#/wytopy/${wytop.id}" class="btn btn-outline-secondary">Anuluj</a>
                                    <button type="submit" class="btn btn-success px-4">
                                        <i class="bi bi-check-lg me-1"></i>Zapisz próbkę i wyniki
                                    </button>
                                </div>
                            </form>
                        </div>
                    </div>
                </div>
            </div>
        `;

        renderHtml(html, "wytopy");

        document.getElementById("probka-form").addEventListener("submit", (e) => {
            e.preventDefault();
            const fd = new FormData(e.currentTarget);
            const errors = [];
            const kodProbki = String(fd.get("kod_probki") || "").trim();
            const dataRaw = String(fd.get("data_pobrania") || "").trim();

            if (!kodProbki) {
                errors.push("Kod próbki jest wymagany.");
            } else if (kodProbki.length > 40) {
                errors.push("Kod próbki może mieć maksymalnie 40 znaków.");
            }

            const parsedDate = parseDatetimeLocalInput(dataRaw, "Data pobrania próbki");
            if (parsedDate.error) {
                errors.push(parsedDate.error);
            }

            const wynikiDoZapisu = [];
            const enteredValues = {};
            for (const norma of normy) {
                const el = norma.pierwiastek;
                const rawVal = String(fd.get(`el_${el}`) || "").trim();
                enteredValues[el] = rawVal;
                if (!rawVal) continue;

                const parsed = parseDecimalInput(rawVal, `Zawartość ${el} [%]`);
                if (parsed.error) {
                    errors.push(parsed.error);
                } else if (parsed.value < 0 || parsed.value > 100) {
                    errors.push(`Zawartość pierwiastka ${el} musi mieścić się w zakresie 0–100%.`);
                } else {
                    wynikiDoZapisu.push([el, parsed.value]);
                }
            }

            const extraEl = String(fd.get("extra_pierwiastek") || "").trim();
            const extraValRaw = String(fd.get("extra_wartosc") || "").trim();
            if (extraEl || extraValRaw) {
                if (!extraEl) {
                    errors.push("Podaj symbol dodatkowego pierwiastka.");
                } else {
                    const parsed = parseDecimalInput(extraValRaw, `Zawartość ${extraEl} [%]`);
                    if (parsed.error) {
                        errors.push(parsed.error);
                    } else if (parsed.value < 0 || parsed.value > 100) {
                        errors.push(`Zawartość pierwiastka ${extraEl} musi mieścić się w zakresie 0–100%.`);
                    } else {
                        wynikiDoZapisu.push([extraEl, parsed.value]);
                    }
                }
            }

            if (!wynikiDoZapisu.length) {
                errors.push("Wprowadź co najmniej jeden wynik analizy chemicznej.");
            }

            if (!errors.length) {
                try {
                    executeTransaction(() => {
                        const insProbka = getDb().prepare(
                            "INSERT INTO probki (id_wytopu, kod_probki, data_pobrania) VALUES (?, ?, ?)"
                        );
                        try {
                            insProbka.bind([wytopId, kodProbki, parsedDate.value]);
                            insProbka.step();
                        } finally {
                            insProbka.free();
                        }
                        const idRow = queryOne("SELECT last_insert_rowid() AS id");
                        const probkaId = Number(idRow.id);

                        const insWynik = getDb().prepare(
                            "INSERT INTO wyniki_analizy (id_probki, pierwiastek, zawartosc_procent) VALUES (?, ?, ?)"
                        );
                        try {
                            for (const [pierwiastek, zawartosc] of wynikiDoZapisu) {
                                insWynik.bind([probkaId, pierwiastek, zawartosc]);
                                insWynik.step();
                                insWynik.reset();
                            }
                        } finally {
                            insWynik.free();
                        }
                    });

                    pushFlash(
                        `Dodano próbkę ${kodProbki} wraz z ${wynikiDoZapisu.length} wynikami analizy.`,
                        "success"
                    );
                    navigate(`#/wytopy/${wytopId}`, true);
                    return;
                } catch (err) {
                    const msg = String(err && err.message ? err.message : err);
                    if (msg.includes("UNIQUE")) {
                        errors.push(`Próbka o kodzie „${kodProbki}” (lub zduplikowany pierwiastek) już istnieje.`);
                    } else {
                        errors.push(`Błąd zapisu próbki: ${msg}`);
                    }
                }
            }

            errors.forEach((msg) => pushFlash(msg, "danger"));
            renderProbkaForm(wytopId, {
                kod_probki: kodProbki,
                data_pobrania: dataRaw,
                entered_values: enteredValues,
                extra_pierwiastek: extraEl,
                extra_wartosc: extraValRaw,
            });
        });
    }

    Object.assign(window.Odlewnia, { validateWytopForm, renderWytopForm, renderProbkaForm });
})();
