(function () {
    "use strict";
    var E = window.Etiketten;
    var T = window.EtikettenTransform || null;
    var C = window.EtikettenCatalog || null;
    var MAP_KEY = "etiketten.mapping.v1";
    var RULES_KEY = "etiketten.rules.v1";
    var MANUAL_KEY = "etiketten.manual.v1";

    var sheets = null; // [{name, rows}]
    var parsed = null;
    var current = []; // labels after split rules + manual rows
    var selected = new Set(); // selected line objects (bulk actions)
    var rowRefs = []; // [{line, tr, check}] for the editable table
    var manualMirror = []; // in-memory rows backed by localStorage
    var searchQuery = "";
    var mappingError = false;
    var splitMode = false;
    var toastTimer = null;
    var toastUndoFn = null;
    var catalog = null; // docs/products.json: exacte productnaam -> categorienaam
    // Originele (hoofdletter-)namen van categorien uit rules.json, keyed op
    // de genormeerde sleutel, zodat de wizard nette namen toont.
    var ruleDisplayNames = {};
    var catalogIssues = []; // waarschuwingen uit de catalogus-check

    function newId() {
        return Date.now() + "-" + Math.random().toString(36).slice(2, 8);
    }
    function copyLineObj(l) {
        var c = {};
        for (var k in l) {
            if (Object.prototype.hasOwnProperty.call(l, k)) c[k] = l[k];
        }
        return c;
    }
    // Every row the table shows: Excel lines first, manual rows after.
    function allRows() {
        return (parsed ? parsed.lines : []).concat(manualMirror);
    }
    function sameType(a, b) {
        return (
            E.norm(a.product) === E.norm(b.product) &&
            E.norm(a.category) === E.norm(b.category) &&
            (a.orderNo || "") === (b.orderNo || "") &&
            (a.customer || "") === (b.customer || "")
        );
    }

    var $ = function (id) {
        return document.getElementById(id);
    };

    function loadMap() {
        try {
            return JSON.parse(localStorage.getItem(MAP_KEY)) || {};
        } catch (e) {
            return {};
        }
    }
    function saveMap(m) {
        try {
            localStorage.setItem(MAP_KEY, JSON.stringify(m));
        } catch (e) {}
    }

    function loadRules() {
        try {
            return JSON.parse(localStorage.getItem(RULES_KEY)) || {};
        } catch (e) {
            return {};
        }
    }
    function saveRules(r) {
        try {
            localStorage.setItem(RULES_KEY, JSON.stringify(r));
        } catch (e) {}
    }

    // The shipped defaults (etiketten.rules.json) are loaded once at start.
    function loadRuleFile() {
        fetch("etiketten.rules.json", { cache: "no-cache" })
            .then(function (r) {
                return r.ok ? r.json() : null;
            })
            .then(function (json) {
                if (!json || typeof json !== "object" || Array.isArray(json))
                    return;
                var had = Object.keys(E.DEFAULT_RULES).length;
                Object.keys(json).forEach(function (k) {
                    E.DEFAULT_RULES[E.norm(k)] = json[k];
                });
                if (Object.keys(E.DEFAULT_RULES).length !== had && parsed)
                    refresh({ table: false });
            })
            .catch(function () {});
    }

    // ---- Catalogus + categorieregels (docs/instructions.md) ----
    // docs/products.json maps the exact product name to its category; the
    // catalogue is leading — unknown names are rejected explicitly, never
    // guessed. docs/rules.json decides per category how many labels an order
    // line becomes ("individual" -> N labels of 1, "grouped" -> 1 label of
    // N) and is converted to the rule-engine format (unit/single).
    function applyCatalog(parsed) {
        catalogIssues = [];
        if (!parsed || !parsed.lines || !parsed.lines.length) return;
        if (!catalog) {
            // Catalogus kon niet geladen worden (bijv. pagina als bestand
            // geopend: fetch naar docs/products.json blokkeert onder file://).
            catalogIssues.push(
                "Catalogus (products.json) is niet geladen — productnamen krijgen geen categorienaam. Open de pagina via een webserver (http), niet als bestand.",
            );
            return;
        }
        var unknown = [];
        var seenUnknown = {};
        var invalidAantal = 0;
        parsed.lines.forEach(function (l) {
            var raw = l.productRaw == null ? "" : String(l.productRaw);
            if (raw) {
                var cat = T
                    ? T.lookupCategory(catalog, raw)
                    : Object.prototype.hasOwnProperty.call(catalog, raw)
                      ? catalog[raw]
                      : null;
                if (cat != null) {
                    l.category = cat; // catalogue is leidend
                } else if (!seenUnknown[raw]) {
                    seenUnknown[raw] = true;
                    unknown.push(raw);
                }
            }
            if (T && T.validateAantal && T.validateAantal(l.qty) == null)
                invalidAantal++;
        });
        if (unknown.length)
            catalogIssues.push(
                unknown.length +
                    " onbekende productnaam in de catalogus: " +
                    unknown.slice(0, 5).join(", ") +
                    (unknown.length > 5 ? ", …" : "") +
                    " — deze regels krijgen geen categorienaam.",
            );
        if (invalidAantal)
            catalogIssues.push(
                invalidAantal +
                    " regel(n) met een ongeldig aantal (geen positief geheel getal).",
            );
    }

    function applyCatalogPayload(products, rules) {
        var changed = false;
        if (
            products &&
            typeof products === "object" &&
            !Array.isArray(products)
        ) {
            catalog = products;
            changed = true;
        }
        if (
            rules &&
            typeof rules === "object" &&
            !Array.isArray(rules) &&
            rules.categories
        ) {
            var engineRules = T ? T.rulesToEngine(rules, E.norm) : {};
            Object.keys(engineRules).forEach(function (k) {
                E.DEFAULT_RULES[k] = engineRules[k];
            });
            // Onthoud de originele (net geschreven) categorienaam voor
            // de wizard; de engine-sleutels zijn genormeerd (klein).
            Object.keys(rules.categories).forEach(function (orig) {
                ruleDisplayNames[E.norm(orig)] = orig;
            });
            changed = true;
        }
        return changed;
    }

    function loadCatalog() {
        if (C && applyCatalogPayload(C.products, C.rules)) return;
        if (!T || typeof T.lookupCategory !== "function") return;
        Promise.all(
            ["../docs/products.json", "../docs/rules.json"].map(function (u) {
                return fetch(u, { cache: "no-cache" }).then(function (r) {
                    return r.ok ? r.json() : null;
                });
            }),
        )
            .then(function (res) {
                if (!applyCatalogPayload(res[0], res[1])) return;
                if (parsed) {
                    applyCatalog(parsed);
                    renderTable();
                }
                refresh({ table: false });
            })
            .catch(function () {});
    }
    function loadManuals() {
        try {
            var v = JSON.parse(localStorage.getItem(MANUAL_KEY));
            return Array.isArray(v) ? v : [];
        } catch (e) {
            return [];
        }
    }
    function saveManuals(m) {
        try {
            localStorage.setItem(MANUAL_KEY, JSON.stringify(m));
        } catch (e) {}
    }

    function setStatus(msg, level) {
        var el = $("status");
        el.textContent = msg || "";
        el.className = "msg" + (level ? " " + level : "");
    }

    // ---- Menu popovers (verdeling, afdruk-instellingen) ----
    var openPopover = null;
    function setPopover(id, open) {
        var pop = $(id);
        if (!pop) return;
        if (open && openPopover && openPopover !== pop)
            setPopover(openPopover.id, false);
        var trigger = document.querySelector(
            '[aria-controls="' + id + '"]',
        );
        pop.hidden = !open;
        if (trigger)
            trigger.setAttribute("aria-expanded", open ? "true" : "false");
        if (open) {
            openPopover = pop;
            if (id === "rulesPopover") renderWizard();
            if (id === "printPopover") fillDates();
            var first =
                pop.id === "rulesPopover"
                    ? pop.querySelector('#rulesList input[type="radio"], #rulesList input[type="number"]')
                    : pop.querySelector("input, select");
            if (!first) first = pop.querySelector("button.btn");
            if (first) first.focus();
        } else {
            if (openPopover === pop) openPopover = null;
        }
    }
    function togglePopover(id) {
        setPopover(id, $(id).hidden);
    }
    function closeMenus() {
        if (openPopover) {
            var id = openPopover.id;
            setPopover(id, false);
        }
    }
    ["openRules", "openPrint"].forEach(function (id) {
        $(id).addEventListener("click", function (ev) {
            ev.stopPropagation();
            togglePopover(id === "openRules" ? "rulesPopover" : "printPopover");
        });
    });
    $("rulesClose").addEventListener("click", function () {
        setPopover("rulesPopover", false);
        $("openRules").focus();
    });
    $("printClose").addEventListener("click", function () {
        setPopover("printPopover", false);
        $("openPrint").focus();
    });
    document.addEventListener("click", function (ev) {
        if (!openPopover) return;
        if (openPopover.contains(ev.target)) return;
        var trigger = document.querySelector(
            '[aria-controls="' + openPopover.id + '"]',
        );
        if (trigger && trigger.contains(ev.target)) return;
        setPopover(openPopover.id, false);
    });
    document.addEventListener("keydown", function (ev) {
        if (ev.key === "Escape" && openPopover) {
            ev.stopPropagation();
            var id = openPopover.id;
            var trigger = document.querySelector('[aria-controls="' + id + '"]');
            setPopover(id, false);
            if (trigger) trigger.focus();
        }
    });

    // ---- Steps rail ----
    var stepLinks = null;
    function initSteps() {
        stepLinks = [$("stepLink1"), $("stepLink2"), $("stepLink3")];
        stepLinks.forEach(function (btn, i) {
            btn.addEventListener("click", function () {
                setCurrentStep(i + 1);
                var target = $("step" + (i + 1));
                if (target && !target.hidden)
                    target.scrollIntoView({
                        behavior: window.matchMedia("(prefers-reduced-motion: reduce)").matches
                            ? "auto"
                            : "smooth",
                        block: "start",
                    });
            });
        });
    }
    function setCurrentStep(n) {
        stepLinks.forEach(function (btn, i) {
            if (i === n - 1) btn.setAttribute("aria-current", "step");
            else btn.removeAttribute("aria-current");
        });
    }
    function setStepState(n, enabled, done) {
        var btn = stepLinks[n - 1];
        btn.disabled = !enabled;
        btn.classList.toggle("done", !!done);
    }

    // ---- Format select ----
    Object.keys(E.FORMATS).forEach(function (key) {
        var o = document.createElement("option");
        o.value = key;
        o.textContent = E.FORMATS[key].name;
        $("format").appendChild(o);
    });

    // ---- File loading ----
    var dropzone = $("dropzone");
    dropzone.addEventListener("click", function () {
        $("file").click();
    });
    dropzone.addEventListener("keydown", function (ev) {
        if (ev.key === "Enter" || ev.key === " " || ev.key === "Spacebar") {
            ev.preventDefault();
            $("file").click();
        }
    });
    ["dragenter", "dragover"].forEach(function (t) {
        dropzone.addEventListener(t, function (ev) {
            ev.preventDefault();
            dropzone.classList.add("drag");
        });
    });
    ["dragleave", "drop"].forEach(function (t) {
        dropzone.addEventListener(t, function () {
            dropzone.classList.remove("drag");
        });
    });
    dropzone.addEventListener("drop", function (ev) {
        ev.preventDefault();
        var f = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
        if (f) handleFile(f);
    });
    document.addEventListener("dragover", function (ev) {
        ev.preventDefault();
    });
    document.addEventListener("drop", function (ev) {
        ev.preventDefault();
    });
    $("file").addEventListener("change", function (ev) {
        var f = ev.target.files[0];
        ev.target.value = ""; // allow re-selecting the same file
        if (f) handleFile(f);
    });
    $("replaceFile").addEventListener("click", function () {
        $("file").click();
    });
    $("clearFile").addEventListener("click", function () {
        if (
            window.confirm("Bestand sluiten en alle rules van het bestand wissen?")
        )
            closeFile();
    });

    function handleFile(f) {
        var reader = new FileReader();
        reader.onerror = function () {
            setStatus("Bestand kon niet gelezen worden.", "error");
        };
        reader.onload = function () {
            try {
                var wb = XLSX.read(reader.result, { type: "array" });
                sheets = wb.SheetNames.map(function (n) {
                    return {
                        name: n,
                        rows: XLSX.utils.sheet_to_json(
                            wb.Sheets[n],
                            { header: 1, raw: true, defval: "" },
                        ),
                    };
                });
                $("fileName").textContent = f.name;
                $("fileBar").hidden = false;
                $("search").value = "";
                searchQuery = "";
                selected.clear();
                splitMode = false;
                parse();
            } catch (e) {
                sheets = null;
                setStatus(
                    "Dit bestand kon niet geopend worden. Is het een Excel-bestand?",
                    "error",
                );
            }
        };
        reader.readAsArrayBuffer(f);
    }

    function closeFile() {
        sheets = null;
        parsed = null;
        current = [];
        selected.clear();
        rowRefs = [];
        $("fileName").textContent = "";
        $("fileBar").hidden = true;
        $("search").value = "";
        searchQuery = "";
        splitMode = false;
        $("splitForm").hidden = true;
        closeMenus();
        $("mapping").hidden = true;
        $("resetMap").hidden = true;
        $("pages").textContent = "";
        $("summary").textContent = "";
        $("page-style").textContent = "";
        $("print").disabled = true;
        mappingError = false;
        setStepState(1, true, false);
        setStepState(3, false, false);
        setCurrentStep(1);
        renderTable();
        refresh();
    }

    function parse() {
        var stored = loadMap();
        updateResetButton();
        var extra = {};
        Object.keys(stored).forEach(function (field) {
            extra[field] = [E.norm(stored[field])];
        });
        parsed = E.parseWorkbook(sheets, extra);
        applyCatalog(parsed);

        var blocking = parsed.missing;
        renderMapping(blocking);
        mappingError = blocking.length > 0;
        if (blocking.length) {
            $("pages").textContent = "";
            $("summary").textContent = "";
            $("step2").hidden = !manualMirror.length;
            $("step3").hidden = true;
            $("print").disabled = true;
            setStepState(2, !!manualMirror.length, false);
            setStepState(3, false, false);
            setStepState(1, true, false);
            renderTable();
            refresh();
            return;
        }
        setStepState(1, true, true);
        $("step2").hidden = false;
        renderTable();
        refresh({ table: false });
        setCurrentStep(2);
    }

    // A handmatige regel omgezet in hetzelfde vorm als een orderregel.
    function manualToLine(m) {
        var key = m.pickupKey || "";
        var when = key
            ? key.slice(8, 10) + "/" + key.slice(5, 7) + "/" + key.slice(2, 4)
            : "";
        return {
            orderKey: m.orderNo || "handmatig",
            orderNo: m.orderNo || "",
            customer: m.customer || "",
            pickupText: when,
            pickupKey: key,
            time: "",
            product: m.product || "",
            qty: m.qty > 0 ? String(m.qty) : "",
            variant: "",
            remark: m.remark || "",
            category: m.category || "",
            manual: true,
            manualId: m.id,
        };
    }
    // Table row -> localStorage record.
    function toRecord(line) {
        var n = parseInt(line.qty, 10);
        return {
            id: line.manualId,
            product: line.product || "",
            category: line.category || "",
            qty: isNaN(n) || n <= 0 ? 1 : n,
            customer: line.customer || "",
            pickupKey: line.pickupKey || "",
            orderNo: line.orderNo || "",
            remark: line.remark || "",
        };
    }
    function syncStore() {
        saveManuals(manualMirror.map(toRecord));
    }

    // Bouwt de labellijst: orderregels + handmatige regels,
    // uitgesplitst volgens de regels per categorie.
    function refresh(opts) {
        opts = opts || {};
        var base = allRows();
        current = E.applySplitRules(base, loadRules());

        var warns = warnings(current).concat(catalogIssues);
        var parts = [];
        if (parsed && parsed.lines.length) {
            parts.push(
                parsed.lines.length +
                    " orderlijnen (blad “" +
                    parsed.sheetInfo.lines +
                    "”)",
            );
        }
        if (manualMirror.length)
            parts.push(manualMirror.length + " handmatige regels");
        if (parts.length && !mappingError) {
            setStatus(
                parts.join(" + ") + " → " + current.length + " etiketten.",
                warns.length ? "warn" : "",
            );
            if (warns.length) {
                var ul = document.createElement("ul");
                warns.forEach(function (w) {
                    var li = document.createElement("li");
                    li.textContent = w;
                    ul.appendChild(li);
                });
                $("status").appendChild(ul);
            }
        } else if (mappingError) {
            setStatus(
                "Niet alle kolommen werden herkend. Kies hieronder welke kolom bij elk veld hoort.",
                "error",
            );
        } else if (parsed) {
            setStatus("Geen orderlijnen gevonden in dit bestand.", "error");
        } else {
            setStatus("");
        }

        if (current.length && !mappingError) {
            fillDates();
            $("step2").hidden = false;
            $("step3").hidden = false;
            setStepState(2, true, true);
            setStepState(3, true, false);
            render();
            updateBulkBar();
            return;
        }
        // Mapping error (or nothing to print): keep the blocking view,
        // but manual rows stay fully editable.
        $("step3").hidden = true;
        $("pages").textContent = "";
        $("summary").textContent = "";
        $("print").disabled = true;
        setStepState(3, false, false);
        $("step2").hidden = !manualMirror.length;
        setStepState(2, !!manualMirror.length, false);
        updateBulkBar();
    }

    // ---- Editable rows table ----
    function labelsFor(line) {
        var rule = E.ruleFor(loadRules(), line.category);
        var qty = parseInt(line.qty, 10);
        qty = isNaN(qty) ? 0 : qty;
        if (rule.mode === "unit" && qty > 1) return qty;
        if (rule.mode === "perN" && qty > 1) {
            var per = Math.max(1, parseInt(rule.per, 10) || 1);
            return Math.ceil(qty / per);
        }
        return 1;
    }
    function ruleTitle(line) {
        var rule = E.ruleFor(loadRules(), line.category);
        if (rule.mode === "unit") return "1 etiket per stuk";
        if (rule.mode === "perN")
            return Math.max(1, parseInt(rule.per, 10) || 1) + " stuks per etiket";
        return "1 etiket per orderregel";
    }

    function commitField(line, field, value, tr) {
        if (field === "qty") {
            var n = parseInt(value, 10);
            line.qty = isNaN(n) || n <= 0 ? "" : String(n);
        } else if (field === "date") {
            line.pickupKey = value || "";
            line.pickupText = value
                ? value.slice(8, 10) + "/" + value.slice(5, 7) + "/" + value.slice(2, 4)
                : "";
        } else if (field === "product") {
            var nextProd = String(value == null ? "" : value).trim();
            if (nextProd !== line.product) {
                line.product = nextProd;
                line.productRaw = nextProd;
                if (T && T.lookupCategory && catalog) {
                    line.category = T.lookupCategory(catalog, nextProd) || "";
                }
            }
        } else {
            line[field] = String(value == null ? "" : value).trim();
        }
        if (line.manualId) syncStore();
        updateRowChrome(line, tr);
        refresh({ table: false });
    }

    function updateRowChrome(line, tr) {
        if (!tr) return;
        var warn = !line.customer || !line.pickupKey;
        tr.classList.toggle("row-warn", warn);
        var cust = tr.querySelector("input[data-field='customer']");
        if (cust)
            cust.title = line.customer || "Leeg — vul een klantnaam in";
        var date = tr.querySelector("input[data-field='date']");
        if (date)
            date.title = line.pickupKey ? "" : "Leeg — kies een afhaaldatum";
        var prod = tr.querySelector("input[data-field='product']");
        if (prod) prod.title = line.product || "";
    }

    function cellValue(line, field) {
        if (field === "qty") return line.qty || "";
        if (field === "date") return line.pickupKey || "";
        return line[field] || "";
    }

    function cellInput(line, field, tr, cls, type) {
        var input = document.createElement("input");
        input.type = type || "text";
        input.className = "cell" + (cls ? " " + cls : "");
        input.value = cellValue(line, field);
        input.dataset.field = field;
        input.addEventListener("change", function () {
            commitField(line, field, input.value, tr);
        });
        input.addEventListener("keydown", function (ev) {
            if (ev.key === "Enter") {
                ev.preventDefault();
                input.blur(); // change fires on blur → commit
            } else if (ev.key === "Escape") {
                input.value = cellValue(line, field);
                input.blur();
            }
        });
        return input;
    }

    function buildRow(line) {
        var tr = el("tr");
        tr.dataset.orderKey = line.orderKey || "";
        if (line.manualId) tr.dataset.manual = line.manualId;

        var tdCheck = el("td");
        tdCheck.className = "c-select";
        var check = document.createElement("input");
        check.type = "checkbox";
        check.setAttribute(
            "aria-label",
            "Rij selecteren: " + (line.product || "regel zonder naam"),
        );
        check.addEventListener("change", function () {
            if (check.checked) selected.add(line);
            else selected.delete(line);
            closeSplitForm();
            updateBulkBar();
        });
        tdCheck.appendChild(check);
        tr.appendChild(tdCheck);

        var tdProd = el("td");
        var prodInput = cellInput(line, "product", tr);
        if (line.manualId)
            prodInput.title = "Handmatige regel — bewaard in deze browser";
        tdProd.appendChild(prodInput);
        tr.appendChild(tdProd);

        var tdQty = el("td");
        tdQty.className = "c-num";
        var qty = cellInput(line, "qty", tr, "num", "number");
        qty.min = "0";
        qty.step = "1";
        qty.inputMode = "numeric";
        tdQty.appendChild(qty);
        tr.appendChild(tdQty);

        var tdCust = el("td");
        tdCust.appendChild(cellInput(line, "customer", tr));
        tr.appendChild(tdCust);

        var tdDate = el("td");
        tdDate.appendChild(cellInput(line, "date", tr, "date", "date"));
        tr.appendChild(tdDate);

        var tdNo = el("td");
        tdNo.appendChild(cellInput(line, "orderNo", tr));
        tr.appendChild(tdNo);

        var tdAct = el("td");
        tdAct.className = "c-act";
        var del = el("button", "btn ghost-danger row-del");
        del.type = "button";
        del.setAttribute("aria-label", "Rij verwijderen");
        del.title = "Rij verwijderen";
        del.appendChild(trashIcon());
        del.addEventListener("click", function () {
            deleteLines([line]);
        });
        tdAct.appendChild(del);
        tr.appendChild(tdAct);

        updateRowChrome(line, tr);
        rowRefs.push({ line: line, tr: tr, check: check });
        return tr;
    }

    function renderTable() {
        var host = $("rowsBody");
        host.textContent = "";
        rowRefs = [];
        var frag = document.createDocumentFragment();
        allRows().forEach(function (line) {
            frag.appendChild(buildRow(line));
        });
        frag.appendChild(buildAddRow());
        host.appendChild(frag);
        applyFilter();
        updateBulkBar();
    }

    // ---- Inline toevoegregel ----
    // Een altijd aanwezige, lege regel onderaan de tabel: invullen en op
    // Enter of "Toevoegen" wordt die een handmatige regel (localStorage).
    function buildAddRow() {
        var tr = el("tr");
        tr.className = "add-row";

        var tdCheck = el("td");
        tdCheck.className = "c-select";
        tr.appendChild(tdCheck);

        var inputs = {};
        [
            ["product", "text", "Productnaam…", "Productnaam"],
            ["qty", "number", "1", "Aantal"],
            ["customer", "text", "Klantnaam", "Klantnaam"],
            ["date", "date", "", "Afhaaldatum"],
            ["orderNo", "text", "Bestelnummer", "Bestelnummer"],
        ].forEach(function (spec) {
            var field = spec[0];
            var td = el("td");
            if (field === "qty") td.className = "c-num";
            var inp = document.createElement("input");
            inp.type = spec[1];
            inp.className = "cell";
            inp.placeholder = spec[2];
            inp.setAttribute("aria-label", "Nieuwe regel: " + spec[3]);
            if (field === "qty") {
                inp.min = "1";
                inp.step = "1";
                inp.inputMode = "numeric";
            }
            inp.addEventListener("keydown", function (ev) {
                if (ev.key === "Enter") {
                    ev.preventDefault();
                    commitAddRow(tr);
                }
            });
            inputs[field] = inp;
            td.appendChild(inp);
            tr.appendChild(td);
        });

        var tdAct = el("td");
        tdAct.className = "c-act";
        var add = el("button", "btn primary sm", "＋ Toevoegen");
        add.type = "button";
        add.addEventListener("click", function () {
            commitAddRow(tr);
        });
        tdAct.appendChild(add);
        tr.appendChild(tdAct);

        tr._addInputs = inputs;
        return tr;
    }

    function commitAddRow(tr) {
        var inputs = tr._addInputs;
        var product = inputs.product.value.trim();
        if (!product) {
            setStatus("Vul een productnaam in voor een nieuwe regel.", "error");
            inputs.product.focus();
            return;
        }
        var qty = parseInt(inputs.qty.value, 10);
        // Catalogus is leidend: een bekende productnaam krijgt de categorienaam
        // uit products.json, zodat de verdeling per categorie werkt.
        var category = T && T.lookupCategory && catalog
            ? T.lookupCategory(catalog, product) || ""
            : "";
        manualMirror.push(
            manualToLine({
                id: newId(),
                product: product,
                category: category,
                qty: isNaN(qty) || qty <= 0 ? 1 : qty,
                customer: inputs.customer.value.trim(),
                pickupKey: inputs.date.value || "",
                orderNo: inputs.orderNo.value.trim(),
                remark: "",
            }),
        );
        syncStore();
        renderTable();
        refresh({ table: false });
    }

    function applyFilter() {
        var q = searchQuery;
        var visible = 0;
        rowRefs.forEach(function (r) {
            var match =
                !q ||
                E.norm(r.line.product).indexOf(q) >= 0 ||
                E.norm(r.line.customer).indexOf(q) >= 0 ||
                E.norm(r.line.orderNo).indexOf(q) >= 0;
            r.tr.hidden = !match;
            if (match) visible++;
        });
        $("tableEmpty").hidden = visible > 0;
        $("tableEmpty").textContent =
            parsed && parsed.lines.length
                ? "Geen regels gevonden voor dit filter."
                : manualMirror.length
                  ? "Geen regels gevonden voor dit filter."
                  : "Nog geen orderregels.";
        syncSelectAll();
    }

    function visibleLines() {
        return rowRefs.filter(function (r) {
            return !r.tr.hidden;
        });
    }

    function syncSelectAll() {
        var vis = visibleLines();
        var nSel = vis.filter(function (r) {
            return selected.has(r.line);
        }).length;
        var box = $("selectAll");
        box.checked = vis.length > 0 && nSel === vis.length;
        box.indeterminate = nSel > 0 && nSel < vis.length;
        box.disabled = !vis.length;
    }

    // ---- Bulk actions ----
    function selectedLines() {
        return Array.from(selected);
    }
    function sameTypeSelected() {
        var lines = selectedLines();
        if (lines.length < 2) return false;
        return lines.every(function (l) {
            return sameType(l, lines[0]);
        });
    }
    function updateBulkBar() {
        var n = selected.size;
        $("bulkbar").hidden = !n;
        if (!n) {
            $("splitForm").hidden = true;
            splitMode = false;
            syncSelectAll();
            return;
        }
        var lines = selectedLines();
        $("bulkCount").textContent =
            n === 1 ? "1 regel geselecteerd" : n + " regels geselecteerd";

        var single = n === 1 ? lines[0] : null;
        var singleQty = single ? parseInt(single.qty, 10) : 0;
        var canSplit = !!single && !isNaN(singleQty) && singleQty > 1;
        $("bulkSplit").hidden = !canSplit;

        var mergeOk = sameTypeSelected();
        $("bulkMerge").hidden = !(n >= 2 && mergeOk);
        var hint = $("bulkHint");
        if (n >= 2 && !mergeOk) {
            hint.hidden = false;
            hint.textContent =
                "Samenvoegen kan alleen voor regels van hetzelfde product en categorie.";
        } else {
            hint.hidden = true;
        }
        syncSelectAll();
    }

    function deleteLines(lines) {
        if (!lines.length) return;
        closeSplitForm();
        var undo = snapshotUndo();
        var set = new Set(lines);
        if (parsed)
            parsed.lines = parsed.lines.filter(function (l) {
                return !set.has(l);
            });
        manualMirror = manualMirror.filter(function (l) {
            return !set.has(l);
        });
        syncStore();
        lines.forEach(function (l) {
            selected.delete(l);
        });
        renderTable();
        refresh({ table: false });
        toast(
            lines.length === 1
                ? "Rij verwijderd."
                : lines.length + " regels verwijderd.",
            undo,
        );
    }

    // Undo restores BOTH sources (Excel lines and manual rows) exactly.
    function snapshotUndo() {
        var snap = {
            lines: parsed ? parsed.lines.slice() : null,
            manuals: manualMirror.slice(),
        };
        return function () {
            if (snap.lines) parsed.lines = snap.lines;
            manualMirror = snap.manuals;
            syncStore();
            renderTable();
            refresh({ table: false });
        };
    }

    function mergeSelected() {
        var lines = selectedLines();
        if (lines.length < 2 || !sameTypeSelected()) return;
        var first = lines[0];
        var undo = snapshotUndo();
        var sum = 0;
        var anyQty = false;
        lines.forEach(function (l) {
            var q = parseInt(l.qty, 10);
            if (!isNaN(q) && q > 0) {
                anyQty = true;
                sum += q;
            }
        });
        first.qty = anyQty ? String(sum) : "";
        var toRemove = new Set(lines.slice(1));
        if (parsed)
            parsed.lines = parsed.lines.filter(function (l) {
                return !toRemove.has(l);
            });
        manualMirror = manualMirror.filter(function (l) {
            return !toRemove.has(l);
        });
        syncStore();
        selected.clear();
        renderTable();
        refresh({ table: false });
        toast(toRemove.size + " regels samengevoegd.", undo);
    }

    // Split one selected row into N rows, evenly distributed (first row takes
    // the rounding). Total items never change.
    function splitSelected() {
        var lines = selectedLines();
        if (lines.length !== 1) return;
        var line = lines[0];
        var qty = parseInt(line.qty, 10);
        if (isNaN(qty) || qty < 2) return;
        var n = Math.min(Math.max(2, parseInt($("splitN").value, 10) || 2), qty);
        var parts = [];
        var left = qty;
        for (var i = 0; i < n; i++) {
            var take = Math.ceil(left / (n - i));
            parts.push(take);
            left -= take;
        }
        var undo = snapshotUndo();
        var newRows = parts.map(function (p, i) {
            var r = copyLineObj(line);
            r.qty = String(p);
            if (i > 0 && line.manualId) r.manualId = newId();
            return r;
        });
        var target = line.manualId ? manualMirror : parsed.lines;
        var idx = target.indexOf(line);
        if (idx < 0) return;
        target.splice.apply(target, [idx, 1].concat(newRows));
        syncStore();
        selected.clear();
        splitMode = false;
        $("splitForm").hidden = true;
        renderTable();
        refresh({ table: false });
        toast("1 regel gesplitst in " + n + " rijen.", undo);
    }

    function openSplitForm() {
        var lines = selectedLines();
        if (lines.length !== 1) return;
        var qty = parseInt(lines[0].qty, 10);
        if (isNaN(qty) || qty < 2) return;
        splitMode = true;
        $("splitLabel").textContent = "";
        $("splitLabel").appendChild(document.createTextNode("Verdeel "));
        $("splitLabel").appendChild(
            el("strong", null, qty + " × " + lines[0].product),
        );
        $("splitLabel").appendChild(document.createTextNode(" in"));
        var nInput = $("splitN");
        nInput.min = "2";
        nInput.max = String(qty);
        nInput.value = "2";
        $("splitForm").hidden = false;
        nInput.focus();
        nInput.select();
        // keep the bar in sync so the user sees why Splitsen is active
        $("bulkSplit").setAttribute("aria-expanded", "true");
    }
    function closeSplitForm() {
        splitMode = false;
        $("splitForm").hidden = true;
        $("bulkSplit").setAttribute("aria-expanded", "false");
        updateBulkBar();
    }

    $("bulkSplit").addEventListener("click", function () {
        if (splitMode) closeSplitForm();
        else openSplitForm();
    });
    $("splitApply").addEventListener("click", splitSelected);
    $("splitCancel").addEventListener("click", closeSplitForm);
    $("splitN").addEventListener("keydown", function (ev) {
        if (ev.key === "Enter") {
            ev.preventDefault();
            splitSelected();
        } else if (ev.key === "Escape") {
            ev.preventDefault();
            closeSplitForm();
        }
    });
    $("bulkMerge").addEventListener("click", mergeSelected);
    $("bulkDelete").addEventListener("click", function () {
        deleteLines(selectedLines());
    });
    $("selectAll").addEventListener("change", function () {
        var on = $("selectAll").checked;
        visibleLines().forEach(function (r) {
            r.check.checked = on;
            if (on) selected.add(r.line);
            else selected.delete(r.line);
        });
        closeSplitForm();
        updateBulkBar();
    });

    // ---- Toast ----
    function toast(msg, undoFn) {
        $("toastMsg").textContent = msg;
        toastUndoFn = undoFn || null;
        $("toastUndo").hidden = !undoFn;
        $("toast").hidden = false;
        clearTimeout(toastTimer);
        toastTimer = setTimeout(hideToast, 7000);
    }
    function hideToast() {
        clearTimeout(toastTimer);
        $("toast").hidden = true;
        toastUndoFn = null;
    }
    $("toastUndo").addEventListener("click", function () {
        var fn = toastUndoFn;
        hideToast();
        if (fn) fn();
    });

    // ---- Rules wizard (menu-popover) ----
    function ruleDisplayName(key, sample) {
        return sample || ruleDisplayNames[key] || key;
    }
    function wizardCategories() {
        var cats = {};
        var seen = [];
        allRows().forEach(function (l) {
            var key = E.norm(l.category || "");
            if (!key || cats[key]) return;
            cats[key] = { key: key, name: l.category, lines: 0, totalQty: 0 };
            seen.push(key);
        });
        allRows().forEach(function (l) {
            var key = E.norm(l.category || "");
            if (!key) return;
            var c = cats[key];
            var q = parseInt(l.qty, 10);
            c.lines++;
            if (!isNaN(q) && q > 0) c.totalQty += q;
        });
        // Also show categories with a stored or built-in rule that have no
        // rows right now, so the user sees the full configured defaults.
        var stored = loadRules();
        Object.keys(E.DEFAULT_RULES).forEach(function (k) {
            if (!cats[k])
                cats[k] = {
                    key: k,
                    name: ruleDisplayNames[k] || k,
                    lines: 0,
                    totalQty: 0,
                };
        });
        Object.keys(stored).forEach(function (k) {
            if (!cats[k])
                cats[k] = {
                    key: k,
                    name: ruleDisplayNames[k] || k,
                    lines: 0,
                    totalQty: 0,
                };
        });
        return Object.keys(cats).map(function (k) {
            return cats[k];
        }).sort(function (a, b) {
            return b.lines - a.lines || a.key.localeCompare(b.key, "nl");
        });
    }
    function wizardLabelsFor(catLines) {
        var rule = E.ruleFor(loadRules(), catLines.category);
        var qty = parseInt(catLines.qty, 10) || 0;
        if (rule.mode === "unit" && qty > 1) return qty;
        if (rule.mode === "perN" && qty > 1) {
            var per = Math.max(1, parseInt(rule.per, 10) || 1);
            return Math.ceil(qty / per);
        }
        return 1;
    }
    function wizardRows(hostId) {
        var host = $(hostId);
        host.textContent = "";
        var cats = wizardCategories();
        if (!cats.length) {
            var empty = el("p", "rules-empty");
            empty.textContent =
                "Geen categorien gevonden — laad een orderbestand of voeg handmatige regels toe.";
            host.appendChild(empty);
            return;
        }
        var rules = loadRules();
        cats.forEach(function (c) {
            var card = el("div", "rule-card");
            var head = el("div", "rule-head");
            head.appendChild(el("span", "rule-name", ruleDisplayName(c.key, c.name)));
            var meta = el("span", "rule-meta");
            head.appendChild(meta);
            var reset = el("button", "btn ghost sm rule-reset", "↺ Standaard");
            reset.type = "button";
            reset.title = "Terug naar de standaardwaarde";
            reset.hidden = !rules[c.key];
            head.appendChild(reset);
            card.appendChild(head);

            var choice = el("div", "rule-choice");
            choice.setAttribute("role", "radiogroup");
            choice.setAttribute("aria-label", "Verdeling voor " + ruleDisplayName(c.key, c.name));
            var storedAtRender = rules[c.key];
            var defRule = E.DEFAULT_RULES[c.key];
            var defMode = defRule ? defRule.mode : "single";
            var defPer = defRule && defRule.per ? defRule.per : 2;
            var mode = storedAtRender ? storedAtRender.mode : defMode;
            var per = storedAtRender && storedAtRender.per ? storedAtRender.per : defPer;

            var radioSingle = makeRadio("rule-" + c.key, "single", "1 etiket per regel", mode === "single");
            var radioUnit = makeRadio("rule-" + c.key, "unit", "1 etiket per stuk", mode === "unit");
            var radioPerN = makeRadio("rule-" + c.key, "perN", "N stuks per etiket", mode === "perN");
            choice.appendChild(radioSingle.wrap);
            choice.appendChild(radioUnit.wrap);
            choice.appendChild(radioPerN.wrap);

            var perWrap = el("label", "rule-perwrap");
            perWrap.innerHTML = "";
            var perLabel = document.createElement("span");
            perLabel.className = "vh";
            perLabel.textContent = "Stuks per etiket";
            perWrap.appendChild(perLabel);
            var perInput = document.createElement("input");
            perInput.type = "number";
            perInput.min = "2";
            perInput.value = String(per);
            perInput.setAttribute("aria-label", "Stuks per etiket voor " + ruleDisplayName(c.key, c.name));
            perWrap.appendChild(perInput);
            perWrap.appendChild(el("span", null, "stuks"));
            choice.appendChild(perWrap);

            if (mode === "perN") choice.classList.add("perN");

            var help = el("p", "rule-help");
            updateRuleHelp(help, mode, perInput);
            card.appendChild(choice);
            card.appendChild(help);

            function updateMeta(metaEl, c2) {
                var linesForCat = allRows().filter(function (l) {
                    return E.norm(l.category || "") === c2.key;
                });
                var labels = 0;
                var totalQty = 0;
                linesForCat.forEach(function (l) {
                    labels += wizardLabelsFor(l);
                    var q = parseInt(l.qty, 10);
                    if (!isNaN(q) && q > 0) totalQty += q;
                });
                metaEl.innerHTML = "";
                metaEl.appendChild(
                    document.createTextNode(
                        c2.lines +
                            (c2.lines === 1 ? " regel" : " regels") +
                            " · " +
                            totalQty +
                            " stuks → " +
                            labels +
                            " etiketten",
                    ),
                );
                if (loadRules()[c2.key]) {
                    metaEl.appendChild(el("span", "over", " · aangepast"));
                }
            }
            function syncCardUI(m) {
                [radioSingle.input, radioUnit.input, radioPerN.input].forEach(function (r) {
                    r.checked = r.value === m;
                });
                choice.classList.toggle("perN", m === "perN");
                updateRuleHelp(help, m, perInput);
                updateMeta(meta, c);
                reset.hidden = !loadRules()[c.key];
            }
            function currentMode() {
                if (radioPerN.input.checked) return "perN";
                if (radioUnit.input.checked) return "unit";
                return "single";
            }
            function applyRule() {
                var m = currentMode();
                var p = Math.max(2, parseInt(perInput.value, 10) || 2);
                var r = loadRules();
                r[c.key] = { mode: m, per: p };
                saveRules(r);
                syncCardUI(m);
                refresh({ table: false });
                syncAllBadges();
            }
            function resetRule() {
                var r = loadRules();
                delete r[c.key];
                saveRules(r);
                radioSingle.input.checked = defMode === "single";
                radioUnit.input.checked = defMode === "unit";
                radioPerN.input.checked = defMode === "perN";
                perInput.value = String(defPer);
                syncCardUI(defMode);
                refresh({ table: false });
                syncAllBadges();
            }
            updateMeta(meta, c);
            [radioSingle.input, radioUnit.input, radioPerN.input].forEach(function (r) {
                r.addEventListener("change", applyRule);
            });
            perInput.addEventListener("change", function () {
                if (currentMode() === "perN") applyRule();
            });
            perInput.addEventListener("input", function () {
                updateRuleHelp(help, "perN", perInput);
            });
            reset.addEventListener("click", resetRule);
            host.appendChild(card);
        });
    }
    function makeRadio(groupName, value, text, checked) {
        var id = groupName + "-" + value;
        var wrap = document.createElement("label");
        var input = document.createElement("input");
        input.type = "radio";
        input.name = groupName;
        input.id = id;
        input.value = value;
        input.checked = !!checked;
        wrap.appendChild(input);
        wrap.appendChild(document.createTextNode(" " + text));
        return { wrap: wrap, input: input };
    }
    function updateRuleHelp(helpEl, mode, perInput) {
        helpEl.textContent =
            mode === "unit"
                ? "Elke orderregel wordt één etiket per stuk opgesplitst."
                : mode === "perN"
                ? "Elke groep van " +
                  (Math.max(2, parseInt(perInput.value, 10) || 2)) +
                  " stuks wordt één etiket."
                : "Elke orderregel wordt één etiket.";
    }
    function renderWizard() {
        var host = $("rulesList");
        // re-render everything when the popover is opened fresh;
        // the open handler calls this.
        wizardRows("rulesList");
    }
    function syncAllBadges() {
        rowRefs.forEach(function (r) {
            updateRowChrome(r.line, r.tr);
        });
    }

    function warnings(lines) {
        var noDate = lines.filter(function (l) {
            return !l.pickupKey;
        }).length;
        var noName = lines.filter(function (l) {
            return !l.customer;
        }).length;
        var out = [];
        if (noDate)
            out.push(
                noDate + " zonder afhaaldatum (kolom niet gevonden of leeg).",
            );
        if (noName) out.push(noName + " zonder klantnaam.");
        return out;
    }

    function updateResetButton() {
        $("resetMap").hidden = !Object.keys(loadMap()).length;
    }

    function renderMapping(missing) {
        var box = $("mapping");
        box.textContent = "";
        if (!missing.length) {
            box.hidden = true;
            return;
        }
        box.hidden = false;
        var hint = el("p", "hint");
        hint.textContent =
            "Kies per veld welke kolom uit het bestand gebruikt wordt.";
        box.appendChild(hint);
        var row = el("div", "row");
        var chosen = {};
        missing.forEach(function (field) {
            var wrap = el("label", "field");
            wrap.appendChild(document.createTextNode(E.LABELS[field]));
            var sel = document.createElement("select");
            var none = document.createElement("option");
            none.value = "";
            none.textContent = "– kies kolom –";
            sel.appendChild(none);
            parsed.headers.forEach(function (h) {
                var o = document.createElement("option");
                o.value = h;
                o.textContent = h;
                sel.appendChild(o);
            });
            sel.addEventListener("change", function () {
                chosen[field] = sel.value;
                btn.disabled = !Object.keys(chosen).some(function (k) {
                    return chosen[k];
                });
            });
            wrap.appendChild(sel);
            row.appendChild(wrap);
        });
        var btn = el("button", "btn primary", "Toepassen");
        btn.type = "button";
        btn.disabled = true;
        btn.addEventListener("click", function () {
            var m = loadMap();
            Object.keys(chosen).forEach(function (k) {
                if (chosen[k]) m[k] = chosen[k];
            });
            saveMap(m);
            parse();
        });
        row.appendChild(btn);
        box.appendChild(row);
    }

    function fillDates() {
        var sel = $("dateFilter");
        var prev = sel.value;
        var seen = {};
        current.forEach(function (l) {
            if (l.pickupKey && !seen[l.pickupKey])
                seen[l.pickupKey] = l.pickupText;
        });
        var key = JSON.stringify(seen);
        if (key === fillDates._key && sel.options.length) return;
        fillDates._key = key;
        sel.textContent = "";
        var all = document.createElement("option");
        all.value = "";
        all.textContent = "Alle datums";
        sel.appendChild(all);
        Object.keys(seen)
            .sort()
            .forEach(function (k) {
                var o = document.createElement("option");
                o.value = k;
                o.textContent = seen[k];
                sel.appendChild(o);
            });
        if (seen[prev]) sel.value = prev;
    }

    // ---- Rendering ----
    function el(tag, cls, txt) {
        var e = document.createElement(tag);
        if (cls) e.className = cls;
        if (txt != null) e.textContent = txt;
        return e;
    }
    // Small trash-can icon for the delete action (inline SVG: no external
    // assets, CSP-safe, inherits currentColor).
    function trashIcon() {
        var NS = "http://www.w3.org/2000/svg";
        var svg = document.createElementNS(NS, "svg");
        svg.setAttribute("viewBox", "0 0 24 24");
        svg.setAttribute("width", "15");
        svg.setAttribute("height", "15");
        svg.setAttribute("fill", "none");
        svg.setAttribute("stroke", "currentColor");
        svg.setAttribute("stroke-width", "2");
        svg.setAttribute("stroke-linecap", "round");
        svg.setAttribute("stroke-linejoin", "round");
        svg.setAttribute("aria-hidden", "true");
        var path = document.createElementNS(NS, "path");
        path.setAttribute(
            "d",
            "M3 6h18M8 6V4a1 1 0 0 1 1-1h6a1 1 0 0 1 1 1v2m3 0v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M10 11v6M14 11v6",
        );
        svg.appendChild(path);
        return svg;
    }
    function mm(n) {
        return n.toFixed(2) + "mm";
    }

    function labelEl(slot, fmt) {
        var l = slot.line;
        var d = el("div", "label" + (fmt.h < 30 ? " small" : ""));
        d.style.left = mm(slot.x);
        d.style.top = mm(slot.y);
        d.style.width = mm(fmt.w);
        d.style.height = mm(fmt.h);
        if (fmt.padding) d.style.padding = fmt.padding;

        var prod = el(
            "div",
            "prod",
            (parseInt(l.qty, 10) > 1 ? l.qty + " × " : "") + l.product,
        );
        d.appendChild(prod);

        if (l.remark) {
            var sub = el("div", "sub");
            sub.appendChild(el("span", "remark", l.remark));
            d.appendChild(sub);
        }

        var foot = el("div", "foot");
        var who = el("div", "who");
        who.appendChild(el("b", null, l.customer));
        var meta = el("span");
        var count = el("span", "count", l.index + "/" + l.total);
        count.style.display = "inline";
        meta.appendChild(count);
        var when = [l.pickupText, l.time].filter(Boolean).join(" ");
        if (when) meta.appendChild(document.createTextNode("  " + when));
        who.appendChild(meta);
        foot.appendChild(who);
        foot.appendChild(el("div", "no", l.orderNo));
        d.appendChild(foot);
        return d;
    }

    function render() {
        if (!current.length) return;
        var fmt = E.FORMATS[$("format").value];
        var dateKey = $("dateFilter").value;
        var lines = current.filter(function (l) {
            return !dateKey || l.pickupKey === dateKey;
        });
        lines = E.sortLines(lines, $("sort").value);

        var multi = fmt.cols * fmt.rows > 1;
        $("skipField").hidden = !multi;
        var skip = multi ? Math.max(1, +$("skip").value || 1) - 1 : 0;
        var offX = +$("offX").value || 0;
        var offY = +$("offY").value || 0;
        var pages = E.paginate(lines, fmt, skip, offX, offY);

        var pw = fmt.page ? fmt.page[0] : 210;
        var ph = fmt.page ? fmt.page[1] : 297;
        $("page-style").textContent =
            "@page { size: " + pw + "mm " + ph + "mm; margin: 0; }";

        var host = $("pages");
        host.textContent = "";
        pages.forEach(function (slots) {
            var p = el("div", "page");
            p.style.width = pw + "mm";
            p.style.height = ph + "mm";
            slots.forEach(function (s) {
                p.appendChild(labelEl(s, fmt));
            });
            host.appendChild(p);
        });

        var orders = {};
        lines.forEach(function (l) {
            orders[l.orderKey] = 1;
        });
        $("summary").textContent =
            lines.length +
            " etiketten voor " +
            Object.keys(orders).length +
            " bestellingen op " +
            pages.length +
            (pages.length === 1 ? " blad." : " bladen.");
        $("print").disabled = !lines.length;
    }

    var timer = null;
    function renderSoon() {
        clearTimeout(timer);
        timer = setTimeout(render, 150);
    }
    ["dateFilter", "sort", "format"].forEach(function (id) {
        $(id).addEventListener("input", render);
    });
    ["skip", "offX", "offY"].forEach(function (id) {
        $(id).addEventListener("input", renderSoon);
    });
    $("resetMap").addEventListener("click", function () {
        try {
            localStorage.removeItem(MAP_KEY);
        } catch (e) {}
        updateResetButton();
        if (sheets) parse();
    });

    // ---- Search / selection ----
    var searchTimer = null;
    $("search").addEventListener("input", function () {
        clearTimeout(searchTimer);
        searchTimer = setTimeout(function () {
            searchQuery = E.norm($("search").value);
            applyFilter();
            closeSplitForm();
            updateBulkBar();
        }, 150);
    });

    updateResetButton();
    manualMirror = loadManuals().map(manualToLine);
    renderTable();
    if (manualMirror.length) {
        $("step2").hidden = false;
        setStepState(2, true, true);
    }
    loadRuleFile();
    loadCatalog();
    initSteps();
    $("print").disabled = true;

    $("print").addEventListener("click", function () {
        window.print();
    });
})();