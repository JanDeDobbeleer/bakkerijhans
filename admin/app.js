(function () {
    "use strict";
    var E = window.Etiketten;
    var MAP_KEY = "etiketten.mapping.v1";
    var RULES_KEY = "etiketten.rules.v1";
    var MANUAL_KEY = "etiketten.manual.v1";

    var sheets = null; // [{name, rows}]
    var parsed = null;
    var current = []; // labels after split rules + manual rows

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

    // The swappable rule set: shipped as a plain JSON file next to this page.
    // A successful load replaces the built-in defaults; failures keep them.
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
                    refresh();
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

    function setStatus(msg, isError) {
        var el = $("status");
        el.textContent = msg || "";
        el.className = "msg" + (isError ? " error" : "");
    }

    // ---- Format select ----
    Object.keys(E.FORMATS).forEach(function (key) {
        var o = document.createElement("option");
        o.value = key;
        o.textContent = E.FORMATS[key].name;
        $("format").appendChild(o);
    });

    // ---- File loading ----
    $("file").addEventListener("change", function (ev) {
        var f = ev.target.files[0];
        if (!f) return;
        var reader = new FileReader();
        reader.onerror = function () {
            setStatus("Bestand kon niet gelezen worden.", true);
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
                parse();
            } catch (e) {
                sheets = null;
                setStatus(
                    "Dit bestand kon niet geopend worden. Is het een Excel-bestand?",
                    true,
                );
            }
        };
        reader.readAsArrayBuffer(f);
    });

    function parse() {
        var stored = loadMap();
        updateResetButton();
        var extra = {};
        Object.keys(stored).forEach(function (field) {
            extra[field] = [E.norm(stored[field])];
        });
        parsed = E.parseWorkbook(sheets, extra);

        var blocking = parsed.missing;
        renderMapping(blocking);
        if (blocking.length) {
            current = [];
            $("options").hidden = true;
            $("rulesList").textContent = "";
            $("pages").textContent = "";
            setStatus(
                "Niet alle kolommen werden herkend. Kies hieronder welke kolom bij elk veld hoort.",
                true,
            );
            return;
        }
        refresh();
    }

    // A handmatige regel omgezet in hetzelfde vorm als een orderregel.
    function manualToLine(m) {
        var key = m.pickupKey || "";
        var when = key ? key.slice(8, 10) + "/" + key.slice(5, 7) + "/" + key.slice(2, 4) : "";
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
        };
    }

    // Bouwt de labellijst: orderregels + handmatige regels,
    // uitgesplitst volgens de regels per categorie.
    function refresh() {
        var manuals = loadManuals();
        var base = parsed ? parsed.lines : [];
        current = E.applySplitRules(
            base.concat(manuals.map(manualToLine)),
            loadRules(),
        );

        renderRules(base);
        renderManualList();

        var warns = warnings(current);
        var parts = [];
        if (parsed && parsed.lines.length) {
            parts.push(
                parsed.lines.length +
                    " orderlijnen (blad “" +
                    parsed.sheetInfo.lines +
                    "”)",
            );
        }
        if (manuals.length) parts.push(manuals.length + " handmatige regels");
        if (parts.length) {
            setStatus(
                parts.join(" + ") + " → " + current.length + " etiketten.",
                false,
            );
            if (warns.length) $("status").className = "msg warn";
        } else if (parsed) {
            setStatus("Geen orderlijnen gevonden in dit bestand.", true);
        } else {
            setStatus("");
        }

        if (!current.length) {
            $("options").hidden = true;
            $("pages").textContent = "";
            $("summary").textContent = "";
            $("print").disabled = true;
            return;
        }
        fillDates();
        $("options").hidden = false;
        render();
    }

    function renderRules(base) {
        var host = $("rulesList");
        host.textContent = "";
        var counts = {};
        var order = [];
        base.forEach(function (l) {
            var key = E.norm(l.category || "");
            if (!key) return;
            if (!counts[key]) {
                counts[key] = { name: l.category, n: 0 };
                order.push(key);
            }
            counts[key].n++;
        });
        if (!order.length) {
            $("rulesEmpty").hidden = false;
            return;
        }
        $("rulesEmpty").hidden = true;
        var rules = loadRules();
        order.sort(function (a, b) {
            return counts[b].n - counts[a].n;
        });
        order.forEach(function (key) {
            var stored = rules[key];
            var def = E.DEFAULT_RULES[key];
            var mode = stored ? stored.mode : def ? def.mode : "single";
            var row = el("div", "rule-row");
            row.appendChild(
                el(
                    "span",
                    "rule-name",
                    counts[key].name + " (" + counts[key].n + " regels)",
                ),
            );
            var sel = document.createElement("select");
            [
                ["single", "1 etiket per orderregel"],
                ["unit", "1 etiket per stuk"],
                ["perN", "N stuks per etiket"],
            ].forEach(function (opt) {
                var o = document.createElement("option");
                o.value = opt[0];
                o.textContent = opt[1];
                sel.appendChild(o);
            });
            sel.value = mode;
            var per = document.createElement("input");
            per.type = "number";
            per.min = "2";
            per.value = stored && stored.per ? stored.per : 2;
            per.hidden = mode !== "perN";
            per.title = "Stuks per etiket";
            var apply = function () {
                var r = loadRules();
                r[key] = {
                    mode: sel.value,
                    per: Math.max(2, parseInt(per.value, 10) || 2),
                };
                saveRules(r);
                refresh();
            };
            sel.addEventListener("change", function () {
                per.hidden = sel.value !== "perN";
                apply();
            });
            per.addEventListener("change", apply);
            row.appendChild(sel);
            row.appendChild(per);
            host.appendChild(row);
        });
    }

    function renderManualList() {
        var host = $("manualList");
        host.textContent = "";
        var badge = $("manualCount");
        var n = loadManuals().length;
        badge.textContent = n ? String(n) : "";
        badge.hidden = !n;
        loadManuals().forEach(function (m) {
            var row = el("div", "manual-row");
            var bits = [
                (m.qty > 1 ? m.qty + " × " : "") + m.product,
                m.category,
                m.customer,
                m.pickupKey
                    ? m.pickupKey.split("-").reverse().join("/")
                    : "",
                m.orderNo,
                m.remark,
            ].filter(Boolean);
            row.appendChild(el("span", "manual-desc", bits.join(" · ")));
            var btn = el("button", "secondary", "Verwijderen");
            btn.type = "button";
            btn.addEventListener("click", function () {
                saveManuals(
                    loadManuals().filter(function (x) {
                        return x.id !== m.id;
                    }),
                );
                refresh();
            });
            row.appendChild(btn);
            host.appendChild(row);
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
        var row = document.createElement("div");
        row.className = "row";
        var chosen = {};
        missing.forEach(function (field) {
            var wrap = document.createElement("label");
            wrap.className = "field";
            wrap.textContent = E.LABELS[field];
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
        var btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = "Toepassen";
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
        sel.textContent = "";
        var all = document.createElement("option");
        all.value = "";
        all.textContent = "Alle datums";
        sel.appendChild(all);
        var seen = {};
        current.forEach(function (l) {
            if (l.pickupKey && !seen[l.pickupKey])
                seen[l.pickupKey] = l.pickupText;
        });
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

        var prod = el(
            "div",
            "prod",
            (parseInt(l.qty, 10) > 1 ? l.qty + " × " : "") + l.product,
        );
        d.appendChild(prod);

        if (l.variant || l.remark) {
            var sub = el("div", "sub");
            if (l.variant) sub.appendChild(document.createTextNode(l.variant));
            if (l.variant && l.remark)
                sub.appendChild(document.createTextNode(" – "));
            if (l.remark) sub.appendChild(el("span", "remark", l.remark));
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
    updateResetButton();
    renderManualList();
    loadRuleFile();

    // ---- Sidebar drawer ----
    function setDrawer(open) {
        $("drawer").classList.toggle("open", open);
        $("drawerToggle").setAttribute("aria-expanded", open ? "true" : "false");
        if (open) $("mProduct").focus();
    }
    $("drawerToggle").addEventListener("click", function () {
        setDrawer(!$("drawer").classList.contains("open"));
    });
    $("drawerClose").addEventListener("click", function () {
        setDrawer(false);
    });
    document.addEventListener("keydown", function (ev) {
        if (ev.key === "Escape" && $("drawer").classList.contains("open"))
            setDrawer(false);
    });
    ["mProduct", "mCategory", "mCustomer", "mOrderNo", "mRemark"].forEach(
        function (id) {
            $(id).addEventListener("keydown", function (ev) {
                if (ev.key === "Enter") {
                    ev.preventDefault();
                    $("addManual").click();
                }
            });
        },
    );

    // ---- Rule export/import ----
    $("exportRules").addEventListener("click", function () {
        var stored = loadRules();
        var keys = {};
        Object.keys(E.DEFAULT_RULES).forEach(function (k) {
            keys[k] = 1;
        });
        Object.keys(stored).forEach(function (k) {
            keys[k] = 1;
        });
        var out = {};
        Object.keys(keys)
            .sort()
            .forEach(function (k) {
                out[k] = stored[k]
                    ? { mode: stored[k].mode, per: stored[k].per }
                    : E.DEFAULT_RULES[k];
            });
        var blob = new Blob([JSON.stringify(out, null, 4) + "\n"], {
            type: "application/json",
        });
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = "etiketten-regels.json";
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () {
            URL.revokeObjectURL(url);
        }, 1000);
        setStatus("Regels geëxporteerd naar etiketten-regels.json.");
    });
    $("importRules").addEventListener("change", function (ev) {
        var f = ev.target.files[0];
        if (!f) return;
        var reader = new FileReader();
        reader.onerror = function () {
            setStatus("Het regelbestand kon niet gelezen worden.", true);
        };
        reader.onload = function () {
            try {
                var json = JSON.parse(String(reader.result));
                if (!json || typeof json !== "object" || Array.isArray(json))
                    throw new Error("shape");
                var rules = {};
                Object.keys(json).forEach(function (k) {
                    var r = json[k];
                    if (
                        r &&
                        (r.mode === "single" ||
                            r.mode === "unit" ||
                            r.mode === "perN")
                    ) {
                        rules[E.norm(k)] = {
                            mode: r.mode,
                            per: Math.max(2, parseInt(r.per, 10) || 2),
                        };
                    }
                });
                saveRules(rules);
                refresh();
                setStatus(
                    "Regels geïmporteerd uit " + f.name + ".",
                    false,
                );
            } catch (e) {
                setStatus(
                    'Dit regelbestand kon niet gelezen worden. Verwacht JSON, bijvoorbeeld { "brood": { "mode": "unit" } }.',
                    true,
                );
            }
            ev.target.value = "";
        };
        reader.readAsText(f);
    });

    $("addManual").addEventListener("click", function () {
        var product = $("mProduct").value.trim();
        if (!product) {
            setStatus("Vul een productnaam in voor een handmatige regel.", true);
            $("mProduct").focus();
            return;
        }
        var manuals = loadManuals();
        manuals.push({
            id: Date.now() + "-" + Math.random().toString(36).slice(2, 8),
            product: product,
            category: $("mCategory").value.trim(),
            qty: Math.max(1, parseInt($("mQty").value, 10) || 1),
            customer: $("mCustomer").value.trim(),
            pickupKey: $("mDate").value || "",
            orderNo: $("mOrderNo").value.trim(),
            remark: $("mRemark").value.trim(),
        });
        saveManuals(manuals);
        ["mProduct", "mCategory", "mCustomer", "mDate", "mOrderNo", "mRemark"].forEach(
            function (id) {
                $(id).value = "";
            },
        );
        $("mQty").value = "1";
        refresh();
    });
    $("print").addEventListener("click", function () {
        window.print();
    });
})();
