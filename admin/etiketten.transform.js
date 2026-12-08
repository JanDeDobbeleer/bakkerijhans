/*
 * Transformation contract for bakery order exports (see docs/instructions.md).
 *
 * Pure functions, no DOM. Works in the browser (window.EtikettenTransform)
 * and in Node (module.exports). The catalogue (products.json) maps the exact
 * product name to its category; rules.json decides, per category, how many
 * labels an order line becomes:
 *
 *   "individual"  -> N labels, each with labelQuantity = 1
 *   "grouped"     -> 1 label with labelQuantity = N
 *
 * The original row fields (Aantal, prices, …) are kept untouched as source
 * metadata; labelQuantity is the value used for label rendering. Source totals
 * are never summed over duplicated rows.
 */
(function (root) {
    "use strict";

    // Exact headers of worksheet "Producten" (header row 1), in order.
    var PRODUCTEN_HEADERS = [
        "Winkelnaam",
        "Order ID",
        "Bestelnummer",
        "PLU",
        "Productcode (Kassa)",
        "Naam",
        "Prijskeuze",
        "Opties",
        "Opmerking",
        "Aantal",
        "Gram",
        "Personen",
        "Eenheidsprijs",
        "Prijstype",
        "Totaal",
    ];

    // Worksheet -> array of objects with the original headers as keys.
    // Blank rows are skipped; identifiers, variants, options and comments are
    // preserved verbatim (no normalisation, no trimming of values).
    function sheetToObjects(sheet) {
        if (!sheet) return [];
        var rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            raw: true,
            defval: "",
        });
        if (!rows.length) return [];
        var header = rows[0].map(function (h) {
            return String(h);
        });
        var out = [];
        for (var i = 1; i < rows.length; i++) {
            var r = rows[i];
            var obj = {};
            var blank = true;
            for (var j = 0; j < header.length; j++) {
                var v = r[j] === undefined ? "" : r[j];
                obj[header[j]] = v;
                if (String(v).trim() !== "") blank = false;
            }
            if (!blank) out.push(obj);
        }
        return out;
    }

    // Workbook (from XLSX.read) -> { producten, bestellingen }.
    // Customer details are joined by Order ID, never by customer name.
    function readOrders(wb) {
        var out = { producten: [], bestellingen: [] };
        if (!wb || !wb.Sheets) return out;
        out.producten = sheetToObjects(wb.Sheets["Producten"]);
        out.bestellingen = sheetToObjects(wb.Sheets["Bestellingen"]);
        return out;
    }

    // Aantal must be a positive safe integer; anything else is rejected
    // (fractional quantities are not supported by the label rules).
    function validateAantal(v) {
        if (typeof v === "number")
            return Number.isSafeInteger(v) && v > 0 ? v : null;
        if (typeof v === "string") {
            var s = v.trim();
            if (!/^\d+$/.test(s)) return null;
            var n = parseInt(s, 10);
            return Number.isSafeInteger(n) && n > 0 ? n : null;
        }
        return null;
    }

    // Mode for a category: the explicit rule wins, otherwise the default.
    function modeFor(rules, category) {
        var modes = (rules && rules.categories) || {};
        if (category && Object.prototype.hasOwnProperty.call(modes, category))
            return modes[category];
        return (rules && rules.default) || "grouped";
    }

    // Contract rules ({default, categories}) -> the app's rule-engine format
    // ({ normKey: { mode } }): "individual" -> "unit", "grouped" -> "single".
    // `norm` must be the same normaliser the engine uses for category keys.
    function rulesToEngine(rules, norm) {
        norm =
            norm ||
            function (s) {
                return String(s == null ? "" : s).toLowerCase();
            };
        var out = {};
        var modes = (rules && rules.categories) || {};
        Object.keys(modes).forEach(function (k) {
            out[norm(k)] = { mode: modes[k] === "individual" ? "unit" : "single" };
        });
        return out;
    }

    // Exact product-name -> category lookup. No normalisation, no guessing.
    function lookupCategory(products, naam) {
        if (!products) return null;
        var key = naam == null ? "" : String(naam);
        return Object.prototype.hasOwnProperty.call(products, key)
            ? products[key]
            : null;
    }

    /*
     * rows: array of objects with the original headers as keys (e.g. from
     *       readOrders().producten, or a fixture).
     * products: { exactNaam: Category }.
     * rules: { default: "grouped"|"individual", categories: {...} }.
     *
     * Returns { labels, unknown, invalid }:
     *  - labels: one entry per label row; every entry carries all original
     *    fields plus Category, labelQuantity, labelIndex, labelCount,
     *    sourceRow (logical row index + 2). Input order is preserved and
     *    rows with identical names are never merged.
     *  - unknown: product names not present in the catalogue (rejected
     *    explicitly; no category is guessed for them).
     *  - invalid: rows whose Aantal is not a positive safe integer. They
     *    still produce one label (labelQuantity 1) so nothing is lost, but
     *    the caller must surface them.
     */
    function transform(rows, products, rules) {
        var labels = [];
        var unknown = [];
        var invalid = [];
        var defaultMode = (rules && rules.default) || "grouped";

        (rows || []).forEach(function (row, i) {
            var naam = row["Naam"];
            var category = lookupCategory(products, naam);
            if (category == null)
                unknown.push({ sourceRow: i + 2, naam: naam == null ? "" : String(naam) });

            var aantal = validateAantal(row["Aantal"]);
            if (aantal == null)
                invalid.push({
                    sourceRow: i + 2,
                    naam: naam == null ? "" : String(naam),
                    aantal: row["Aantal"],
                });

            var mode = category != null ? modeFor(rules, category) : defaultMode;
            var n = aantal == null ? 1 : aantal;

            // Expand according to the category mode.
            var quantities = [];
            if (mode === "individual") {
                for (var k = 0; k < n; k++) quantities.push(1);
            } else {
                quantities.push(n); // grouped: one label holding all N
            }

            quantities.forEach(function (labelQuantity, idx) {
                var label = {};
                Object.keys(row).forEach(function (key) {
                    label[key] = row[key]; // source metadata, verbatim
                });
                label.Category = category == null ? "" : category;
                label.labelQuantity = labelQuantity;
                label.labelIndex = idx + 1;
                label.labelCount = quantities.length;
                label.sourceRow = i + 2;
                labels.push(label);
            });
        });

        return { labels: labels, unknown: unknown, invalid: invalid };
    }

    var api = {
        PRODUCTEN_HEADERS: PRODUCTEN_HEADERS,
        readOrders: readOrders,
        sheetToObjects: sheetToObjects,
        validateAantal: validateAantal,
        modeFor: modeFor,
        rulesToEngine: rulesToEngine,
        lookupCategory: lookupCategory,
        transform: transform,
    };

    if (typeof module !== "undefined" && module.exports) module.exports = api;
    else root.EtikettenTransform = api;
})(typeof window !== "undefined" ? window : globalThis);