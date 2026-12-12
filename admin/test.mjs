/*
 * Pure transformation tests (docs/instructions.md acceptance criteria).
 * Run with:  node admin/test.mjs
 *
 * These tests establish parity with the transformation contract only; they do
 * not exercise browser XLSX parsing and do not establish parity with the
 * legacy website. Confirm expansion rules before production deployment.
 */
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const T = require("./etiketten.transform.js");
const E = require("./etiketten.js");
const C = require("./etiketten.catalog.js");

const here = new URL(".", import.meta.url);
const products = JSON.parse(readFileSync(new URL("../docs/products.json", here), "utf8"));
const rules = JSON.parse(readFileSync(new URL("../docs/rules.json", here), "utf8"));
const adminRules = JSON.parse(readFileSync(new URL("./etiketten.rules.json", here), "utf8"));
const fixture = JSON.parse(readFileSync(new URL("../docs/fixture.json", here), "utf8"));

let failures = 0;
function check(name, cond, detail) {
    if (cond) {
        console.log("ok   - " + name);
    } else {
        failures++;
        console.error("FAIL - " + name + (detail ? " :: " + detail : ""));
    }
}

// ---- Fixture rows -> contract input (objects with original headers as keys)
const rows = fixture.map((f) => ({ Naam: f.Naam, Aantal: f.Aantal }));
const result = T.transform(rows, products, rules);

// 1. All fixture product names match the catalogue exactly.
check(
    "all 14 names match the catalogue exactly",
    result.unknown.length === 0,
    JSON.stringify(result.unknown),
);

// 2. All Aantal values are positive safe integers.
check("all Aantal values are valid", result.invalid.length === 0, JSON.stringify(result.invalid));

// 3. Label count equals the sum of the fixture's expectedRows (19).
const expectedRows = fixture.reduce((s, f) => s + f.expectedRows, 0);
check(
    "label count = sum(expectedRows) = " + expectedRows,
    result.labels.length === expectedRows,
    "got " + result.labels.length,
);

// 4. sum(labelQuantity) equals the total number of units (42).
const totalUnits = fixture.reduce((s, f) => s + f.Aantal, 0);
const sumLabelQty = result.labels.reduce((s, l) => s + l.labelQuantity, 0);
check(
    "sum(labelQuantity) = total units = " + totalUnits,
    sumLabelQty === totalUnits,
    "got " + sumLabelQty,
);

// 5. Per fixture row: the emitted labels carry the expected category, count
//    and a correct sourceRow; input order and duplicate names are preserved.
const bySource = new Map();
result.labels.forEach((l) => {
    if (!bySource.has(l.sourceRow)) bySource.set(l.sourceRow, []);
    bySource.get(l.sourceRow).push(l);
});
let perRowOk = true;
let perRowDetail = "";
fixture.forEach((f, i) => {
    const sourceRow = i + 2; // logical row index + 2 (header = row 1)
    const labels = bySource.get(sourceRow) || [];
    if (labels.length !== f.expectedRows) {
        perRowOk = false;
        perRowDetail += `row ${sourceRow} (${f.Naam}): expected ${f.expectedRows} labels, got ${labels.length}; `;
    }
    labels.forEach((l, idx) => {
        if (l.Category !== f.Category) {
            perRowOk = false;
            perRowDetail += `row ${sourceRow}: category ${JSON.stringify(l.Category)} != ${JSON.stringify(f.Category)}; `;
        }
        if (l.labelIndex !== idx + 1 || l.labelCount !== labels.length) {
            perRowOk = false;
            perRowDetail += `row ${sourceRow}: labelIndex/labelCount wrong; `;
        }
    });
    // Individual-mode categories emit labelQuantity 1 per label; grouped emits
    // a single label holding the full Aantal.
    const mode = T.modeFor(rules, f.Category);
    labels.forEach((l) => {
        const wantQty = mode === "individual" ? 1 : f.Aantal;
        if (l.labelQuantity !== wantQty) {
            perRowOk = false;
            perRowDetail += `row ${sourceRow}: labelQuantity ${l.labelQuantity} != ${wantQty}; `;
        }
    });
});
check("per-row category/counts/labelQuantity match the fixture", perRowOk, perRowDetail);

// 6. Duplicate names are not merged (the fixture has two RIJSTCHOCOLADE rows).
{
    const rijst = result.labels.filter((l) => String(l.Naam).startsWith("RIJSTCHOCOLADE"));
    const sources = new Set(rijst.map((l) => l.sourceRow));
    check("duplicate names stay separate rows", sources.size === 3, "RIJSTCHOCOLADE sources: " + [...sources].join(","));
}

// 7. Unknown names are rejected explicitly, never guessed.
const unknownResult = T.transform(
    [{ Naam: "BestaatNiet", Aantal: 2 }],
    products,
    rules,
);
check(
    "unknown names are rejected explicitly",
    unknownResult.unknown.length === 1 && unknownResult.labels.length === 1 && unknownResult.labels[0].Category === "",
    JSON.stringify(unknownResult.unknown),
);

// 8. Invalid Aantal (fractional, zero, negative, text) is flagged.
const invalidResult = T.transform(
    [
        { Naam: "Roggebrood", Aantal: 1.5 },
        { Naam: "Roggebrood", Aantal: 0 },
        { Naam: "Roggebrood", Aantal: -2 },
        { Naam: "Roggebrood", Aantal: "veel" },
        { Naam: "Roggebrood", Aantal: 3 },
    ],
    products,
    rules,
);
check("invalid Aantal values are flagged", invalidResult.invalid.length === 4, "got " + invalidResult.invalid.length);

// 9. rulesToEngine maps the contract rules onto the app's engine format.
const engine = T.rulesToEngine(rules, (s) => String(s).toLowerCase());
check(
    "rulesToEngine: individual -> unit, grouped -> single",
    engine["brood"] && engine["brood"].mode === "unit" && engine["koekjes"] && engine["koekjes"].mode === "unit",
    JSON.stringify(engine),
);

// 10. Static admin/etiketten.catalog.js matches docs/products.json and docs/rules.json.
check(
    "etiketten.catalog.js products match docs/products.json",
    JSON.stringify(C.products) === JSON.stringify(products),
);
check(
    "etiketten.catalog.js rules match docs/rules.json",
    JSON.stringify(C.rules) === JSON.stringify(rules),
);

// 11. admin/etiketten.rules.json and Etiketten.DEFAULT_RULES match docs/rules.json.
const expectedEngineRules = T.rulesToEngine(rules, E.norm);
check(
    "etiketten.rules.json matches docs/rules.json",
    JSON.stringify(adminRules) === JSON.stringify(expectedEngineRules),
    JSON.stringify(adminRules),
);
check(
    "Etiketten.DEFAULT_RULES matches docs/rules.json",
    JSON.stringify(E.DEFAULT_RULES) === JSON.stringify(expectedEngineRules),
    JSON.stringify(E.DEFAULT_RULES),
);

// 12. End-to-end Etiketten.parseWorkbook + catalogue lookup + applySplitRules.
{
    const sheets = [
        {
            name: "Bestellingen",
            rows: [
                ["Order ID", "Bestelnummer", "Afhaaldatum/Leverdatum", "Tijdstip", "Klantnaam"],
                [1001, 101, "25/11/2026", "16:00", "Klant A"],
            ],
        },
        {
            name: "Producten",
            rows: [
                ["Winkelnaam", "Order ID", "Bestelnummer", "PLU", "Productcode (Kassa)", "Naam", "Prijskeuze", "Opties", "Opmerking", "Aantal"],
                ...fixture.map((f) => ["Bakkerij Hans", 1001, 101, "", "", f.Naam, "", "", '""', f.Aantal]),
            ],
        },
    ];
    const parsed = E.parseWorkbook(sheets, {});
    parsed.lines.forEach((l) => {
        const cat = T.lookupCategory(C.products, l.productRaw);
        if (cat != null) l.category = cat;
    });
    const split = E.applySplitRules(parsed.lines, {});
    const speltLabels = split.filter((l) => l.product === "Spelt speciaal 100%");
    check(
        "parseWorkbook + EtikettenCatalog + applySplitRules splits bread and matches fixture",
        parsed.missing.length === 0 &&
            parsed.lines.every((l) => l.customer === "Klant A" && l.category !== "") &&
            split.length === expectedRows &&
            speltLabels.length === 2 &&
            speltLabels.every((l) => l.qty === "1"),
        `missing=${JSON.stringify(parsed.missing)} split=${split.length} spelt=${JSON.stringify(speltLabels.map((l) => l.qty))}`,
    );
}

console.log(
    failures === 0
        ? "\nAll transformation tests passed."
        : `\n${failures} check(s) failed.`,
);
process.exit(failures === 0 ? 0 : 1);