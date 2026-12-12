# Bakery order transformation: implementation handoff

Integrate this into the existing static frontend. Do not build a backend, desktop application, or replacement UI. The only runtime user input is an XLSX order export. Bundle the catalogue and rules as static JSON imports or literals. Use the existing XLSX parser if available, otherwise SheetJS. All processing is local in the browser; do not upload customer data.

## Source evidence
- `bakker.xlsm`, `producten!A:B`: 104 nonempty product mappings, headers `Productnaam`, `Categorienaam`. `products.json` contains the exact strings, including capitalization, internal spaces and the trailing space in `Overige lekkernijen `. Do not normalize these silently.
- `Blad1`: 157 historical product lines, with category in column P (no header). These are different orders from the supplied XLSX, not a verified expansion output.
- `programma!A2:A5`: Brood, Taarten, Chocolade (Lactosevrij), Koekjes. These are the four candidate expansion categories. The workbook does not establish that they actually trigger expansion; confirm with bakery or existing label implementation. `rules.json` is a proposed configuration, not verified legacy behavior.
- `programma!P2` contains `=VLOOKUP(F2,producten!B:B,2,0)` with cached #N/A; do not implement this broken formula.
- Prior analysis identified an import/category lookup macro and a button opening `https://bakkerijhans.be/admin/etiketten.html`. VBA was not independently re-extracted during this handoff. No website logic is included or verified.

## Input contract
Read worksheet `Producten`, header row 1. Exact headers in order:
`Winkelnaam`, `Order ID`, `Bestelnummer`, `PLU`, `Productcode (Kassa)`, `Naam`, `Prijskeuze`, `Opties`, `Opmerking`, `Aantal`, `Gram`, `Personen`, `Eenheidsprijs`, `Prijstype`, `Totaal`.
`Bestellingen` contains order/customer information; not required for categorization or expansion. If the existing UI needs customer details, join by `Order ID`, not customer name. Preserve identifiers, variants, options and comments. Do not merge rows with identical names. Preserve input order.

## Transformation contract
1. Convert Producten to array of objects with original headers as keys.
2. Look up exact `Naam` in products.json. Reject unknown names explicitly; do not silently guess categories.
3. Validate `Aantal` as a positive safe integer. Fractional quantities are not supported by this proposed label rule.
4. Determine category mode from rules.json. Individual mode emits N labels with labelQuantity=1; grouped emits one label with labelQuantity=N.
5. Keep original fields including Aantal and prices intact as source metadata. Use labelQuantity for label rendering, never sum duplicated source totals. If exporting actual split financial rows, define separate allocation logic first (discounts, weight-based prices and rounding are unverified).
6. Output also includes Category, labelIndex, labelCount, sourceRow (logical row index + 2; not physical Excel row if blank rows were skipped). No sorting or cross-order aggregation is assumed.

`transform.mjs` provides a reference implementation and a browser File/SheetJS adapter. Integrate with existing app architecture. Example:
```js
import products from './products.json';
import rules from './rules.json';
import { readOrders, transform } from './transform.mjs';
const rows = await readOrders(file, XLSX);
const labels = transform(rows, products, rules);
```
JSON import syntax depends on the existing bundler; alternatively fetch static assets from the same origin or embed literals. No remote API is needed.

## Acceptance criteria
The supplied XLSX contains 4 orders, 14 product lines, 42 total units. All 14 names match exactly. Under the proposed four-category rule, 19 label rows result, and sum(labelQuantity) = 42. `fixture.json` contains all 14 product names, quantities, expected categories and proposed row counts, without customer information. Run `node test.mjs` for pure transformation tests. These tests do not establish parity with the legacy website and do not exercise browser XLSX parsing. Confirm expansion rules before production deployment. Keep existing label layout and UI unchanged unless requested.
