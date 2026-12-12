# Etiketten — design proposal

Redesign of `admin/etiketten.html` for Bakkerij Hans: the owner's flow is
**upload the Excel from the ordering tool → edit the rows → generate the label
document(s) for the printer.** Row editing is the core new capability.

 > Note: the ui-ux-pro-max search database could not be queried (no Python on
 > this machine); this proposal follows the skill's built-in priority rules
 > (accessibility, touch/interaction, forms & feedback, layout) and the
 > frontend-design guidance instead.

## 1. Design direction

**"Bestelboek" (order ledger) on a warm workbench.** The page should feel like
the bakery's own paper order book digitised: warm cream paper, hairline rules,
tabular numerals, one burnt-orange action colour. It is a daily back-office
tool for staff who may be older and rushed — density, clarity and speed beat
decoration. Boldness is spent in exactly one place: the editable rows table,
which is the centrepiece of step 2. Everything else stays quiet.

- Palette stays warm and bakery-native (cream + orange-brown) but the
  interactive orange is darkened to pass WCAG AA on white for small text.
- Typography: self-hosted **Inter** (already in the project) for UI at a dense
  14px base; `tabular-nums` for all numbers; system fallbacks. DM Serif Display
  is deliberately *not* used — this is a tool, not a shop front.
- One accent, used only for: primary action, active step, focus ring, links.

## 2. Information architecture — the 3-step flow

A sticky header carries the title, a **step rail** (1 Bestand → 2 Controleren &
aanpassen → 3 Afdrukken) and the manual-rows button. Steps activate/deactivate
as state changes; completed steps get a check. The rail is orienting, not a
wizard: all sections stay on one scrollable page so nothing is ever "lost
behind a tab".

```
┌──────────────────────────────────────────────────────────────┐
│ Etiketten afdrukken   ① Bestand — ② Controleren — ③ Afdrukken│
│                                    [Handmatige etiketten (n)]│
├──────────────────────────────────────────────────────────────┤
│ ① upload dropzone (drag&drop or click)                        │
│    filename · sheets · "Vervangen"                             │
│    [mapping fallback when columns are unrecognised]           │
│                                                              │
│ ② Controleren & aanpassen                                     │
│    toolbar: search · [split/merge/delete/duplicate actions]   │
│    ┌ table (editable cells) ─────────────────────────────┐    │
│    │ ☐ Product  Aantal  Klant  Datum  …  →N etiketten    │    │
│    │   …hairline rows, manual rows accented left in brand│    │
│    └─────────────────────────────────────────────────────┘    │
│                                                              │
│    [Verdeling per categorie]  [Afdruk-instellingen]  [Afdrukken]│
│    (menu-popovers behind buttons, not a sidebar)               │
│                                                              │
│ ③ Afdrukken                                                   │
│    summary line · [Afdrukken / PDF]                          │
│    live mm-accurate page preview                              │
│    manual-rows drawer (full editable rows in stap 2)          │
└──────────────────────────────────────────────────────────────┘
```

**No sidebar.** All settings live behind menu-popover buttons in the table
toolbar / print step:

- **Verdeling per categorie** (rules wizard popover): every category the
  current data shows (plus stored/default ones), each with a visible label
  count and total qty, a radio group (1 etiket per regel / 1 etiket per stuk /
  N stuks per etiket), a per-N input + help line, and a "↺ Standaard" reset
  button that appears when the rule is customised. Changes apply instantly
  (label counts re-render, preview re-paginates). Reset removes the stored
  override and restores the default.
- **Afdruk-instellingen** (print popover): format (A4 2×8 / 3×8 / 57×32 /
  102×76), sort mode, date filter, start-at-label (skip), horizontal/vertical
  offset (mm) inside a `<details>`, and the print button.

The table plus the print preview are the main focus — everything else is a
popover that pops over the page, not a permanent column. The layout is
full-width (max ~118rem) with deliberately tight padding so the table has
breathing room; the table is fluid (no fixed min-width) and scrolls only
below ~56rem. Print CSS hides all chrome; only `.pages` prints.

## 3. The editable rows table (centrepiece)

One row per **order line** — Excel lines first, then manual rows (added from
the drawer) as full editable rows with a brand-accent left border. Manual
rows are the same surface as Excel rows: editable cells, delete, bulk merge /
split / duplicate, search, undo — everything.

Columns:

| Column | Type | Notes |
|---|---|---|
| ☐ select | checkbox | header checkbox = select all visible; drives bulk bar |
| Product | text input | editable; empty product flagged |
| Aantal | number input | editable; drives the split-rule count live |
| Klant | text input | editable; empty flagged with a subtle warn dot |
| Afhaaldatum | date input | editable when parseable; dd/mm/jj via `input[type=date]` |
| Bestelnummer | text input | editable |
| Categorie | text input | editable; changing it re-applies split rules for that row |
| Opties | read-only text | variant/remark joined, truncated with `title` |
| Opmerking | text input (manual rows) | editable remark for manual rows |
| → etiketten | derived badge | count this row becomes under current rules (1 / qty / ⌈qty/per⌉) |
| rij | actions | delete button (ghost-danger) |

Interaction rules:

- **Commit on blur or Enter.** Edits mutate the parsed line in place, then a
  debounced `refresh()` recomputes split counts, n/m badges, summary and the
  preview. No modals, no "save" button — the table *is* the editor.
- **Derived data reacts live:** editing Aantal on a "1 etiket per stuk"
  category updates the →N badge and the preview; changing a category re-runs
  `ruleFor` for that row.
- **Delete:** per-row trash button; row fades out; a toast offers
  "Ongedaan maken" (5 s). Bulk delete uses the same undo (restores the exact
  removed slice). Manual-row deletes write back to localStorage; undo restores
  them too.
- **Bulk bar** (appears when ≥1 checked): `Verwijderen (n)`, `Samenvoegen`,
  `Splitsen`, `Dupliceren`.
  - **Samenvoegen (merge)** — only offered when the selection is one
    same-type group: same product + category + bestelnummer + klantnaam.
    Merging sums Aantal into one row (same order/date retained); rows that
    don't group are left alone and the toast says how many merged. Different
    types are *never* joined.
  - **Splitsen (split)** — only offered for a single selected row with
    qty > 1. The row is replaced by N rows; the total element count never
    exceeds the original order (e.g. 3 → 2 + 1). A small inline form (number
    of rows N, label "Verdeel X × …") opens inside the bulk bar.
  - **Dupliceren** — only for a single row; appends N copies below it.
- **Search/filter:** one text input filters visible rows on
  product/klant/bestelnummer (case/diacritic-insensitive via `E.norm`).
  Filtering never deletes; bulk actions apply to *checked* rows only.
- **Manual rows** are added via the drawer (product required; category,
  qty, klant, afhaaldatum, bestelnummer, opmerking optional). They appear as
  full editable rows in this table (accented left border), are written back
  to `etiketten.manual.v1` on every change, and persist across reloads and
  file changes. Deleting/merging a manual row writes the change back too.
- **Empty/error states:** no file → dropzone invitation; file with 0 lines →
  status explains; unmapped columns → mapping fallback panel inside step 1
  (kept from current build); the blocking view still leaves the table usable
  for manual rows.
- Rows missing klant or afhaaldatum get a 2px left accent in warn colour and
  a `title` tooltip — visible but not loud.

## 4. Component spec

Tokens (`:root`):

```
--paper      #f4eee1   page background (warm)
--card       #fbf8f1   panels/table surface
--card-2     #f1e9da   inset/hover rows
--ink        #2c2c2c   primary text
--ink-soft   #6d6355   secondary text (≥4.6:1 on card)
--line       #ddd2bd   hairline borders
--line-strong #c9bb9f  table header rule
--brand      #96551f   interactive orange (5.8:1 on white) — buttons, active step, focus
--brand-ink  #7c4517   hover/pressed
--brand-tint #f6e8d8   selected row / badge background
--ok         #2f6e3e   success status
--warn       #8a4b00   warning status / row accent
--danger     #b42318   delete, errors (4.5:1+)
--focus      #b26a2a   focus outline (3px, offset 2)
```

Type: Inter 400/600/700; base 0.875rem (14px) for the tool, h1 1.25rem/700,
section titles 0.8125rem/700 letterspaced 0.02em (sentence case, not caps),
numbers `font-variant-numeric: tabular-nums`.

Spacing scale: 4/8/12/16/24. Radii: 6px controls, 10px panels, 999px badges.

Buttons:
- **primary** — `--brand` fill, white text, 44px min height, hover `--brand-ink`.
- **secondary** — card surface, 1px `--line-strong`, ink text.
- **ghost-danger** — transparent, `--danger` text, hover tint.
- **disabled** — solid muted solid color, `not-allowed` (never just opacity).

Feedback: single `role="status"` line under the table for counts/warnings
(warn colour when warnings exist, danger for errors); transient **toast**
bottom-left for undo-able actions with an "Ongedaan maken" button; focus rings
always visible; all dynamic regions announced via `aria-live="polite"`.

Badges: →N etiketten = pill on `--brand-tint` with `--brand` text; n/m order
badge stays inside the printed label only.

## 5. Dutch microcopy (key states)

| Moment | Copy |
|---|---|
| First load | "Sleep het orderbestand hierheen of klik om te bladeren." |
| Parsed | "14 orderlijnen (blad “Producten”) → 14 etiketten." |
| Unmapped columns | "Niet alle kolommen werden herkend. Kies hieronder welke kolom bij elk veld hoort." |
| Warnings | "157 zonder afhaaldatum · 2 zonder klantnaam." |
| Empty after filter | "Geen regels gevonden voor dit filter." |
| Row deleted | toast: "Rij verwijderd." + [Ongedaan maken] |
| Merged | toast: "2 regels samengevoegd." |
| Split | toast: "1 regel gesplitst in 2 rijen." |
| Ready to print | "157 etiketten voor 31 bestellingen op 10 bladen." + print hint |
| Print hint | "Kies in het printvenster schaal '100 %', marges 'Geen'. 'Opslaan als PDF' bewaart een bestand." |

## 6. Accessibility

- Contrast: all text ≥4.5:1; interactive orange darkened to `#96551f` precisely
  for this. Warn/danger hues checked against card background.
- Keyboard: every cell is a real input (tab order = visual order); Enter commits;
  Escape in a cell reverts to the stored value; drawer + popovers close on
  Escape; step rail items are buttons with `aria-current="step"`; popovers have
  `role="dialog"` + `aria-labelledby` + `aria-expanded` on their triggers.
- Table semantics: real `<table>` with `<th scope="col">`; checkboxes have
  accessible names ("Rij selecteren: <product>"); bulk bar is
  `aria-live="polite"`.
- Motion: only state-change motion (row fade, drawer slide, toast), all wrapped
  in `@media (prefers-reduced-motion: no-preference)`.
- Touch: row controls ≥40px hit area; table horizontally scrollable on narrow
  screens (no page-level horizontal scroll).

## 7. Keep vs remove/replace

**Keep (logic untouched):** `etiketten.js` parsing/split/paginate/sort;
localStorage keys `etiketten.mapping.v1`, `etiketten.rules.v1`,
`etiketten.manual.v1`; rules JSON import/export; manual-rows drawer;
mm-precise print preview & `@page` switching; column-mapping fallback;
offset calibration; skip-start; sort modes; auto-split rules engine.

**Replace:** flat control panels → step rail + menu-popovers; raw file input →
dropzone; read-only preview → editable table feeding the same preview;
status line → status + undo toast; sidebar → popover-based settings
(rules wizard + print settings).

**Add:** editable table (section 3), bulk merge/split/duplicate, search filter,
row-level warn accents, manual rows as first-class editable rows,
`font-src 'self'` CSP addition + self-hosted Inter.

## 8. Data pipeline: catalogue-driven categorisation

`docs/instructions.md` (analysis handoff) defines the transformation contract;
`admin/etiketten.transform.js` implements it as a pure module (browser global
`EtikettenTransform` + Node `module.exports`), and `admin/test.mjs` holds the
acceptance tests (`node admin/test.mjs`).

- **Catalogue** (`docs/products.json`, fetched same-origin at start): exact
  product name → category. The catalogue is leading — `Naam` is looked up
  verbatim (no trimming/normalising, so multi-space names like
  `RIJSTCHOCOLADE   10 Sintjes en pietjes VEGAN` and trailing-space keys such
  as `Overige lekkernijen ` match exactly). Unknown names are rejected
  explicitly (status warning, row keeps no category, nothing is guessed or
  dropped).
- **Rules** (`docs/rules.json`): per category, `"individual"` → N labels of
  labelQuantity 1, `"grouped"` → one label holding N; converted to the
  app's rule-engine format (`individual`→`unit`, `grouped`→`single`) and
  merged into the defaults the wizard edits on top of (localStorage still
  wins per category).
- **Pipeline:** `E.parseWorkbook` (also exposes `productRaw`, the untrimmed
  name) → catalogue lookup assigns `line.category` → `E.applySplitRules`
  expands per the rules → table badges, wizard and mm-precise preview follow.
  `Aantal` is validated as a positive safe integer; invalid rows are flagged,
  never silently fixed. Input order is preserved and duplicate names are never
  merged.
- **Acceptance (verified):** the supplied XLSX (4 orders, 14 lines, 42
  units) yields exactly 19 label rows with sum(labelQuantity) = 42; all 14
  names match the catalogue exactly.
