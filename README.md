# BillTo Check

**Catch the invoice addressed to the wrong company — even when the VAT number matches.**

BillTo Check is a working agent prototype for the **Create AI Agents Championship** (Business category). It checks an Excel invoice batch against purchase orders and a confirmed buyer registry, proposes a fix only when the evidence is unambiguous, asks a human to approve every change, and writes a separate reviewed workbook. The source workbook is never modified and nothing is sent to Peppol or the FTA.

**Live demo:** https://chakray1.github.io/billto-check/ (synthetic data only, no login or install)

## The scenario

In a UAE VAT group, two legal entities can share one VAT TRN while each has its own Peppol address (`0235:<10-digit TIN>`). An invoice can therefore carry a correctly formatted address that belongs to the wrong group company — for example, the company that receives the goods instead of the company that must be billed.

The sample workbook has three sheets:

- `Invoices` — invoice number, PO, independent contract buyer reference (`BuyerRef`), VAT TRN, current Peppol address
- `Orders` — PO, `Bill_to_ID` (who pays), `Ship_to_ID` (who receives the goods)
- `Buyers` — entity, legal name, VAT TRN, confirmed Peppol address, scheme, validity dates

In the sample, `I-102` carries the address of E-1 although order `P-42` and the contract reference say E-2; `I-103` has no address; `I-104` has no matching order. After approval the agent writes `Buyer-review-001.xlsx` with `Reviewed`, `Hold`, `Audit` and `Summary` sheets.

**The key test:** change `I-102`'s PO from `P-42` to the existing `P-41` and run again. The address now "agrees" with order `P-41`, but the contract buyer is still E-2, so the agent must **hold** the invoice. An order number is never trusted over the independent buyer reference.

## Try the agent challenge

Click **Try agent challenge**, then **Run check**. Both C and F are called Customer. C agrees with three of three unique orders, F with two. The sample source guide identifies C as the contract reference and F as the delivery recipient. Select C under **Buyer reference (contract)**, confirm the mapping and inspect the four decisions. Download the evidence checklist to see which order is missing. The C-only guard belongs to this synthetic example. For uploaded workbooks, the reviewer is responsible for identifying the contract source.

## How the agent works

1. **Goal** — verify the bill-to Peppol address of every invoice in the batch on the chosen batch date.
2. **Schema step** — canonical headers map automatically. For other layouts the agent tries aliases and local character-trigram similarity against English and Arabic invoice labels. It requires a Dice score of at least 0.72 and a lead of 0.15. Order and contract suggestions require an exact label match. When buyer references are ambiguous it compares candidates with unique orders and asks a human to confirm the independent source. A human must confirm all nonstandard mappings. If explicitly enabled for one run, the optional Pollinations endpoint may receive all sheet names and headers to suggest missing fields. Duplicate or ambiguous fields bypass this service. If unavailable, manual selection remains possible.
3. **Deterministic tools** — follow `Invoice → PO → Order (bill-to) → registry record → confirmed Peppol address`. Checks: invoice number is present and unique, dates are real calendar days, VAT TRN contains 15 digits, active addresses have a unique owner and replacements require confirmed records for both parties. PO exists and is unique; contract `BuyerRef` equals order `Bill_to_ID`; registry record exists, is unique and valid on the batch date; scheme `0235` is confirmed; VAT TRN matches; the current address is compared with the confirmed address of the bill-to entity.
4. **Decisions** — `Match` (keep), `Replace` / `Fill` (propose a change with an evidence chain and cell coordinates), or `Hold` (missing/duplicate/expired/conflicting/unknown data — stop and ask a human).
5. **Human approval** — every proposed change is approved or rejected explicitly. The approval is tied to a hash of data + mapping + batch date. Editing any cell voids approvals and blocks export until the check is re-run. Export locks decisions for that run; asking again returns the same workbook.
6. **Safe write** — the source is parsed in memory and never re-saved. The output workbook is built in memory, re-opened and verified (row completeness, audit count, identifiers stored as text, no formulas), then offered for download.

`.xlsm`/macro-enabled files, external links, formulas, encrypted/unreadable files, files over 5 MB and workbooks missing the required sheets are rejected before any check. Cell text and comments are treated as data, never as instructions. All state lives in the browser tab; there is no server, cookie or local storage.

## Limits

- Start each sheet at A1. Use text identifiers and ISO dates (YYYY-MM-DD). The demo checks internal consistency only.

- One use case: UAE supplier, normal domestic B2B sale, one header per invoice, one order per invoice, buyer with a confirmed Peppol address.
- Not tax advice; does not determine tax status, confirm network registration, produce official XML or transmit invoices.
- Intra-group supplies, branches without separate legal status, exports, special addresses, credit notes and unknown transaction types go to a human.
- In this public demo the buyer registry is part of the synthetic workbook. In a live pilot it would come from a separately controlled source.
- All names, VAT numbers, TINs, addresses and emails are fictional.

## Run locally

No build step. Serve the folder over HTTP:

```bash
python -m http.server 8765
# open http://127.0.0.1:8765/
```

## Tests

29 browser acceptance checks drive the real UI (Playwright + Edge): 12 standard cases, 6 disputed-data cases, 6 safety/security cases, plus Arabic headers, a duplicate column, the agent challenge, a simulated service outage and invalid inputs.

```bash
python -m pip install openpyxl playwright
node --test tests/engine-regression.cjs tests/agent-regression.cjs
python tests/run_acceptance.py
```

Latest result: **29/29 passed** (see `tests/acceptance-results.json`). Exported evidence workbooks are written to `tests/outputs/` (not committed). Rules version: `billto-rules-1.1`.

## Files

- `index.html`, `styles.css`, `app.js` — interface and state machine
- `agent.js` — local field suggestions, order comparisons and evidence checklist
- `engine.js` — pure schema-analysis, verification and export logic
- `vendor/xlsx.full.min.js` — SheetJS Community Edition 0.20.3 (Apache-2.0)
- `tests/` — fixture generator, fixtures and acceptance harness

## License

Prototype code © 2026 Gleb, released under the MIT License. SheetJS CE is distributed under Apache-2.0. The workbook data is synthetic and may be reused freely.
