# AGENTS.md — Βεβαίωση Παραλαβής B2G (UBL 2.1 / HTML → DOCX)

Guidance for coding agents working on this repository.

## Overview

100% client-side Manifest V3 browser extension (**Chrome / Edge** and **Firefox**) that parses Greek B2G electronic invoices (**UBL 2.1 XML** and **EntersoftOne / SoftOne ECOS / Impact HTML**), enriches contract/award metadata from the **KIMDIS Open Data API** with persistent local caching, and generates populated Word (`.docx`) acceptance certificates locally using vendored `PizZip` + `DOMParser` / `XMLSerializer`.

### Repository Layout

- `extension/` — Chrome & Microsoft Edge MV3 extension (`service_worker`, `chrome.*`, `data:` URL download fallback).
- `extension-firefox/` — Firefox MV3 extension (`background.scripts`, `browser`/`chrome` `ext` wrapper, optional KIMDIS host permission button `btnGrantKimdis`, `Blob URL` downloads).
- `paralavi.docx` — Master 2-page generic Word template.
- `package_stores.py` — Builds store-ready ZIPs in `dist/` for Chrome Web Store, Edge Add-ons, and Firefox AMO (`python package_stores.py`).
- `generate_certificates.py` — Standalone Python CLI for HTML invoice visualizations.
- `docs/` — Static GitHub Pages site (`index.html`, `privacy.html`, `styles.css`, `.nojekyll`).
- `README.md`, `PRIVACY.md` — Documentation, disclaimer, and store privacy policy.

## Parity Rules

Keep Chrome/Edge, Firefox, and the master template in sync on every change:

1. `extension/ubl_parser.js` ≡ `extension-firefox/ubl_parser.js` (byte-for-byte identical).
2. `extension/docx_generator.js` ≡ `extension-firefox/docx_generator.js` (byte-for-byte identical).
3. `paralavi.docx` ≡ `extension/assets/paralavi.docx` ≡ `extension-firefox/assets/paralavi.docx` (identical SHA-256).
4. `popup.html`, `popup.css`, `popup.js`, and `background.js` maintain feature parity while keeping Firefox-specific MV3 handling (`ext`, `btnGrantKimdis`, `Blob URL` downloads, `gecko` manifest keys).

## Invoice Parsing (`ubl_parser.js`)

`UBLParser.parseInvoiceContent(rawString)` auto-detects and parses:

1. **UBL 2.1 XML** (`parseUblXml`, `<Invoice>` / `<CreditNote>`):
   - Used when the active tab exposes a UBL download link (`Save as UBL 2.1`, `fileType=4`, `.xml`) or when a local `.xml` file is loaded.
   - Extracts buyer's official address from `AccountingCustomerParty/Party/PostalAddress` (`StreetName` + `BuildingNumber` → `AddressLine/Line` → `AdditionalStreetName`, plus `PostalZone` and `CityName`).
2. **EntersoftOne / SoftOne ECOS / Impact HTML** (`parseEcosHtml`, `#aadeView` / `.elise-document-card` / `.InvoicesDocDetailed`):
   - Used when the active tab has no UBL link or when a local `.html` file is loaded.
   - Queries semantic `.field-*` classes (works in Greek and English UI) and `.InvoicesDocDetailed` for series/number and myDATA code.
   - Buyer's official address is read strictly from `#aadeView .CounterParty` (delivery address lives in `.section-distributiondetails-destination` and `.InvoicesDocDetailed`).

## KIMDIS API & Local Cache (`background.js`)

- **Base URL:** `https://cerpp.eprocurement.gov.gr/khmdhs-opendata/`
  - `SYMV` → `POST /contract` · PDF: `GET /contract/attachment/{ADAM}`
  - `AWRD` → `POST /auction` · PDF: `GET /auction/attachment/{ADAM}`
- **Contract schema:** `{ adam, title, contractNumber, contractType }`.
- **Protocol format:** Always `n/dd-mm-yyyy` (e.g. `51146/30-12-2025`), normalized via `formatContractNumber` for both API responses and cached entries.
- **Cache (`paralavi_kimdis_cache_v1` in `storage.local`):** 1-year TTL, max 500 entries, 7s timeout, automatic 429/503 backoff, and request deduplication. Manual contract edits are persisted per ADAM via `SAVE_CONTRACT_CACHE` on certificate generation.
- **Note on Diavgeia AAY (`ΑΔΑ`):** A single AAY often covers multiple contracts, so do not use it to infer contract titles.

## DOCX Rendering (`docx_generator.js`)

- Uses double-brace `{{...}}` placeholders and `replaceInParagraphPreservingRuns` to preserve formatting across split Word runs.
- **Placeholders:**
  - Buyer / Municipality: `{{MUNICIPALITY}}`, `{{MUNICIPALITY_ADDRESS}}`, `{{MUNICIPALITY_PC, MUNICIPALITY_CITY}}`, `{{MUNICIPALITY_PC}}`, `{{MUNICIPALITY_CITY}}`.
    - `ΔΗΜΟΣ {{MUNICIPALITY}}` deduplicates `ΔΗΜΟΣ` for municipalities and prints the entity name as-is for other public bodies.
    - `του Δήμου {{MUNICIPALITY}}` outputs `του Δήμου <name>` for municipalities and `του φορέα <name>` for other public bodies.
    - `{{MUNICIPALITY_CITY}}, {{INVOICE_DATE}}` omits the comma when city is empty.
  - Directorate & Signatories: `{{DIRECTORATE_NAME}}` (deduplicates leading `ΔΙΕΥΘΥΝΣΗ`/`ΔΙΕΥΘΥΝΣΗΣ`), `{{DIRECTOR_NAME}}`, `{{DIRECTOR_EMAIL}}`, `{{DIRECTOR_PHONE}}`, `{{SUPERVISOR_NAME}}`, `{{SUPERVISOR_EMAIL}}`, `{{SUPERVISOR_PHONE}}`, `{{SUPERVISOR_CLAUSE}}`.
  - Invoice & Contract: `{{INVOICE_NUMBER}}`, `{{INVOICE_DATE}}`, `{{CORP_NAME}}`, `{{ADAM}}`, `{{TENDER_TITLE}}`, `{{TENDER_NUM}}`, `{{CONTRACT_TYPE}}`, `{{ACT_TYPE}}` (genitive/accusative by context), `{{ACT_TYPE_GEN}}`, `{{PRODUCTS}}` (replaced with a styled OOXML table; CPV codes are used internally for type detection only).
- **Modes:** `promitheia` outputs Page 1 only (strips the supervisor clause and trims from the first explicit page break while preserving `<w:sectPr>`); `ypiresia` keeps both pages.

## Popup UI

Organized into 3 numbered cards:

1. **① Τιμολόγιο** — active-tab capture, `.xml`/`.html` drag-and-drop, and invoice preview.
2. **② Σύμβαση / Ανάθεση (ΚΗΜΔΗΣ)** — visible once an invoice loads; displays status pill (`ΚΗΜΔΗΣ`, `Τοπική μνήμη`, `Αναζήτηση…`, `Χειροκίνητα` / `Δεν βρέθηκε` / `Χωρίς ΑΔΑΜ`), contract summary, direct `PDF ΚΗΜΔΗΣ ↗` link whenever an ADAM is present, retry banner, and editable fields persisted per ADAM.
3. **③ Βεβαίωση Παραλαβής** — visible once an invoice loads; directorate/director/supervisor inputs, certificate mode pills, collapsible **Υπόδειγμα Word (.docx)** panel (download, upload custom `.docx`, reset), Generate button (disabled until an invoice is loaded), and disclaimer.

## Privacy & Git Hygiene

- Strictly client-side and MV3 CSP compliant. Any new external host must be added to `host_permissions` in both `manifest.json` files and documented in `PRIVACY.md`.
- Keep real invoices (`.xml`, `.html`), generated certificates (`*_βεβαίωση_παραλαβής.docx`), and `dist/` build artifacts out of git (covered by `.gitignore`).
