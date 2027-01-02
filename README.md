# @eq-solutions/documents

Shared branded-document engine for the EQ suite. One tenant brand kit in,
consistent Word / Excel documents out, for every app. Design and rationale:
`eq-context/eq/documents/branded-document-kit-design-2026-09-23.md`.

**Status: v0.1 — in production use.** eq-shell, eq-service, and eq-field all
consume this package on `main` today (see Consuming below).

## What it does

| Module | Purpose |
|---|---|
| `brand.normalise(tenant, rawBranding)` | The one mapping from a tenant's raw `organisations.branding` jsonb to a `TenantBrandKit` (`@eq-solutions/contracts`). Understands today's legacy keys (`gateLogo` HTML, `hubLogo`, `gateLogoDark`) and tomorrow's structured `logos.*`. Missing values fall back to the **neutral grey** kit — never another tenant's brand. |
| `brand.withMeasuredLogos(result, measure)` | Fills logo dimensions from a caller-supplied measurer for legacy URLs. |
| `brand.fromHandoffClaims(tenant, claims)` | Adapter for eq-service's Shell→Service JWT brand claims. |
| `brand.contrastRatio / meetsAA / textOn` | WCAG helpers (moved from eq-shell `src/lib/contrast.ts`). |
| `brand.readableText(hex, surface?)` / `docx.brandText(kit, role, surface?)` | A brand colour as text, darkened only as far as it needs to reach 4.5:1. Every kit style uses it. **An app that colours its own text must too**: `kit.palette.*` is for fills and rules. |
| `docx.docxStyles(kit)` | Named Word styles from the kit: `DocTitle DocSubtitle DocH1 DocH2 DocBody DocSmall DocTableHead DocTableCell DocFooter`. The styles gallery in Word shows them; one edit restyles the file. |
| `docx.createDocument(kit, …)` | `docx` Document with those styles, A4/2 cm, and the kit's legal footer on every section. |
| `docx.masthead / footer / h1 / h2 / body / small / kvTable / dataTable / logoRun` | The shared vocabulary eq-field's `docx-builder.js` and eq-service's `lib/reports/*` each hand-roll today. Logo height is always derived from the **stored** aspect ratio. |
| `docx.kpiRow / toc / pageHeader` | Report layout blocks: headline stat tiles, a clickable contents list (link to `h1/h2(text, { bookmark })`), and a running page header (`createDocument({ header })`). `h1/h2` also take `{ pageBreakBefore }`. |
| `dataTable` cell `{ text, status: 'pass' \| 'fail' \| 'warn' }` | Tinted, bold result cell. Fixed colours (`STATUS_TINT`), same exception class as `ALERT_AMBER`, allow-listed in preflight. |
| `docx.toBlob / toBuffer / toUint8Array` | Browser and server serialisation. |
| `xlsx.tableSheet(workbook, kit, …)` | A finished, branded table on a tab: logo, title, headings, rows, print set-up. For spreadsheets handed to someone, not ones loaded back in. ESM only. |
| `xlsx.xlsxTheme / applyHeaderRow / applyBodyRows` | The colours and fonts on their own, for a layout `tableSheet` doesn't cover. ESM only. |
| `preflight.preflightDocx(kit, bytes)` | The six-line brand check on the bytes actually written: `Brand check: ✓ logo ✓ ratio ✓ palette ✓ fonts ✓ flat ✓ footer`. CI runs it on golden documents. Pass `{ logoBytes }` to compare the embedded logo; without it a placed logo reads `– logo (not checked)`, and so does any picture with no label (give `imageRun` a `kind`, or an `ImageRun` an `altText` name). `palette` also fails text that is hard to read on its background. `footer` also fails a second company name or ABN; pass `{ footerCompanies }` for a customer the footer is meant to name. |

## Consuming

| App | Context | Where its version is set |
|---|---|---|
| eq-shell | bundled (Vite + Netlify functions), Word and Excel | `package.json` |
| eq-service | bundled (Next), report kits under `lib/reports/` | `package.json` |
| eq-field | vanilla JS, no bundler: vendored `dist/documents.iife.js` (`window.EQDocuments`) | `scripts/vendor/eq-documents/VERSION`, drift-guarded by `.github/workflows/documents-drift.yml` |
| eq-cards | Flutter, consumes the **contract only** (`@eq-solutions/contracts` `brand-kit.schema.json`) | none |

Versions are not repeated here: read them from each app.

Both `dist/` outputs are committed; CI fails if a fresh build differs. The
IIFE bundles `docx`, `jszip` and the contract; it excludes `exceljs` on
purpose (Field has no spreadsheet writer; size budget 600 KB, currently ~375 KB).

## Rules baked in

- A kit is produced only by `brand.normalise` (or the canonical RPC that
  mirrors it). Consumers never assemble one by hand.
- Missing brand values render **neutral grey**, never EQ's or any other
  tenant's colours. A grey document is a visible "finish your brand card".
- No real tenant's values live in this repo. Tests use synthetic tenants.
- Logo height comes from stored dimensions. Nothing re-measures at render time.
- A logo must be a PNG, JPEG, GIF or BMP file, judged by its bytes. SVG and WebP are left out, and preflight
  says the logo is missing. Photos keep their own shape inside the box asked for.
- A JPEG a camera saved turned or mirrored (its EXIF orientation tag) is shown upright. Word ignores the tag,
  so the picture is turned in the file and the tag in the embedded copy is set to "leave as is".
- Caller text is cleaned once (`src/text.ts`): line breaks are kept, characters
  Word can't open are removed, null becomes blank.
- Flat: no gradients, shadows or effects. `preflight` fails on them.

## Proof

Every pull request builds sample Word files for four made-up brands, and spreadsheets for two of them (`proof/samples.mjs`), then:

1. **Validity.** Microsoft's Open XML validator must find no errors. It is also run on two deliberately broken files, which it must reject. Two known faults that exceljs writes into every spreadsheet are ignored (`proof/validator/Program.cs`).
2. **Looks.** Each page is drawn and compared with `proof/approved/`. Any visible change fails until it is approved.

To approve a change you meant: look at the `page-pictures` artifact on the run, then
`npm run proof:samples && npm run proof:pages -- --approve` (needs Docker and
poppler 24.02, as on Ubuntu 24.04) and commit `proof/approved/`.

What this does not prove: pages are drawn by LibreOffice, the converter the apps
use for PDFs, not by Word or Excel.

## Developing

```sh
npm install
npm run typecheck
npm run build      # dist/documents.esm.js + dist/documents.iife.js + dist/types — commit them
npm test           # node:test against dist/, incl. golden documents + IIFE smoke test
```

Bump the version + tag `vX.Y.Z` on every change consumers should pick up. The
Release workflow fails if the tag and `package.json` disagree, then attaches `dist/` to the GitHub release.

© 2026 CDC Solutions Pty Ltd. Proprietary and confidential.
