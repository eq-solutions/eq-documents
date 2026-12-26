var __defProp = Object.defineProperty;
var __export = (target, all) => {
  for (var name in all)
    __defProp(target, name, { get: all[name], enumerable: true });
};

// src/brand/index.ts
var brand_exports = {};
__export(brand_exports, {
  contrastRatio: () => contrastRatio,
  extractImageUrl: () => extractImageUrl,
  fromHandoffClaims: () => fromHandoffClaims,
  hexToRgb: () => hexToRgb,
  luminance: () => luminance,
  meetsAA: () => meetsAA,
  meetsAAA: () => meetsAAA,
  mimeFromUrl: () => mimeFromUrl,
  normalise: () => normalise,
  readableText: () => readableText,
  textOn: () => textOn,
  withMeasuredLogos: () => withMeasuredLogos
});

// src/brand/normalise.ts
import {
  BRAND_KIT_VERSION,
  DOC_BODY_SAFE_FONTS,
  NEUTRAL_BRAND_KIT,
  toHex6
} from "@eq-solutions/contracts";
var LOGO_MIMES = ["image/png", "image/svg+xml", "image/webp", "image/jpeg"];
function asRecord(v) {
  return typeof v === "object" && v !== null && !Array.isArray(v) ? v : {};
}
function asString(v) {
  return typeof v === "string" && v.trim() !== "" ? v.trim() : void 0;
}
function extractImageUrl(v) {
  const s = asString(v);
  if (!s) return void 0;
  if (!s.includes("<")) return s;
  const m = s.match(/<img[^>]*\ssrc\s*=\s*["']([^"']+)["']/i);
  return m?.[1];
}
function mimeFromUrl(url) {
  const clean = url.split("?")[0].split("#")[0].toLowerCase();
  if (clean.endsWith(".png")) return "image/png";
  if (clean.endsWith(".svg")) return "image/svg+xml";
  if (clean.endsWith(".webp")) return "image/webp";
  if (clean.endsWith(".jpg") || clean.endsWith(".jpeg")) return "image/jpeg";
  if (clean.startsWith("data:image/png")) return "image/png";
  if (clean.startsWith("data:image/svg+xml")) return "image/svg+xml";
  return void 0;
}
function toLogoAsset(v) {
  const o = asRecord(v);
  const url = asString(o.url);
  const widthPx = typeof o.widthPx === "number" ? o.widthPx : Number(o.widthPx);
  const heightPx = typeof o.heightPx === "number" ? o.heightPx : Number(o.heightPx);
  const mime = asString(o.mime) ?? (url ? mimeFromUrl(url) : void 0);
  if (!url || !(widthPx > 0) || !(heightPx > 0) || !mime || !LOGO_MIMES.includes(mime)) return void 0;
  return { url, widthPx, heightPx, mime };
}
function normalisePalette(raw) {
  const o = asRecord(raw);
  const neutralised = [];
  const pick = (k) => {
    const hex2 = toHex6(o[k]);
    if (hex2) return hex2;
    neutralised.push(k);
    return NEUTRAL_BRAND_KIT.palette[k];
  };
  const palette = { primary: pick("primary"), deep: pick("deep"), ice: pick("ice"), ink: pick("ink") };
  const accent = toHex6(o.accent);
  if (accent) palette.accent = accent;
  return { palette, neutralised };
}
function normaliseFonts(raw) {
  const o = asRecord(raw);
  const heading2 = asString(o.heading);
  const body2 = asString(o.body);
  const docBodyRaw = asString(o.docBody);
  const docBody = docBodyRaw && DOC_BODY_SAFE_FONTS.includes(docBodyRaw) ? docBodyRaw : void 0;
  const fromTenant = Boolean(heading2 && body2 && docBody);
  return {
    fonts: {
      heading: heading2 ?? NEUTRAL_BRAND_KIT.fonts.heading,
      body: body2 ?? heading2 ?? NEUTRAL_BRAND_KIT.fonts.body,
      docBody: docBody ?? NEUTRAL_BRAND_KIT.fonts.docBody
    },
    fromTenant
  };
}
function normaliseLegal(raw) {
  const o = asRecord(raw);
  const legal = {};
  for (const k of ["abn", "address", "phone", "email", "web"]) {
    const v = asString(o[k]);
    if (v) legal[k] = v;
  }
  return legal;
}
function normalise(tenant, branding) {
  const b = asRecord(branding);
  const { palette, neutralised } = normalisePalette(b.palette);
  const { fonts, fromTenant: fontsFromTenant } = normaliseFonts(b.fonts);
  const legal = normaliseLegal(b.legal);
  const structured = asRecord(b.logos);
  const logos = {};
  const light = toLogoAsset(structured.light);
  const dark = toLogoAsset(structured.dark);
  const mark = toLogoAsset(structured.mark);
  if (light) logos.light = light;
  if (dark) logos.dark = dark;
  if (mark) logos.mark = mark;
  const legacyLogos = {};
  if (!light) {
    const url = extractImageUrl(b.gateLogo) ?? extractImageUrl(b.sidebarLogoHtml) ?? extractImageUrl(b.hubLogo);
    if (url) legacyLogos.light = url;
  }
  if (!dark) {
    const url = extractImageUrl(b.gateLogoDark);
    if (url) legacyLogos.dark = url;
  }
  const displayName = asString(tenant.name) ?? tenant.slug;
  const legalName = asString(asRecord(b.legal).legalName) ?? asString(tenant.legalName) ?? displayName;
  const kit = {
    kitVersion: BRAND_KIT_VERSION,
    tenant: { id: tenant.id, slug: tenant.slug, legalName, displayName },
    palette,
    logos,
    fonts,
    legal,
    policy: { flat: true },
    complete: neutralised.length === 0 && Boolean(light) && fontsFromTenant
  };
  return { kit, legacyLogos, neutralised, fontsFromTenant };
}
async function withMeasuredLogos(result, measure) {
  const logos = { ...result.kit.logos };
  for (const role of ["light", "dark"]) {
    const url = result.legacyLogos[role];
    if (!url || logos[role]) continue;
    const mime = mimeFromUrl(url);
    if (!mime) continue;
    const dims = await measure(url).catch(() => null);
    if (dims && dims.widthPx > 0 && dims.heightPx > 0) logos[role] = { url, widthPx: dims.widthPx, heightPx: dims.heightPx, mime };
  }
  const complete = result.neutralised.length === 0 && Boolean(logos.light) && result.fontsFromTenant;
  return { ...result.kit, logos, complete };
}
function fromHandoffClaims(tenant, claims) {
  const branding = {
    palette: { primary: claims.brand_color, deep: claims.brand_deep, ice: claims.brand_ice, ink: claims.brand_ink },
    gateLogo: claims.brand_doc_logo_url ?? claims.brand_logo_url,
    gateLogoDark: claims.brand_doc_logo_dark_url,
    fonts: claims.brand_fonts,
    legal: claims.brand_legal
  };
  return normalise(tenant, branding);
}

// src/brand/contrast.ts
function hexToRgb(hex2) {
  const s = hex2.replace(/^#/, "");
  return [parseInt(s.slice(0, 2), 16), parseInt(s.slice(2, 4), 16), parseInt(s.slice(4, 6), 16)];
}
function channel(c) {
  const v = c / 255;
  return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
}
function luminance(hex2) {
  const [r, g, b] = hexToRgb(hex2);
  return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b);
}
function contrastRatio(a, b) {
  const la = luminance(a);
  const lb = luminance(b);
  const [hi, lo] = la > lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}
function meetsAA(fg, bg) {
  return contrastRatio(fg, bg) >= 4.5;
}
function meetsAAA(fg, bg) {
  return contrastRatio(fg, bg) >= 7;
}
function textOn(fillHex, inkHex) {
  return contrastRatio("FFFFFF", fillHex) >= contrastRatio(inkHex, fillHex) ? "FFFFFF" : inkHex;
}
function readableText(hex2, surfaceHex = "FFFFFF", min = 4.5) {
  const rgb = hexToRgb(hex2);
  for (let step = 0; step < 100; step++) {
    const c = step === 0 ? hex2 : rgb.map((v) => Math.round(v * (100 - step) / 100).toString(16).padStart(2, "0")).join("").toUpperCase();
    if (contrastRatio(c, surfaceHex) >= min) return c;
  }
  return "000000";
}

// src/docx/index.ts
var docx_exports = {};
__export(docx_exports, {
  ALERT_AMBER: () => ALERT_AMBER,
  ALERT_INK: () => ALERT_INK,
  DOC_STYLE_IDS: () => DOC_STYLE_IDS,
  FALLBACK_FONT: () => FALLBACK_FONT,
  HAIRLINE: () => HAIRLINE,
  HEADER_FILL_LUMINANCE_MAX: () => HEADER_FILL_LUMINANCE_MAX,
  STATUS_COLOR: () => STATUS_COLOR,
  STATUS_TINT: () => STATUS_TINT,
  accentOf: () => accentOf,
  alertTable: () => alertTable,
  body: () => body,
  brandText: () => brandText,
  createDocument: () => createDocument,
  dataTable: () => dataTable,
  docxStyles: () => docxStyles,
  fixedColumns: () => fixedColumns,
  footer: () => footer,
  footerText: () => footerText,
  h1: () => h1,
  h2: () => h2,
  h3: () => h3,
  imageRun: () => imageRun,
  kpiRow: () => kpiRow,
  kvTable: () => kvTable,
  logoRun: () => logoRun,
  masthead: () => masthead,
  mutedInk: () => mutedInk,
  pageA4: () => pageA4,
  pageHeader: () => pageHeader,
  photoGrid: () => photoGrid,
  readableFill: () => readableFill,
  signatureCell: () => signatureCell,
  signatureGrid: () => signatureGrid,
  small: () => small,
  softFill: () => softFill,
  spacer: () => spacer,
  tableHeadFill: () => tableHeadFill,
  textRuns: () => textRuns,
  toBlob: () => toBlob,
  toBuffer: () => toBuffer,
  toUint8Array: () => toUint8Array,
  toc: () => toc
});

// src/docx/styles.ts
import { AlignmentType, BorderStyle } from "docx";
import { DOC_BODY_SAFE_FONTS as DOC_BODY_SAFE_FONTS2 } from "@eq-solutions/contracts";
var SAFE_FONTS = /* @__PURE__ */ new Set([...DOC_BODY_SAFE_FONTS2, "Segoe UI", "Georgia", "Times New Roman", "Roboto"]);
var FALLBACK_FONT = "Arial";
function docFont(font) {
  return SAFE_FONTS.has(font) ? font : { ascii: font, hAnsi: font, cs: FALLBACK_FONT, eastAsia: FALLBACK_FONT };
}
var DOC_STYLE_IDS = [
  "DocTitle",
  "DocSubtitle",
  "DocH1",
  "DocH2",
  "DocH3",
  "DocBody",
  "DocSmall",
  "DocTableHead",
  "DocTableCell",
  "DocFooter"
];
function accentOf(kit) {
  return kit.palette.accent ?? kit.palette.deep;
}
function brandText(kit, role, surface = "FFFFFF") {
  return readableText(role === "accent" ? accentOf(kit) : kit.palette[role], surface);
}
function mutedInk(kit) {
  const ink = kit.palette.ink;
  const mix = (i) => Math.round(parseInt(ink.slice(i, i + 2), 16) * 0.6 + 255 * 0.4);
  return readableText([0, 2, 4].map((i) => mix(i).toString(16).padStart(2, "0")).join("").toUpperCase(), softFill(kit));
}
function softFill(kit) {
  if (luminance(kit.palette.ice) >= SOFT_FILL_LUMINANCE_MIN) return kit.palette.ice;
  const p = kit.palette.primary;
  const mix = (i) => Math.round(parseInt(p.slice(i, i + 2), 16) * 0.1 + 255 * 0.9);
  return [0, 2, 4].map((i) => mix(i).toString(16).padStart(2, "0")).join("").toUpperCase();
}
var SOFT_FILL_LUMINANCE_MIN = 0.7;
function docxStyles(kit) {
  const primary = brandText(kit, "primary");
  const deep = brandText(kit, "deep");
  const ink = brandText(kit, "ink", softFill(kit));
  const accent = accentOf(kit);
  const heading2 = docFont(kit.fonts.heading);
  const body2 = docFont(kit.fonts.docBody);
  return {
    default: {
      document: { run: { font: body2, size: 22, color: ink, language: { value: "en-AU" } } }
    },
    paragraphStyles: [
      {
        id: "DocTitle",
        name: "Doc Title",
        basedOn: "Normal",
        next: "DocBody",
        quickFormat: true,
        run: { font: heading2, size: 36, bold: true, color: primary },
        paragraph: { spacing: { before: 0, after: 120 } }
      },
      {
        id: "DocSubtitle",
        name: "Doc Subtitle",
        basedOn: "Normal",
        next: "DocBody",
        quickFormat: true,
        run: { font: heading2, size: 22, color: deep },
        paragraph: {
          spacing: { before: 0, after: 240 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: accent, space: 4 } }
        }
      },
      {
        id: "DocH1",
        name: "Doc Heading 1",
        basedOn: "Normal",
        next: "DocBody",
        quickFormat: true,
        run: { font: heading2, size: 28, bold: true, color: primary },
        paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, outlineLevel: 0 }
      },
      {
        id: "DocH2",
        name: "Doc Heading 2",
        basedOn: "Normal",
        next: "DocBody",
        quickFormat: true,
        run: { font: heading2, size: 24, bold: true, color: deep },
        paragraph: { spacing: { before: 240, after: 80 }, keepNext: true, outlineLevel: 1 }
      },
      {
        id: "DocH3",
        name: "Doc Heading 3",
        basedOn: "Normal",
        next: "DocBody",
        quickFormat: true,
        run: { font: heading2, size: 22, bold: true, color: deep },
        paragraph: { spacing: { before: 160, after: 60 }, keepNext: true, outlineLevel: 2 }
      },
      {
        id: "DocBody",
        name: "Doc Body",
        basedOn: "Normal",
        quickFormat: true,
        run: { font: body2, size: 22, color: ink },
        paragraph: { spacing: { after: 120, line: 276 } }
      },
      {
        id: "DocSmall",
        name: "Doc Small",
        basedOn: "DocBody",
        run: { size: 16, color: mutedInk(kit) },
        paragraph: { spacing: { after: 60 } }
      },
      {
        id: "DocTableHead",
        name: "Doc Table Head",
        basedOn: "DocBody",
        run: { size: 18, bold: true, color: "FFFFFF" },
        paragraph: { spacing: { before: 40, after: 40 } }
      },
      {
        id: "DocTableCell",
        name: "Doc Table Cell",
        basedOn: "DocBody",
        run: { size: 18 },
        paragraph: { spacing: { before: 40, after: 40 } }
      },
      {
        id: "DocFooter",
        name: "Doc Footer",
        basedOn: "DocBody",
        run: { size: 16, color: deep },
        paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } }
      }
    ]
  };
}

// src/docx/primitives.ts
import {
  AlignmentType as AlignmentType2,
  BorderStyle as BorderStyle2,
  Bookmark,
  Footer,
  ImageRun,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType
} from "docx";

// src/text.ts
var XML_ILLEGAL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
function cleanText(value) {
  if (value === null || value === void 0) return "";
  return String(value).replace(/\r\n?|\u000B/g, "\n").replace(XML_ILLEGAL, "");
}
function cleanLine(value) {
  return cleanText(value).replace(/\s*\n\s*/g, " ").trim();
}

// src/docx/primitives.ts
var HAIRLINE = "CCCCCC";
var ALERT_AMBER = "F59E0B";
var ALERT_INK = "1A1A1A";
var STATUS_TINT = { pass: "DCFCE7", fail: "FEE2E2", warn: "FEF3C7" };
var STATUS_COLOR = { pass: "15803D", fail: "DC2626", warn: "B45309" };
var hairline = { style: BorderStyle2.SINGLE, size: 4, color: HAIRLINE };
var borders = { top: hairline, bottom: hairline, left: hairline, right: hairline };
var noBorder = { style: BorderStyle2.NONE, size: 0, color: "FFFFFF" };
var noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
function textRuns(text, opts = {}) {
  return cleanText(text).replace(/\n+$/, "").split("\n").map((line, i) => new TextRun({ ...opts, text: line, ...i > 0 ? { break: 1 } : {} }));
}
function pageA4() {
  return {
    page: {
      size: { width: 11906, height: 16838 },
      margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 }
    }
  };
}
var KIT_LOGO_ALT_TEXT = { title: "kit-logo", description: "kit-logo", name: "kit-logo" };
function logoRun(asset, bytes, widthPx) {
  const heightPx = Math.round(widthPx / (asset.widthPx / asset.heightPx));
  const type = asset.mime === "image/svg+xml" ? "svg" : asset.mime === "image/jpeg" ? "jpg" : "png";
  if (type === "svg") {
    return new ImageRun({ type: "png", data: bytes, transformation: { width: widthPx, height: heightPx }, altText: KIT_LOGO_ALT_TEXT });
  }
  return new ImageRun({ type, data: bytes, transformation: { width: widthPx, height: heightPx }, altText: KIT_LOGO_ALT_TEXT });
}
function imageType(mime) {
  return mime === "image/jpeg" ? "jpg" : mime.slice("image/".length);
}
function imageRun(opts) {
  const kind = opts.kind ?? (opts.alt ? "picture" : void 0);
  const description = cleanLine(opts.alt) || (kind ?? "");
  return new ImageRun({
    type: imageType(opts.mime),
    data: opts.bytes,
    transformation: { width: opts.widthPx, height: opts.heightPx },
    altText: kind ? { name: `kit-${kind}`, title: kind, description } : void 0
  });
}
var A4_CONTENT_WIDTH_TWIPS = 11906 - 2 * 1134;
var A4_CONTENT_WIDTH_PX = A4_CONTENT_WIDTH_TWIPS / 15;
function fixedColumns(shares) {
  const total = shares.reduce((sum, w) => sum + w, 0) || 100;
  return {
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    columnWidths: shares.map((w) => Math.round(A4_CONTENT_WIDTH_TWIPS * w / total))
  };
}
var MASTHEAD_LOGO_COLUMN_PX = A4_CONTENT_WIDTH_PX * 0.32 * 0.9;
function masthead(kit, opts) {
  const left = [new Paragraph({ style: "DocTitle", children: textRuns(opts.title) })];
  if (opts.subtitle) left.push(new Paragraph({ style: "DocSubtitle", children: textRuns(opts.subtitle) }));
  const right = [];
  if (opts.logoBytes && kit.logos.light) {
    const widthPx = Math.min(opts.logoWidthPx ?? 180, MASTHEAD_LOGO_COLUMN_PX);
    right.push(
      new Paragraph({
        alignment: AlignmentType2.RIGHT,
        children: [logoRun(kit.logos.light, opts.logoBytes, widthPx)]
      })
    );
  }
  return new Table({
    ...fixedColumns([68, 32]),
    borders: noBorders,
    rows: [
      new TableRow({
        children: [
          new TableCell({ width: { size: 68, type: WidthType.PERCENTAGE }, borders: noBorders, verticalAlign: VerticalAlign.CENTER, children: left }),
          new TableCell({ width: { size: 32, type: WidthType.PERCENTAGE }, borders: noBorders, verticalAlign: VerticalAlign.CENTER, children: right.length ? right : [new Paragraph("")] })
        ]
      })
    ]
  });
}
function footerText(kit) {
  const parts = [kit.tenant.legalName];
  if (kit.legal.abn) parts.push(`ABN ${kit.legal.abn}`);
  if (kit.legal.address) parts.push(kit.legal.address);
  if (kit.legal.phone) parts.push(kit.legal.phone);
  if (kit.legal.web) parts.push(kit.legal.web);
  return parts.map(cleanLine).join("  |  ");
}
function footer(kit, opts = {}) {
  const children = [new TextRun(footerText(kit))];
  if (opts.pageNumbers) {
    children.push(new TextRun("  |  Page "), new TextRun({ children: [PageNumber.CURRENT] }), new TextRun(" of "), new TextRun({ children: [PageNumber.TOTAL_PAGES] }));
  }
  return new Footer({
    children: [
      new Paragraph({
        style: "DocFooter",
        border: { top: { style: BorderStyle2.SINGLE, size: 6, color: kit.palette.primary, space: 4 } },
        children
      })
    ]
  });
}
function heading(style, text, opts = {}) {
  const runs = textRuns(text);
  return new Paragraph({
    style,
    pageBreakBefore: opts.pageBreakBefore,
    children: opts.bookmark ? [new Bookmark({ id: opts.bookmark, children: runs })] : runs
  });
}
function h1(text, opts) {
  return heading("DocH1", text, opts);
}
function h2(text, opts) {
  return heading("DocH2", text, opts);
}
function h3(text, opts) {
  return heading("DocH3", text, opts);
}
function body(text) {
  return new Paragraph({ style: "DocBody", children: textRuns(text) });
}
function small(text) {
  return new Paragraph({ style: "DocSmall", children: textRuns(text) });
}
function spacer() {
  return new Paragraph({ style: "DocBody", children: [new TextRun("")] });
}
var HEADER_FILL_LUMINANCE_MIN = 0.05;
var HEADER_FILL_LUMINANCE_MAX = 0.75;
function tableHeadFill(kit) {
  const l = luminance(kit.palette.primary);
  const base = l < HEADER_FILL_LUMINANCE_MIN || l > HEADER_FILL_LUMINANCE_MAX ? kit.palette.deep : kit.palette.primary;
  return readableFill(base, kit.palette.ink);
}
function readableFill(fill, ink) {
  if (contrastRatio(textOn(fill, ink), fill) >= 4.5) return fill;
  const [r, g, b] = hexToRgb(fill);
  for (let step = 1; step <= 40; step++) {
    const k = 1 - step * 0.03;
    const c = [r, g, b].map((v) => Math.round(v * k).toString(16).padStart(2, "0")).join("").toUpperCase();
    if (contrastRatio("FFFFFF", c) >= 4.5) return c;
  }
  return fill;
}
function headCell(kit, text, widthPct) {
  const fill = tableHeadFill(kit);
  return new TableCell({
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : void 0,
    borders,
    shading: { type: ShadingType.CLEAR, fill, color: "auto" },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ style: "DocTableHead", keepNext: true, children: textRuns(text, { color: textOn(fill, kit.palette.ink) }) })]
  });
}
function bodyCell(kit, value, zebra, widthPct, keepNext = false) {
  const cell = value ?? "";
  const text = typeof cell === "object" ? cell.text : cell;
  const status = typeof cell !== "object" ? void 0 : cell.status;
  const bold = status !== void 0 || typeof cell === "object" && cell.bold === true;
  const fill = status ? STATUS_TINT[status] : zebra ? softFill(kit) : void 0;
  const progress = typeof cell !== "object" ? void 0 : cell.progress;
  const runs = progress ? [...progressBarRuns(kit, progress), ...textRuns(`  ${cleanText(text)}`, { bold: bold || void 0 })] : textRuns(text, bold ? { bold: true } : {});
  return new TableCell({
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : void 0,
    borders,
    shading: fill ? { type: ShadingType.CLEAR, fill, color: "auto" } : void 0,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ style: "DocTableCell", keepNext, children: runs })]
  });
}
var PROGRESS_SEGMENTS = 20;
function progressBarRuns(kit, p) {
  const ratio = p.total > 0 ? Math.min(Math.max(p.done / p.total, 0), 1) : 0;
  const filled = Math.round(ratio * PROGRESS_SEGMENTS);
  const seg = (n, fill) => new TextRun({ text: "\xA0".repeat(n), shading: { type: ShadingType.CLEAR, fill, color: "auto" } });
  const runs = [];
  if (filled > 0) runs.push(seg(filled, tableHeadFill(kit)));
  if (filled < PROGRESS_SEGMENTS) runs.push(seg(PROGRESS_SEGMENTS - filled, HAIRLINE));
  return runs;
}
function keepWithNext(ri, n) {
  return ri < 2 && ri < n - 1 || n >= 3 && ri === n - 2;
}
function dataTable(kit, opts) {
  const n = opts.head.length;
  const widths = opts.widths ?? opts.head.map(() => Math.floor(100 / n));
  const zebra = opts.zebra ?? true;
  return new Table({
    ...fixedColumns(widths),
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: opts.head.map((h, i) => headCell(kit, h, widths[i])) }),
      // Header + first two body rows stay with the row after them (a table starting at the foot of a
      // page moves whole instead of stranding its header and one row); the second-to-last row too, so
      // the last row is never alone on the next page.
      ...opts.rows.map(
        (r, ri) => new TableRow({ cantSplit: true, children: r.map((c, ci) => bodyCell(kit, c, zebra && ri % 2 === 1, widths[ci], keepWithNext(ri, opts.rows.length))) })
      )
    ]
  });
}
function alertCell(text) {
  return new TableCell({
    borders,
    shading: { type: ShadingType.CLEAR, fill: ALERT_AMBER, color: "auto" },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ style: "DocTableCell", children: textRuns(text, { bold: true, color: ALERT_INK }) })]
  });
}
function alertTable(opts) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: opts.lines.map((text) => new TableRow({ cantSplit: true, children: [alertCell(text)] }))
  });
}
function kvTable(kit, pairs, labelWidthPct = 30) {
  return new Table({
    ...fixedColumns([labelWidthPct, 100 - labelWidthPct]),
    rows: pairs.map(
      ([k, v]) => new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: labelWidthPct, type: WidthType.PERCENTAGE },
            borders,
            shading: { type: ShadingType.CLEAR, fill: softFill(kit), color: "auto" },
            children: [new Paragraph({ style: "DocTableCell", children: textRuns(k, { bold: true }) })]
          }),
          new TableCell({
            width: { size: 100 - labelWidthPct, type: WidthType.PERCENTAGE },
            borders,
            children: [new Paragraph({ style: "DocTableCell", children: textRuns(v) })]
          })
        ]
      })
    )
  });
}
function signatureCell(kit, opts) {
  const nameP = new Paragraph({ style: "DocTableCell", children: textRuns(opts.name, { bold: true }) });
  const sigP = opts.sig ? new Paragraph({
    children: [
      imageRun({
        bytes: opts.sig.bytes,
        mime: opts.sig.mime,
        widthPx: opts.sigWidthPx ?? 144,
        heightPx: opts.sigHeightPx ?? 48,
        kind: "signature",
        alt: `Signature: ${cleanLine(opts.name)}`
      })
    ]
  }) : new Paragraph({ style: "DocTableCell", children: [new TextRun("")] });
  return new TableCell({
    width: opts.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : void 0,
    borders,
    shading: { type: ShadingType.CLEAR, fill: softFill(kit), color: "auto" },
    verticalAlign: VerticalAlign.CENTER,
    children: [nameP, sigP]
  });
}
function blankIceCell(kit, widthPct) {
  return new TableCell({
    width: { size: widthPct, type: WidthType.PERCENTAGE },
    borders,
    shading: { type: ShadingType.CLEAR, fill: softFill(kit), color: "auto" },
    children: [new Paragraph("")]
  });
}
function signatureGrid(kit, opts) {
  const cols = opts.columns ?? 2;
  const widthPct = Math.floor(100 / cols);
  const rows = [];
  for (let i = 0; i < opts.attendees.length; i += cols) {
    const rowAttendees = opts.attendees.slice(i, i + cols);
    const cells = [];
    for (let c = 0; c < cols; c++) {
      const a = rowAttendees[c];
      cells.push(
        a ? signatureCell(kit, { name: a.name, sig: a.sig, sigWidthPx: opts.sigWidthPx, sigHeightPx: opts.sigHeightPx, widthPct }) : blankIceCell(kit, widthPct)
      );
    }
    rows.push(new TableRow({ cantSplit: true, children: cells }));
  }
  return new Table({ ...fixedColumns(Array(cols).fill(1)), rows });
}
function photoCell(photo, widthPx, heightPx, widthPct) {
  if (!photo) {
    return new TableCell({ width: { size: widthPct, type: WidthType.PERCENTAGE }, borders: noBorders, children: [new Paragraph("")] });
  }
  const children = [
    new Paragraph({ alignment: AlignmentType2.CENTER, children: [imageRun({ bytes: photo.bytes, mime: photo.mime, widthPx, heightPx, kind: "photo", alt: photo.caption })] })
  ];
  if (photo.caption) children.push(new Paragraph({ style: "DocSmall", alignment: AlignmentType2.CENTER, children: textRuns(photo.caption) }));
  return new TableCell({ width: { size: widthPct, type: WidthType.PERCENTAGE }, borders: noBorders, children });
}
function photoGrid(kit, opts) {
  const cols = opts.columns ?? 2;
  const widthPct = Math.floor(100 / cols);
  const askedPx = opts.photoWidthPx ?? 288;
  const widthPx = Math.min(askedPx, Math.floor(A4_CONTENT_WIDTH_PX / cols * 0.9));
  const heightPx = Math.round((opts.photoHeightPx ?? 216) * (widthPx / askedPx));
  const rows = [];
  for (let i = 0; i < opts.photos.length; i += cols) {
    const rowPhotos = opts.photos.slice(i, i + cols);
    const cells = [];
    for (let c = 0; c < cols; c++) cells.push(photoCell(rowPhotos[c], widthPx, heightPx, widthPct));
    rows.push(new TableRow({ cantSplit: true, children: cells }));
  }
  return new Table({ ...fixedColumns(Array(cols).fill(1)), borders: noBorders, rows });
}

// src/docx/layout.ts
import {
  AlignmentType as AlignmentType3,
  BorderStyle as BorderStyle3,
  Header,
  InternalHyperlink,
  Paragraph as Paragraph2,
  ShadingType as ShadingType2,
  Table as Table2,
  TableCell as TableCell2,
  TableRow as TableRow2,
  TabStopType,
  TextRun as TextRun2,
  VerticalAlign as VerticalAlign2,
  WidthType as WidthType2
} from "docx";
var hairline2 = { style: BorderStyle3.SINGLE, size: 4, color: HAIRLINE };
var borders2 = { top: hairline2, bottom: hairline2, left: hairline2, right: hairline2 };
function kpiRow(kit, tiles) {
  const widthPct = Math.floor(100 / Math.max(tiles.length, 1));
  const muted = mutedInk(kit);
  return new Table2({
    ...fixedColumns(tiles.map(() => 1)),
    rows: [
      new TableRow2({
        cantSplit: true,
        children: tiles.map(
          (t) => new TableCell2({
            width: { size: widthPct, type: WidthType2.PERCENTAGE },
            borders: borders2,
            shading: { type: ShadingType2.CLEAR, fill: softFill(kit), color: "auto" },
            verticalAlign: VerticalAlign2.CENTER,
            children: [
              new Paragraph2({
                alignment: AlignmentType3.CENTER,
                spacing: { before: 120 },
                children: textRuns(t.value, { bold: true, size: 44, color: t.status ? STATUS_COLOR[t.status] : brandText(kit, "primary", softFill(kit)) })
              }),
              new Paragraph2({
                alignment: AlignmentType3.CENTER,
                children: textRuns(cleanText(t.label).toUpperCase(), { bold: true, size: 16, color: muted })
              }),
              new Paragraph2({
                alignment: AlignmentType3.CENTER,
                spacing: { after: 120 },
                children: textRuns(t.sub, { size: 16, color: muted })
              })
            ]
          })
        )
      })
    ]
  });
}
function toc(kit, entries, title = "Contents") {
  return [
    h1(title),
    ...entries.map(
      (e) => new Paragraph2({
        style: "DocBody",
        indent: e.indent ? { left: 360 } : void 0,
        children: [
          new InternalHyperlink({
            anchor: e.anchor,
            children: textRuns(e.label, { color: brandText(kit, "primary"), underline: {} })
          })
        ]
      })
    )
  ];
}
function pageHeader(kit, opts) {
  const children = [new TextRun2(cleanLine(opts.left))];
  if (opts.right) children.push(new TextRun2({ text: "	" + cleanLine(opts.right) }));
  return new Header({
    children: [
      new Paragraph2({
        style: "DocFooter",
        tabStops: [{ type: TabStopType.RIGHT, position: 9638 }],
        border: { bottom: { style: BorderStyle3.SINGLE, size: 4, color: kit.palette.primary, space: 4 } },
        children
      })
    ]
  });
}

// src/docx/pack.ts
import JSZip from "jszip";
import { Document, Packer } from "docx";
function createDocument(kit, opts) {
  const kitFooter = footer(kit, { pageNumbers: opts.pageNumbers });
  const kitHeader = opts.header ? pageHeader(kit, opts.header) : void 0;
  const creator = cleanLine(opts.creator ?? kit.tenant.displayName);
  return new Document({
    creator,
    lastModifiedBy: creator,
    // otherwise the library writes "Un-named"
    title: opts.title === void 0 ? void 0 : cleanLine(opts.title),
    description: opts.description === void 0 ? void 0 : cleanLine(opts.description),
    styles: docxStyles(kit),
    sections: opts.sections.map((s) => ({
      ...s,
      properties: s.properties ?? pageA4(),
      footers: s.footers ?? { default: kitFooter },
      headers: s.headers ?? (kitHeader ? { default: kitHeader } : void 0)
    }))
  });
}
var DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
var PICTURE_ID = /(<wp:docPr\b[^>]*?\bid=")[^"]*(")/g;
var BOOKMARK_ID = /(<w:bookmark(Start|End)\b[^>]*?\bw:id=")([^"]*)(")/g;
async function withUniqueIds(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  let pictures = 0;
  let bookmarks = 0;
  for (const name of Object.keys(zip.files).filter((p) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(p))) {
    const xml = await zip.file(name).async("string");
    if (!xml.includes("<wp:docPr") && !xml.includes("<w:bookmarkStart")) continue;
    const openMarks = /* @__PURE__ */ new Map();
    const fixed = xml.replace(PICTURE_ID, (_, before, after) => `${before}${++pictures}${after}`).replace(BOOKMARK_ID, (all, before, kind, id, after) => {
      const waiting = openMarks.get(id) ?? [];
      openMarks.set(id, waiting);
      if (kind === "Start") waiting.push(++bookmarks);
      const n = kind === "Start" ? bookmarks : waiting.pop();
      return n === void 0 ? all : `${before}${n}${after}`;
    });
    zip.file(name, fixed);
  }
  return pictures > 1 || bookmarks > 1 ? zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }) : void 0;
}
async function toBlob(doc) {
  const blob = await Packer.toBlob(doc);
  const fixed = await withUniqueIds(new Uint8Array(await blob.arrayBuffer()));
  return fixed ? new Blob([fixed], { type: DOCX_MIME }) : blob;
}
async function toUint8Array(doc) {
  const bytes = new Uint8Array(await Packer.toBuffer(doc));
  return await withUniqueIds(bytes) ?? bytes;
}
async function toBuffer(doc) {
  return Buffer.from(await toUint8Array(doc));
}

// src/xlsx/index.ts
var xlsx_exports = {};
__export(xlsx_exports, {
  TABLE_HEADER_ROW: () => TABLE_HEADER_ROW,
  applyBodyRows: () => applyBodyRows,
  applyHeaderRow: () => applyHeaderRow,
  tableSheet: () => tableSheet,
  xlsxTheme: () => xlsxTheme
});

// src/xlsx/theme.ts
var argb = (hex2) => `FF${hex2}`;
function xlsxTheme(kit) {
  const { primary, deep, ice, ink } = kit.palette;
  const headFill = readableFill(luminance(primary) > HEADER_FILL_LUMINANCE_MAX ? deep : primary, ink);
  const thin = { style: "thin", color: { argb: argb("CCCCCC") } };
  return {
    headerFill: { type: "pattern", pattern: "solid", fgColor: { argb: argb(headFill) } },
    headerFont: { name: kit.fonts.docBody, bold: true, color: { argb: argb(textOn(headFill, ink)) }, size: 10 },
    zebraFill: { type: "pattern", pattern: "solid", fgColor: { argb: argb(ice) } },
    bodyFont: { name: kit.fonts.docBody, color: { argb: argb(readableText(ink, ice)) }, size: 10 },
    titleFont: { name: kit.fonts.heading, bold: true, color: { argb: argb(brandText(kit, "primary")) }, size: 16 },
    border: { top: thin, bottom: thin, left: thin, right: thin }
  };
}
function applyHeaderRow(row, theme) {
  row.eachCell((cell) => {
    cell.fill = theme.headerFill;
    cell.font = theme.headerFont;
    cell.border = theme.border;
    cell.alignment = { vertical: "middle" };
  });
}
function applyBodyRows(ws, theme, from, to, columns) {
  for (let r = from; r <= to; r++) {
    const row = ws.getRow(r);
    const zebra = (r - from) % 2 === 1;
    for (let c = 1; c <= columns; c++) {
      const cell = row.getCell(c);
      cell.font = theme.bodyFont;
      cell.border = theme.border;
      if (zebra) cell.fill = theme.zebraFill;
    }
  }
}

// src/xlsx/sheet.ts
var TABLE_HEADER_ROW = 5;
var LOGO_BOX = { width: 170, height: 38 };
function fitLogo(asset) {
  const scale = Math.min(LOGO_BOX.width / asset.widthPx, LOGO_BOX.height / asset.heightPx, 1);
  return { width: Math.round(asset.widthPx * scale), height: Math.round(asset.heightPx * scale) };
}
function tableSheet(wb, kit, opts) {
  const theme = xlsxTheme(kit);
  const company = cleanLine(kit.tenant.displayName);
  const title = cleanLine(opts.title);
  const last = opts.columns.length;
  const name = cleanLine(opts.name).replace(/[\\/?*[\]:]/g, " ").slice(0, 31).replace(/^'+|'+$/g, "").trim();
  const ws = wb.addWorksheet(name || "Sheet", {
    views: [{ state: "frozen", ySplit: TABLE_HEADER_ROW }],
    pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: `${TABLE_HEADER_ROW}:${TABLE_HEADER_ROW}` },
    // In a footer & starts a code, so a real one is written twice.
    headerFooter: { oddFooter: `&L${company.replace(/&/g, "&&")}&RPage &P of &N` }
  });
  wb.creator || (wb.creator = company);
  wb.lastModifiedBy || (wb.lastModifiedBy = company);
  wb.title || (wb.title = title);
  const line = (row, value, font, height) => {
    const cell = ws.getCell(row, 1);
    cell.value = value;
    cell.font = font;
    cell.alignment = { vertical: "middle" };
    ws.getRow(row).height = height;
  };
  const asset = kit.logos.light;
  if (opts.logoBytes && asset) {
    const buffer = opts.logoBytes;
    const extension = new Uint8Array(opts.logoBytes)[0] === 255 ? "jpeg" : "png";
    const id = wb.addImage({ buffer, extension });
    ws.addImage(id, { tl: { col: 0.05, row: 0.1 }, ext: fitLogo(asset) });
    ws.getRow(1).height = 36;
  } else {
    line(1, company, { ...theme.titleFont, size: 12 }, 20);
  }
  line(2, title, theme.titleFont, 24);
  line(3, cleanLine(opts.detail), { ...theme.bodyFont, size: 9, color: { argb: `FF${mutedInk(kit)}` } }, 16);
  ws.getRow(4).height = 8;
  opts.columns.forEach((c, i) => {
    ws.getColumn(i + 1).width = c.width;
    ws.getCell(TABLE_HEADER_ROW, i + 1).value = cleanLine(c.header);
  });
  applyHeaderRow(ws.getRow(TABLE_HEADER_ROW), theme);
  opts.rows.forEach((row, r) => {
    row.slice(0, last).forEach((value, i) => {
      ws.getCell(TABLE_HEADER_ROW + 1 + r, i + 1).value = typeof value === "string" ? cleanText(value) : value;
    });
  });
  const end = TABLE_HEADER_ROW + opts.rows.length;
  applyBodyRows(ws, theme, TABLE_HEADER_ROW + 1, end, last);
  for (let r = TABLE_HEADER_ROW; r <= end; r++) {
    opts.columns.forEach((c, i) => {
      const cell = ws.getCell(r, i + 1);
      const horizontal = c.align ?? "left";
      cell.alignment = { vertical: "middle", wrapText: true, horizontal, indent: horizontal === "center" ? 0 : 1 };
      if (c.numFmt && r > TABLE_HEADER_ROW) cell.numFmt = c.numFmt;
    });
  }
  ws.autoFilter = { from: { row: TABLE_HEADER_ROW, column: 1 }, to: { row: end, column: last } };
  return ws;
}

// src/template/fillDocx.ts
var fillDocx_exports = {};
__export(fillDocx_exports, {
  escapeXml: () => escapeXml,
  fillDocx: () => fillDocx,
  fillDocxWithLoops: () => fillDocxWithLoops,
  listSdtTags: () => listSdtTags,
  replaceLoopByTag: () => replaceLoopByTag,
  replaceSdtByTag: () => replaceSdtByTag
});
import JSZip2 from "jszip";
function escapeXml(s) {
  return cleanText(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
}
function runXml(text, rPr) {
  const lines = cleanText(text).split("\n");
  const inner = lines.map((l) => `<w:t xml:space="preserve">${escapeXml(l)}</w:t>`).join("<w:br/>");
  return `<w:r>${rPr}${inner}</w:r>`;
}
function replaceSdtByTag(xml, tag, text) {
  let count = 0;
  const re = /<w:sdt>([\s\S]*?)<\/w:sdt>/g;
  const out = xml.replace(re, (whole, inner) => {
    const tagMatch = inner.match(/<w:tag\s+w:val="([^"]*)"/);
    if (!tagMatch || tagMatch[1] !== tag) return whole;
    const contentMatch = inner.match(/<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/);
    if (!contentMatch) return whole;
    const content = contentMatch[1];
    const rPr = (content.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) ?? [""])[0];
    const pPr = (content.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) ?? [""])[0];
    const isBlock = /<w:p[\s>]/.test(content);
    const replacement = isBlock ? `<w:p>${pPr}${runXml(text, rPr)}</w:p>` : runXml(text, rPr);
    count++;
    return whole.replace(contentMatch[0], () => `<w:sdtContent>${replacement}</w:sdtContent>`);
  });
  return { xml: out, count };
}
function listSdtTags(xml) {
  const tags = [];
  const re = /<w:tag\s+w:val="([^"]*)"/g;
  let m;
  while (m = re.exec(xml)) tags.push(m[1]);
  return tags;
}
async function fillDocx(template, bindings) {
  const zip = await JSZip2.loadAsync(template);
  const parts = Object.keys(zip.files).filter((p) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(p));
  const filled = /* @__PURE__ */ new Set();
  for (const part of parts) {
    let xml = await zip.file(part).async("string");
    for (const [tag, value] of Object.entries(bindings)) {
      const r = replaceSdtByTag(xml, tag, value ?? "");
      if (r.count > 0) filled.add(tag);
      xml = r.xml;
    }
    zip.file(part, xml);
  }
  const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  const unmatched = Object.keys(bindings).filter((t) => !filled.has(t));
  return { bytes, filled: [...filled], unmatched };
}
function findNamedSdtSpan(xml, tag) {
  const tagNeedle = `<w:tag w:val="${tag}"`;
  let searchFrom = 0;
  while (true) {
    const tagIdx = xml.indexOf(tagNeedle, searchFrom);
    if (tagIdx === -1) return null;
    const start = xml.lastIndexOf("<w:sdt>", tagIdx);
    if (start === -1) {
      searchFrom = tagIdx + tagNeedle.length;
      continue;
    }
    const boundaryRe = /<w:sdt>|<\/w:sdt>/g;
    boundaryRe.lastIndex = start;
    let depth = 0;
    let end = -1;
    let m;
    while (m = boundaryRe.exec(xml)) {
      if (m[0] === "<w:sdt>") depth++;
      else {
        depth--;
        if (depth === 0) {
          end = m.index + m[0].length;
          break;
        }
      }
    }
    if (end === -1) return null;
    const contentOpen = xml.indexOf("<w:sdtContent>", start);
    const contentCloseTag = "</w:sdtContent>";
    const sdtCloseStart = end - "</w:sdt>".length;
    const contentClose = xml.lastIndexOf(contentCloseTag, sdtCloseStart);
    if (contentOpen === -1 || contentClose === -1 || contentOpen >= contentClose) return null;
    return { start, end, contentStart: contentOpen + "<w:sdtContent>".length, contentEnd: contentClose };
  }
}
function replaceLoopByTag(xml, tag, items) {
  const span = findNamedSdtSpan(xml, tag);
  if (!span) return { xml, count: 0 };
  const content = xml.slice(span.contentStart, span.contentEnd);
  const rowMatch = content.match(/<w:tr[\s>][\s\S]*<\/w:tr>/);
  const templateBlock = rowMatch ? rowMatch[0] : content;
  const rows = items.map((item) => {
    let rowXml = templateBlock;
    for (const [itemTag, value] of Object.entries(item)) {
      rowXml = replaceSdtByTag(rowXml, itemTag, value ?? "").xml;
    }
    return rowXml;
  }).join("");
  const out = xml.slice(0, span.start) + rows + xml.slice(span.end);
  return { xml: out, count: 1 };
}
async function fillDocxWithLoops(template, bindings, loops) {
  const zip = await JSZip2.loadAsync(template);
  const parts = Object.keys(zip.files).filter((p) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(p));
  const loopsFilled = /* @__PURE__ */ new Set();
  for (const part of parts) {
    let xml = await zip.file(part).async("string");
    for (const [loopTag, items] of Object.entries(loops)) {
      const r = replaceLoopByTag(xml, loopTag, items);
      if (r.count > 0) loopsFilled.add(loopTag);
      xml = r.xml;
    }
    zip.file(part, xml);
  }
  const rebuilt = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  const base = await fillDocx(rebuilt, bindings);
  const loopsUnmatched = Object.keys(loops).filter((t) => !loopsFilled.has(t));
  return { ...base, loopsFilled: [...loopsFilled], loopsUnmatched };
}

// src/preflight/check.ts
var check_exports = {};
__export(check_exports, {
  allowedHex: () => allowedHex,
  extractFacts: () => extractFacts,
  preflight: () => preflight,
  preflightDocx: () => preflightDocx
});
import JSZip3 from "jszip";

// src/preflight/contrast.ts
var attr = (tag, name) => new RegExp(`\\bw:${name}="([^"]*)"`).exec(tag)?.[1];
var hex = (v) => v && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : void 0;
var isOn = (tag) => !/^(0|false|off)$/.test(attr(tag, "val") ?? "1");
function readProp(p, name, tag) {
  if (name === "w:color") p.colour = hex(attr(tag, "val")) ?? "AUTO";
  else if (name === "w:shd") p.fill = hex(attr(tag, "fill"));
  else if (name === "w:sz") p.size = Number(attr(tag, "val"));
  else if (name === "w:b") p.bold = isOn(tag);
}
function readProps(xml) {
  const p = {};
  for (const m of xml.matchAll(/<(w:(?:color|shd|sz|b))\b[^>]*>/g)) readProp(p, m[1], m[0]);
  return p;
}
function merge(base, over) {
  return { colour: over.colour ?? base.colour, fill: over.fill ?? base.fill, size: over.size ?? base.size, bold: over.bold ?? base.bold };
}
function styleReader(stylesXml) {
  const defaults = readProps(stylesXml.match(/<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/)?.[0] ?? "");
  const styles = /* @__PURE__ */ new Map();
  let normal;
  for (const m of stylesXml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const id = attr(m[1], "styleId");
    if (!id) continue;
    if (attr(m[1], "type") === "paragraph" && /^(1|true|on)$/.test(attr(m[1], "default") ?? "")) normal = id;
    styles.set(id, { basedOn: /<w:basedOn\b[^>]*\bw:val="([^"]*)"/.exec(m[2])?.[1], props: readProps(m[2]) });
  }
  const resolve = (id, depth = 0) => {
    const s = id === void 0 ? void 0 : styles.get(id);
    return s && depth < 12 ? merge(resolve(s.basedOn, depth + 1), s.props) : {};
  };
  return { paragraph: (id) => merge(defaults, resolve(id ?? normal)), character: (id) => resolve(id) };
}
function hardToRead(xml, styles) {
  const found = /* @__PURE__ */ new Map();
  const cells = [];
  const paras = [];
  const runs = [];
  const open = [];
  for (const m of xml.matchAll(/<(\/?)([\w:]+)([^>]*?)(\/?)>([^<]*)/g)) {
    const [tag, close, name, , selfClosing, text] = m;
    if (close) {
      open.pop();
      if (name === "w:tc") cells.pop();
      else if (name === "w:p") paras.pop();
      else if (name === "w:r") runs.pop();
      continue;
    }
    const parent = open[open.length - 1];
    const grandparent = open[open.length - 2];
    if (!selfClosing) {
      open.push(name);
      if (name === "w:tc") cells.push(void 0);
      else if (name === "w:p") paras.push(styles.paragraph());
      else if (name === "w:r") runs.push({});
    }
    const para = paras[paras.length - 1];
    const run = runs[runs.length - 1];
    if (parent === "w:tcPr" && name === "w:shd") cells[cells.length - 1] = hex(attr(tag, "fill"));
    else if (parent === "w:pPr" && para) {
      if (name === "w:pStyle") Object.assign(para, styles.paragraph(attr(tag, "val")));
      else if (name === "w:shd") para.fill = hex(attr(tag, "fill"));
    } else if (parent === "w:rPr" && run && grandparent === "w:r") {
      if (name === "w:rStyle") Object.assign(run, styles.character(attr(tag, "val")));
      else readProp(run, name, tag);
    } else if (name === "w:t" && text.trim() && para) {
      const p = merge(para, run ?? {});
      if (!p.colour || p.colour === "AUTO") continue;
      const fill = p.fill ?? [...cells].reverse().find((c) => c !== void 0) ?? "FFFFFF";
      const ratio = contrastRatio(p.colour, fill);
      const size = p.size ?? 20;
      const large = size >= 36 || p.bold === true && size >= 28;
      const key = `${p.colour}/${fill}`;
      if (ratio < (large ? 3 : 4.5) && !found.has(key)) found.set(key, { text: text.trim().slice(0, 40), colour: p.colour, fill, ratio });
    }
  }
  return [...found.values()];
}

// src/preflight/check.ts
function allowedHex(kit) {
  const s = /* @__PURE__ */ new Set([
    kit.palette.primary,
    kit.palette.deep,
    kit.palette.ice,
    softFill(kit),
    tableHeadFill(kit),
    kit.palette.ink,
    "FFFFFF",
    HAIRLINE,
    ALERT_AMBER,
    ALERT_INK,
    ...Object.values(STATUS_TINT),
    ...Object.values(STATUS_COLOR),
    mutedInk(kit),
    "AUTO"
  ]);
  if (kit.palette.accent) s.add(kit.palette.accent);
  for (const role of ["primary", "deep", "accent", "ink"]) {
    s.add(brandText(kit, role)).add(brandText(kit, role, softFill(kit)));
  }
  s.add(readableText(kit.palette.ink, kit.palette.ice));
  return s;
}
var oneLine = (s) => cleanLine(s).replace(/\s+/g, " ");
var COMPANY = /(?:[A-Z0-9][\w&'’.()-]*\s+(?:(?:and|of|the|&)\s+)?){1,6}(?:Pty\.?\s+(?:Ltd|Limited)|Ltd|Limited|Inc|LLC|GmbH|Corporation)\b/g;
function unexpectedInFooter(kit, footerText2, expected) {
  let text = oneLine(footerText2);
  const known = [kit.tenant.legalName, kit.tenant.displayName, ...expected].map(oneLine).filter(Boolean);
  for (const name of known.sort((a, b) => b.length - a.length)) text = text.split(name).join(" | ");
  const found = [...text.matchAll(COMPANY)].map((m) => m[0].trim());
  const abn = kit.legal.abn?.replace(/\D/g, "");
  if (abn) {
    for (const m of text.matchAll(/\bABN:?\s*(\d(?:\s?\d){10})\b/gi)) if (m[1].replace(/\D/g, "") !== abn) found.push(m[0]);
  }
  return [...new Set(found)];
}
function sameBytes(a, b) {
  return a.length === b.length && a.every((v, i) => v === b[i]);
}
function toBytes(v) {
  return v instanceof Uint8Array ? v : new Uint8Array(v);
}
function preflight(kit, facts, opts = {}) {
  const checks = [];
  const kitLogoUrls = [kit.logos.light?.url, kit.logos.dark?.url, kit.logos.mark?.url].filter(Boolean);
  const badLogos = (facts.logoSources ?? []).filter((u) => !kitLogoUrls.includes(u));
  const expectedLogos = opts.logoBytes === void 0 ? void 0 : (Array.isArray(opts.logoBytes) ? opts.logoBytes : [opts.logoBytes]).map(toBytes);
  const wrongImages = expectedLogos ? (facts.logoImages ?? []).filter((img) => !expectedLogos.some((e) => sameBytes(e, img))) : [];
  const placed = Math.max(facts.logoPlacements?.length ?? 0, facts.logoImages?.length ?? 0);
  const unlabelled = facts.unlabelledPictures ?? 0;
  const logosCompared = placed === 0 || facts.logoSources !== void 0 || expectedLogos !== void 0 && facts.logoImages?.length === placed;
  const logoChecked = logosCompared && unlabelled === 0;
  const notChecked = unlabelled > 0 ? `not checked: ${unlabelled} unlabelled picture${unlabelled === 1 ? "" : "s"}` : "not checked";
  checks.push({
    id: "logo",
    pass: badLogos.length === 0 && wrongImages.length === 0,
    checked: logoChecked,
    detail: badLogos.length ? `logo not from kit: ${badLogos.join(", ")}` : wrongImages.length ? "embedded logo is not the expected image" : logoChecked ? void 0 : notChecked
  });
  const ratios = [kit.logos.light, kit.logos.dark, kit.logos.mark].flatMap((l) => l ? [l.widthPx / l.heightPx] : []);
  const badRatio = (facts.logoPlacements ?? []).filter((p) => ratios.length > 0 && !ratios.some((r) => Math.abs(p.width / p.height - r) / r <= 0.02));
  checks.push({ id: "ratio", pass: badRatio.length === 0, detail: badRatio.length ? `logo stretched: ${badRatio.map((p) => `${p.width}\xD7${p.height}`).join(", ")}` : void 0 });
  const allowed = allowedHex(kit);
  const foreign = [...new Set(facts.usedHex.map((h) => h.toUpperCase()))].filter((h) => !allowed.has(h));
  const headFill = tableHeadFill(kit);
  const headFg = textOn(headFill, kit.palette.ink);
  const headContrast = contrastRatio(headFg, headFill);
  const hard = facts.hardToRead ?? [];
  const hardDetail = hard.map((h) => `"${h.text}" is ${h.ratio.toFixed(1)}:1 (${h.colour} on ${h.fill})`).join(", ");
  const paletteDetail = foreign.length ? `colours outside kit: ${foreign.join(", ")}` : headContrast < 4.5 ? `${headFg === "FFFFFF" ? "white" : "ink"} on header fill is ${headContrast.toFixed(1)}:1` : hard.length ? `hard to read: ${hardDetail}` : void 0;
  checks.push({ id: "palette", pass: foreign.length === 0 && headContrast >= 4.5 && hard.length === 0, detail: paletteDetail });
  const kitFonts = /* @__PURE__ */ new Set([kit.fonts.heading, kit.fonts.body, kit.fonts.docBody, FALLBACK_FONT]);
  const badFonts = [...new Set(facts.usedFonts)].filter((f) => !kitFonts.has(f));
  checks.push({ id: "fonts", pass: badFonts.length === 0, detail: badFonts.length ? `fonts outside kit: ${badFonts.join(", ")}` : void 0 });
  checks.push({ id: "flat", pass: !facts.hasEffects, detail: facts.hasEffects ? "gradient/shadow/effect present" : void 0 });
  const carriesName = facts.hasFooter && (facts.footerText ?? "").includes(oneLine(kit.tenant.legalName));
  const others = unexpectedInFooter(kit, facts.footerText ?? "", opts.footerCompanies ?? []);
  const footerOk = carriesName && others.length === 0;
  checks.push({ id: "footer", pass: footerOk, detail: !facts.hasFooter ? "no footer" : !carriesName ? `footer does not carry "${kit.tenant.legalName}"` : others.length ? `footer also names ${others.join(", ")}` : void 0 });
  const ok = checks.every((c) => c.pass);
  const line = "Brand check: " + checks.map((c) => c.pass && c.checked === false ? `\u2013 ${c.id} (${c.detail ?? "not checked"})` : c.pass ? `\u2713 ${c.id}` : `\u2717 ${c.id} \u2192 ${c.detail ?? "failed"}`).join(" ");
  return { ok, checks, line };
}
var HEX_ATTR = /w:(?:color|fill|themeColor)="([0-9A-Fa-f]{6}|auto)"/g;
var TEXT_COLOUR = /<w:color\b[^>]*\bw:val="([0-9A-Fa-f]{6}|auto)"/g;
var FONT_ATTR = /w:(?:ascii|hAnsi|cs|eastAsia)="([^"]+)"/g;
var EFFECT_TAGS = /<w:(?:shadow|glow|reflection|effect|gradFill|outline|emboss|imprint)[\s/>]|<a:gradFill|<a:effectLst>\s*<a:/;
var DRAWING_BLOCK = /<w:drawing>[\s\S]*?<\/w:drawing>/g;
var KIT_LOGO_DOC_PR = /<wp:docPr[^>]*\bname="kit-logo"/;
var DOC_PR_NAME = /<wp:docPr[^>]*\bname="([^"]*)"/;
var DEFAULT_PICTURE_NAME = /^(?:(?:picture|image|graphic)\s*\d*)?$/i;
var EMBED = /<a:blip\b[^>]*\br:embed="([^"]+)"/;
var EXTENT = /<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/;
function kitStyles(xml) {
  const defaults = xml.match(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/)?.[0] ?? "";
  const own = xml.match(/<w:style\b[^>]*\bw:styleId="Doc[A-Z][^"]*"[\s\S]*?<\/w:style>/g) ?? [];
  return defaults + own.join("");
}
function decodeXml(s) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}
async function embeddedImage(zip, part, relId) {
  const rels = await zip.file(part.replace(/^word\//, "word/_rels/") + ".rels")?.async("string");
  const rel = rels?.match(/<Relationship\b[^>]*>/g)?.find((r) => r.includes(`Id="${relId}"`));
  const target = rel?.match(/\bTarget="([^"]+)"/)?.[1];
  return target ? zip.file(target.startsWith("/") ? target.slice(1) : `word/${target}`)?.async("uint8array") : void 0;
}
async function extractFacts(docx) {
  const zip = await JSZip3.loadAsync(docx);
  const parts = Object.keys(zip.files).filter((p) => /^word\/(document|styles|header\d*|footer\d*|numbering)\.xml$/.test(p));
  const usedHex = /* @__PURE__ */ new Set();
  const usedFonts = /* @__PURE__ */ new Set();
  let hasEffects = false;
  let hasFooter = false;
  let footerText2 = "";
  const logoPlacements = [];
  const logoImages = [];
  const unreadable = [];
  let unlabelledPictures = 0;
  const styles = styleReader(await zip.file("word/styles.xml")?.async("string") ?? "");
  for (const part of parts) {
    const xml = await zip.file(part).async("string");
    for (const m of xml.matchAll(HEX_ATTR)) usedHex.add(m[1].toUpperCase());
    for (const m of (part === "word/styles.xml" ? kitStyles(xml) : xml).matchAll(TEXT_COLOUR)) usedHex.add(m[1].toUpperCase());
    for (const m of xml.matchAll(FONT_ATTR)) usedFonts.add(m[1]);
    if (EFFECT_TAGS.test(xml)) hasEffects = true;
    for (const block of xml.matchAll(DRAWING_BLOCK)) {
      if (!KIT_LOGO_DOC_PR.test(block[0])) {
        if (EMBED.test(block[0]) && DEFAULT_PICTURE_NAME.test(DOC_PR_NAME.exec(block[0])?.[1].trim() ?? "")) unlabelledPictures++;
        continue;
      }
      const m = EXTENT.exec(block[0]);
      if (m) logoPlacements.push({ width: Number(m[1]), height: Number(m[2]) });
      const relId = EMBED.exec(block[0])?.[1];
      const image = relId ? await embeddedImage(zip, part, relId) : void 0;
      if (image) logoImages.push(image);
    }
    unlabelledPictures += xml.match(/<v:imagedata\b/g)?.length ?? 0;
    if (/^word\/(document|header\d*|footer\d*)\.xml$/.test(part)) unreadable.push(...hardToRead(xml, styles));
    if (/^word\/footer\d*\.xml$/.test(part)) {
      hasFooter = true;
      footerText2 += decodeXml(xml.replace(/<[^>]+>/g, " "));
    }
  }
  return { usedHex: [...usedHex], usedFonts: [...usedFonts], hasEffects, hasFooter, footerText: footerText2.replace(/\s+/g, " ").trim(), logoPlacements, logoImages, unlabelledPictures, hardToRead: unreadable };
}
async function preflightDocx(kit, docx, opts) {
  return preflight(kit, await extractFacts(docx), opts);
}

// src/index.ts
import { NEUTRAL_BRAND_KIT as NEUTRAL_BRAND_KIT2, BRAND_KIT_VERSION as BRAND_KIT_VERSION2, validateTenantBrandKit, toHex6 as toHex62, isHex6 } from "@eq-solutions/contracts";
export {
  BRAND_KIT_VERSION2 as BRAND_KIT_VERSION,
  NEUTRAL_BRAND_KIT2 as NEUTRAL_BRAND_KIT,
  brand_exports as brand,
  docx_exports as docx,
  isHex6,
  check_exports as preflight,
  fillDocx_exports as template,
  toHex62 as toHex6,
  validateTenantBrandKit,
  xlsx_exports as xlsx
};
//# sourceMappingURL=documents.esm.js.map
