import type { TenantBrandKit } from '@eq-solutions/contracts';
import { type HardToRead } from './contrast.js';
export type { HardToRead };
export type CheckId = 'logo' | 'ratio' | 'palette' | 'fonts' | 'flat' | 'footer';
export interface CheckResult {
    id: CheckId;
    pass: boolean;
    /** False when there was nothing to compare against. Such a check never fails the document, but must not read as a tick. */
    checked?: boolean;
    detail?: string;
}
export interface PreflightResult {
    ok: boolean;
    checks: CheckResult[];
    /** The one-line chat form: "Brand check: ✓ logo ✓ ratio ✗ palette → …" */
    line: string;
}
/** What a document declares about itself. Fill from the generator, or let preflightDocx extract it. */
export interface DocumentFacts {
    /** URLs or storage paths of every image placed as a logo. Empty when the kit has no logo. */
    logoSources?: string[];
    /** Bytes of every kit logo embedded in the file. */
    logoImages?: Uint8Array[];
    /** Placed logo sizes (px or EMU — only the ratio matters). */
    logoPlacements?: Array<{
        width: number;
        height: number;
    }>;
    /** Pictures in the file that nothing identifies: no kit tag, and no name beyond Word's own "Picture 1". Any of them could be a logo. */
    unlabelledPictures?: number;
    /** Text too close in colour to what is behind it. */
    hardToRead?: HardToRead[];
    /** Every colour hex used for text, fills, borders. Uppercase bare hex. */
    usedHex: string[];
    /** Every font family name used. */
    usedFonts: string[];
    /** Any gradient / shadow / glow / effect present. */
    hasEffects: boolean;
    /** Footer part present and containing the legal name. */
    hasFooter: boolean;
    footerText?: string;
}
/** Colours a kit legitimately permits beyond its palette. */
export declare function allowedHex(kit: TenantBrandKit): Set<string>;
export interface PreflightOptions {
    /** Bytes of the logo(s) the document should carry. Without them (or `logoSources`) a placed logo is reported as not checked. */
    logoBytes?: Uint8Array | ArrayBuffer | Array<Uint8Array | ArrayBuffer>;
    /** Other companies the footer is meant to name, e.g. the customer a report is for. */
    footerCompanies?: string[];
}
export declare function preflight(kit: TenantBrandKit, facts: DocumentFacts, opts?: PreflightOptions): PreflightResult;
/** Extract DocumentFacts from a generated .docx. Logo bytes are returned (`logoImages`) because the URL is gone once embedded. */
export declare function extractFacts(docx: Uint8Array | ArrayBuffer | Blob): Promise<DocumentFacts>;
/** Run the six checks against the bytes of a generated .docx. */
export declare function preflightDocx(kit: TenantBrandKit, docx: Uint8Array | ArrayBuffer | Blob, opts?: PreflightOptions): Promise<PreflightResult>;
