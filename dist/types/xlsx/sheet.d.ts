/**
 * xlsx.tableSheet — one finished, branded table on a worksheet: logo (or company
 * name), title, one line of detail, headings, rows. For spreadsheets that are
 * handed to someone. Not for a file that is filled in and loaded back: an
 * importer expects its headings in row 1.
 */
import type ExcelJS from 'exceljs';
import type { TenantBrandKit } from '@eq-solutions/contracts';
export interface SheetColumn {
    header: string;
    /** In characters, as Excel measures columns. */
    width: number;
    /** Excel number format, e.g. '$#,##0.00' or 'd mmm yyyy'. */
    numFmt?: string;
    /** Default 'left'. Use 'right' for amounts. Applies to the heading too. */
    align?: 'left' | 'center' | 'right';
}
export interface TableSheetOptions {
    /** The tab's name. Characters Excel forbids are dropped, and it is cut to 31. */
    name: string;
    title: string;
    /** One line under the title, e.g. "12 visits, made 14 Nov 2026". */
    detail?: string;
    /** Bytes of kit.logos.light, fetched by the caller. Without them the company name is written instead. */
    logoBytes?: Uint8Array | ArrayBuffer | Buffer;
    columns: SheetColumn[];
    rows: ExcelJS.CellValue[][];
}
/** The row holding the headings. Data starts on the next one. */
export declare const TABLE_HEADER_ROW = 5;
/** Adds the sheet to `wb` and returns it. Call once per tab. */
export declare function tableSheet(wb: ExcelJS.Workbook, kit: TenantBrandKit, opts: TableSheetOptions): ExcelJS.Worksheet;
