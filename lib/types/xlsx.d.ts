/**
 * XLSX engine over exceljs: creation from sheet specs, structured text
 * extraction, and cell-level editing with 1-based row/col addressing.
 * @module @deepseek-ai/dsh-tool-doc/src/xlsx
 */
import type { CellMatrix, DocContent, DocOp } from './types.ts';
/**
 * Build an XLSX file from a structured payload.
 * @param content - the creation payload (`sheets` or `rows`, optional `title`).
 * @returns the complete .xlsx file bytes.
 */
export declare function createXlsxBuffer(content: DocContent): Promise<Uint8Array>;
/** One sheet's extracted view: name plus a row-first string matrix. */
export interface XlsxSheetView {
    name: string;
    rows: CellMatrix;
}
/**
 * Extract every sheet of an XLSX file into row-first string matrices,
 * trimming trailing all-empty rows and columns.
 * @param bytes - the complete .xlsx file bytes.
 * @returns one view per worksheet, in workbook order.
 */
export declare function readXlsx(bytes: Uint8Array): Promise<XlsxSheetView[]>;
/** The edit summary produced by one xlsx edit pass. */
export interface XlsxEditSummary {
    /** How many cells were set (set_cell calls applied). */
    setCells: number;
    /** How many rows were appended. */
    appendedRows: number;
    /** How many sheets were added. */
    addedSheets: number;
}
/**
 * Load, edit, and re-serialize an XLSX file in place.
 * @param bytes - the complete .xlsx file bytes.
 * @param ops - the ordered edit operations (set_cell / append_rows / add_sheet).
 * @returns the rewritten .xlsx bytes and the edit summary.
 */
export declare function editXlsx(bytes: Uint8Array, ops: DocOp[]): Promise<{
    bytes: Uint8Array;
    summary: XlsxEditSummary;
}>;
/**
 * Render sheet views as model-facing text: one `### Sheet: name` section per
 * sheet with tab-joined rows (CSV-serialized when a sheet needs quoting).
 * @param views - the extracted sheet views.
 * @returns the complete model-facing text.
 */
export declare function renderXlsxText(views: XlsxSheetView[]): string;
//# sourceMappingURL=xlsx.d.ts.map