/**
 * Shared vocabulary for the document tool suite: path classification, the
 * structured creation payload, and the edit-operation shapes the tools accept.
 * @module @deepseek-ai/dsh-tool-doc/src/types
 */
/** A document kind the tool suite can read. */
export type DocKind = 'pdf' | 'docx' | 'xlsx' | 'pptx' | 'csv' | 'text';
/** One cell value accepted by spreadsheet creators/editors. */
export type CellValue = string | number | boolean;
/** A row-first matrix of cell values (no column cap; empty rows allowed). */
export type CellMatrix = CellValue[][];
/** One sheet definition inside a creation payload. */
export interface SheetSpec {
    /** Sheet name (must be non-empty when supplied). */
    name?: string;
    /** Row-first cell matrix for the sheet. */
    rows: CellMatrix;
}
/** One table definition for a DOCX creation payload. */
export interface TableSpec {
    /** Row-first cell matrix; every row is a table row. */
    rows: CellMatrix;
}
/**
 * The single structured payload shared by every `create_document` target:
 * each format consumes the fields it understands and ignores the rest.
 * `text` is Markdown-lite for DOCX/PDF (a `# ` line is a heading, `- ` a
 * bullet), plain text otherwise.
 */
export interface DocContent {
    /** Optional document title (DOCX/PDF heading, XLSX metadata). */
    title?: string;
    /** Body text: one paragraph per line for DOCX/PDF, raw content for text files. */
    text?: string;
    /** Tables for DOCX. */
    tables?: TableSpec[];
    /** Sheets for XLSX. */
    sheets?: SheetSpec[];
    /** Row-first matrix for CSV (or the first XLSX sheet when `sheets` is absent). */
    rows?: CellMatrix;
}
/** Classification outcome for a tool-supplied path. */
export type DocClass = {
    kind: DocKind;
} | {
    unsupported: string;
} | {
    unknown: string;
};
/**
 * Classify a path by its extension into a supported document kind, a
 * recognized-but-unsupported office format (old binary .doc/.xls, or a
 * write-unsupported kind), or an unknown extension.
 * @param filePath - the path supplied to a document tool.
 * @returns the classification result.
 */
export declare function classifyPath(filePath: string): DocClass;
/** The literal edit operations accepted by `edit_document`, discriminated by `op`. */
export type DocOp = {
    op: 'replace_text';
    find: string;
    replace: string;
    count?: number | 'all';
} | {
    op: 'append_paragraph';
    text: string;
} | {
    op: 'set_cell';
    sheet?: string;
    row: number;
    col: number;
    value: CellValue;
} | {
    op: 'append_rows';
    sheet?: string;
    rows: CellMatrix;
} | {
    op: 'add_sheet';
    name: string;
    rows?: CellMatrix;
};
/** Cap the model-facing text of one read; the note names the truncation. */
export interface TextCaps {
    /** Maximum characters returned for one document's rendered text. */
    maxTextChars: number;
    /** Maximum bytes read for one binary document. */
    readMaxBytes: number;
}
/**
 * Truncate model-facing text to `maxTextChars`, appending a machine-readable
 * notice so the model knows content is elided rather than lost.
 * @param text - the complete rendered text.
 * @param maxTextChars - the character budget.
 * @returns the budgeted text, with the notice when truncation happened.
 */
export declare function truncateText(text: string, maxTextChars: number): string;
/**
 * Validate one literal edit operation against the target document kind.
 * @param op - the parsed operation.
 * @param kind - the document kind being edited.
 * @returns a human-readable rejection, or `undefined` when acceptable.
 */
export declare function validateOpForKind(op: DocOp, kind: DocKind): string | undefined;
//# sourceMappingURL=types.d.ts.map