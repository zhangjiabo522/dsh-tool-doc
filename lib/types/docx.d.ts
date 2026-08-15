/**
 * DOCX engine: creation through the `docx` builder, text extraction through
 * mammoth, and targeted paragraph edits through direct document.xml
 * manipulation (jszip). Headers/footers/fields are out of edit scope.
 * @module @deepseek-ai/dsh-tool-doc/src/docx
 */
import type { CellMatrix, DocContent, DocOp } from './types.ts';
/**
 * Build a DOCX file from a structured payload. `text` is Markdown-lite:
 * one paragraph per line, `# `/`## `/`### ` headings and `- `/`* ` bullets.
 * @param content - the creation payload (`title`, `text`, `tables`).
 * @returns the complete .docx file bytes.
 */
export declare function createDocxBuffer(content: DocContent): Promise<Uint8Array>;
/**
 * Extract plain text from a DOCX file (paragraphs and table cells, tab-joined).
 * @param bytes - the complete .docx file bytes.
 * @returns the extracted text.
 */
export declare function readDocxText(bytes: Uint8Array): Promise<string>;
/** One completed literal replacement for the edit summary. */
export interface DocxEditSummary {
    /** How many `replace_text` matches were replaced. */
    replaced: number;
    /** How many paragraphs were appended. */
    appended: number;
}
/**
 * Apply literal DOCX edit operations to the raw document.xml text.
 * Replacement matches plain text inside single `<w:t>` runs (text split
 * across runs does not match), `count` defaults to 1 and `'all'` matches
 * every occurrence; appended text becomes one paragraph per line.
 * @param xml - the raw `word/document.xml` part text.
 * @param ops - the ordered edit operations.
 * @returns the rewritten XML plus an edit summary.
 */
export declare function applyDocxOps(xml: string, ops: DocOp[]): {
    xml: string;
    summary: DocxEditSummary;
};
/**
 * Load, edit, and re-serialize a complete DOCX file in place.
 * @param bytes - the complete .docx file bytes.
 * @param ops - the ordered edit operations.
 * @returns the rewritten .docx bytes and the edit summary.
 */
export declare function editDocx(bytes: Uint8Array, ops: DocOp[]): Promise<{
    bytes: Uint8Array;
    summary: DocxEditSummary;
}>;
/** Render a cell matrix as tab-joined lines (read tool's table view). */
export declare function renderTable(rows: CellMatrix): string;
//# sourceMappingURL=docx.d.ts.map