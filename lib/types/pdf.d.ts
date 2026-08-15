/**
 * PDF engine: creation through pdfkit with system CJK font discovery (no
 * bundled fonts), and text extraction through pdf-parse. Creation falls back
 * to the built-in Latin font when no usable CJK font file is found, and the
 * returned summary says so.
 * @module @deepseek-ai/dsh-tool-doc/src/pdf
 */
import type { DocContent } from './types.ts';
/** CJK-capable font file candidates, most-common system fonts first. */
export declare const CJK_FONT_CANDIDATES: readonly string[];
/** A usable CJK font path plus how to release it. */
export interface PreparedFont {
    /** Path pdfkit can register (a real .ttf/.otf file, never a collection). */
    path: string;
    /** Releases a temp extraction when the font came from a .ttc collection. */
    cleanup: () => void;
}
/**
 * Find the first CJK font file fontkit can open, extracting `.ttc`
 * collections to a temp standalone TTF pdfkit can embed. The extraction is
 * the collection's first face (full glyph coverage, subset at embed time).
 * @param override - explicit font path from plugin config; only this one is tried.
 * @returns the prepared font, or `undefined` when none works.
 */
export declare function findCjkFont(override: string | undefined): PreparedFont | undefined;
/** The creation outcome summary: which font the PDF embedded. */
export interface PdfCreateSummary {
    /** Absolute font path used, or `undefined` for the built-in Latin font. */
    fontPath?: string;
    /** Paragraph count written. */
    paragraphs: number;
}
/**
 * Build a PDF file from a structured payload. Chinese text renders through
 * the discovered CJK font; without one, CJK characters fall back to the
 * built-in font and will likely show as missing glyphs — the summary reports
 * which font was embedded.
 * @param content - the creation payload (`title`, `text`).
 * @param fontPath - explicit font path from plugin config (optional).
 * @returns the complete .pdf bytes plus the creation summary.
 */
export declare function createPdfBuffer(content: DocContent, fontPath: string | undefined): Promise<{
    bytes: Uint8Array;
    summary: PdfCreateSummary;
}>;
/** The read outcome: extracted text plus page metadata. */
export interface PdfReadResult {
    /** Extracted text (pages joined; scanned pages yield nothing). */
    text: string;
    /** Page count reported by the document. */
    pages: number;
}
/**
 * Extract text from a PDF file (pdf.js text layer, page by page).
 * @param bytes - the complete .pdf file bytes.
 * @returns extracted text and page count.
 */
export declare function readPdfText(bytes: Uint8Array): Promise<PdfReadResult>;
//# sourceMappingURL=pdf.d.ts.map