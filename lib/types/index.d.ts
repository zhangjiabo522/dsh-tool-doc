/**
 * Cordis plugin registering the document tool suite: `read_document`
 * (PDF/DOCX/XLSX/PPTX/CSV/Markdown/text), `create_document` (PDF/DOCX/XLSX/
 * CSV/Markdown/text) and `edit_document` (DOCX/XLSX/CSV in place). Text
 * formats ride the governed filesystem seam (`ctx.fs`); binary formats read
 * through it and write to the resolved process path, because the seam is
 * text-only.
 * @module @deepseek-ai/dsh-tool-doc
 */
import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
/** Cordis plugin name used by loader diagnostics. */
export declare const name = "tool-doc";
/** Services required by the document tool suite. */
export declare const inject: string[];
/** Plugin config (all optional — `Config` supplies the defaults). */
export interface Config {
    /** Maximum characters returned for one document's rendered text. */
    maxTextChars?: number;
    /** Maximum bytes read for one binary document. */
    readMaxBytes?: number;
    /** Explicit CJK font file for PDF creation (any fontkit-openable TTF/OTF/TTC). */
    cjkFontPath?: string;
}
export declare const Config: z<Config>;
/** Register the read/create/edit document tools. */
export declare function apply(ctx: Context, config: Config): void;
//# sourceMappingURL=index.d.ts.map