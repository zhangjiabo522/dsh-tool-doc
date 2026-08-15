/**
 * `read_document`: read PDF/DOCX/XLSX/PPTX/CSV/Markdown/text files into
 * model-facing text. Binary documents read through `ctx.fs.readBytes` (the
 * governed seam with its size cap); plain text goes through `readText`.
 * @module @deepseek-ai/dsh-tool-doc/src/read
 */
import type { Context } from '@deepseek-ai/cordis';
import type { ToolExecution } from '@deepseek-ai/dsh-tools';
import { type DocKind, type TextCaps } from './types.ts';
/** Per-format detail metadata attached to a read outcome. */
export type ReadDetails = {
    kind: 'pdf';
    pages: number;
} | {
    kind: 'docx';
} | {
    kind: 'xlsx';
    sheets: string[];
} | {
    kind: 'pptx';
    slides: number;
} | {
    kind: 'csv';
    rows: number;
} | {
    kind: 'text';
    lines: number;
};
/** The canonical read outcome. */
export interface ReadDocumentResult {
    path: string;
    kind: DocKind;
    text: string;
    details: ReadDetails;
}
/**
 * Read one document into the canonical outcome: resolve through the fs seam,
 * classify by extension, dispatch to the format engine, and truncate to the
 * configured text budget.
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution (cancellation, session cwd, observation).
 * @param filePath - the model-supplied path.
 * @param caps - resolved text/byte budgets.
 * @returns the canonical read outcome.
 */
export declare function readDocument(ctx: Context, exec: ToolExecution, filePath: string, caps: TextCaps): Promise<ReadDocumentResult>;
/** Render the canonical read outcome into model-facing content blocks. */
export declare function renderReadResult(result: ReadDocumentResult): {
    type: "text";
    text: string;
}[];
/** Register the `read_document` tool on the plugin context. */
export declare function applyReadDocumentTool(ctx: Context, caps: TextCaps): void;
//# sourceMappingURL=read.d.ts.map