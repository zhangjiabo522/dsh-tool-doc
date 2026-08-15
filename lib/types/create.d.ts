/**
 * `create_document`: create a new PDF/DOCX/XLSX/CSV/Markdown/text file from a
 * structured payload. The target must not exist yet (createIfAbsent
 * semantics) — a caller wanting to change an existing document uses
 * `edit_document` instead. Text formats write through the governed fs seam;
 * binary formats write directly to the resolved process path.
 * @module @deepseek-ai/dsh-tool-doc/src/create
 */
import type { Context } from '@deepseek-ai/cordis';
import type { ToolExecution } from '@deepseek-ai/dsh-tools';
import { type DocContent } from './types.ts';
/** The canonical create outcome. */
export interface CreateDocumentResult {
    path: string;
    kind: string;
    bytes: number;
    note?: string;
}
/**
 * Create one document. Text kinds write through `ctx.fs.writeText` with
 * createIfAbsent intent (policy/approval applies); binary kinds write to the
 * resolved process path with the same refuse-to-overwrite semantics.
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution.
 * @param filePath - the model-supplied target path.
 * @param content - the structured creation payload.
 * @param cjkFontPath - explicit CJK font path from plugin config.
 * @returns the canonical create outcome.
 */
export declare function createDocument(ctx: Context, exec: ToolExecution, filePath: string, content: DocContent, cjkFontPath: string | undefined): Promise<CreateDocumentResult>;
/** Register the `create_document` tool on the plugin context. */
export declare function applyCreateDocumentTool(ctx: Context, cjkFontPath: string | undefined): void;
//# sourceMappingURL=create.d.ts.map