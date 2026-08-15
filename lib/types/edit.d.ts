/**
 * `edit_document`: apply literal edit operations to an existing document in
 * place. DOCX edits go through document.xml (replace_text / append_paragraph);
 * XLSX edits through exceljs (set_cell / append_rows / add_sheet); CSV edits
 * re-serialize text through the governed fs seam. PDF/PPTX/text files are
 * not editable in place.
 * @module @deepseek-ai/dsh-tool-doc/src/edit
 */
import type { Context } from '@deepseek-ai/cordis';
import type { ToolExecution } from '@deepseek-ai/dsh-tools';
import { type DocOp } from './types.ts';
/** The canonical edit outcome. */
export interface EditDocumentResult {
    path: string;
    kind: string;
    summary: Record<string, number>;
}
/**
 * Edit one document in place. Operations apply in order and the file is
 * rewritten once; a rejected operation aborts the whole edit before any
 * write (validation happens up front).
 * @param ctx - the plugin context providing `fs`.
 * @param exec - the tool execution.
 * @param filePath - the model-supplied target path.
 * @param operations - the ordered edit operations.
 * @returns the canonical edit outcome.
 */
export declare function editDocument(ctx: Context, exec: ToolExecution, filePath: string, operations: DocOp[]): Promise<EditDocumentResult>;
/** Register the `edit_document` tool on the plugin context. */
export declare function applyEditDocumentTool(ctx: Context): void;
//# sourceMappingURL=edit.d.ts.map