/**
 * RFC-4180-lite CSV reading and writing with delimiter sniffing. Quoted
 * fields, doubled-quote escapes, embedded newlines, BOM stripping and
 * CRLF/LF line endings are supported; encoding is UTF-8 only.
 * @module @deepseek-ai/dsh-tool-doc/src/csv
 */
import type { CellMatrix } from './types.ts';
/**
 * Parse CSV text into a row-first matrix of strings.
 * @param text - the complete CSV content.
 * @returns every record as `string[]` (field order preserved, empty lines kept).
 */
export declare function parseCsv(text: string): string[][];
/**
 * Serialize a cell matrix to CSV text with `\r\n` line endings.
 * @param rows - the row-first matrix (non-string cells stringified as-is).
 * @param delimiter - the field delimiter; defaults to `,`.
 * @returns the serialized CSV text.
 */
export declare function serializeCsv(rows: CellMatrix, delimiter?: string): string;
//# sourceMappingURL=csv.d.ts.map