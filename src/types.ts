/**
 * Shared vocabulary for the document tool suite: path classification, the
 * structured creation payload, and the edit-operation shapes the tools accept.
 * @module @deepseek-ai/dsh-tool-doc/src/types
 */

/** A document kind the tool suite can read. */
export type DocKind = 'pdf' | 'docx' | 'xlsx' | 'pptx' | 'csv' | 'text'

/** One cell value accepted by spreadsheet creators/editors. */
export type CellValue = string | number | boolean

/** A row-first matrix of cell values (no column cap; empty rows allowed). */
export type CellMatrix = CellValue[][]

/** One sheet definition inside a creation payload. */
export interface SheetSpec {
  /** Sheet name (must be non-empty when supplied). */
  name?: string
  /** Row-first cell matrix for the sheet. */
  rows: CellMatrix
}

/** One table definition for a DOCX creation payload. */
export interface TableSpec {
  /** Row-first cell matrix; every row is a table row. */
  rows: CellMatrix
}

/**
 * The single structured payload shared by every `create_document` target:
 * each format consumes the fields it understands and ignores the rest.
 * `text` is Markdown-lite for DOCX/PDF (a `# ` line is a heading, `- ` a
 * bullet), plain text otherwise.
 */
export interface DocContent {
  /** Optional document title (DOCX/PDF heading, XLSX metadata). */
  title?: string
  /** Body text: one paragraph per line for DOCX/PDF, raw content for text files. */
  text?: string
  /** Tables for DOCX. */
  tables?: TableSpec[]
  /** Sheets for XLSX. */
  sheets?: SheetSpec[]
  /** Row-first matrix for CSV (or the first XLSX sheet when `sheets` is absent). */
  rows?: CellMatrix
}

/** Classification outcome for a tool-supplied path. */
export type DocClass =
  | { kind: DocKind }
  | { unsupported: string }
  | { unknown: string }

/**
 * Classify a path by its extension into a supported document kind, a
 * recognized-but-unsupported office format (old binary .doc/.xls, or a
 * write-unsupported kind), or an unknown extension.
 * @param filePath - the path supplied to a document tool.
 * @returns the classification result.
 */
export function classifyPath(filePath: string): DocClass {
  const dot = filePath.lastIndexOf('.')
  const ext = dot >= 0 ? filePath.slice(dot + 1).toLowerCase() : ''
  switch (ext) {
    case 'pdf': return { kind: 'pdf' }
    case 'docx': return { kind: 'docx' }
    case 'xlsx': return { kind: 'xlsx' }
    case 'pptx': return { kind: 'pptx' }
    case 'csv': return { kind: 'csv' }
    case 'md':
    case 'markdown':
    case 'txt':
    case 'text':
    case 'json':
    case 'yml':
    case 'yaml':
    case 'log': return { kind: 'text' }
    case 'doc':
    case 'xls':
    case 'ppt':
      return { unsupported: ext }
    default:
      return { unknown: ext }
  }
}

/** The literal edit operations accepted by `edit_document`, discriminated by `op`. */
export type DocOp =
  | { op: 'replace_text'; find: string; replace: string; count?: number | 'all' }
  | { op: 'append_paragraph'; text: string }
  | { op: 'set_cell'; sheet?: string; row: number; col: number; value: CellValue }
  | { op: 'append_rows'; sheet?: string; rows: CellMatrix }
  | { op: 'add_sheet'; name: string; rows?: CellMatrix }

/** Cap the model-facing text of one read; the note names the truncation. */
export interface TextCaps {
  /** Maximum characters returned for one document's rendered text. */
  maxTextChars: number
  /** Maximum bytes read for one binary document. */
  readMaxBytes: number
}

/**
 * Truncate model-facing text to `maxTextChars`, appending a machine-readable
 * notice so the model knows content is elided rather than lost.
 * @param text - the complete rendered text.
 * @param maxTextChars - the character budget.
 * @returns the budgeted text, with the notice when truncation happened.
 */
export function truncateText(text: string, maxTextChars: number): string {
  if (text.length <= maxTextChars) return text
  const head = text.slice(0, maxTextChars)
  return `${head}\n…[截断：内容过长，剩余 ${text.length - maxTextChars} 字符未展示；可用分页/分表参数重新读取]\n`
}

/**
 * Validate one literal edit operation against the target document kind.
 * @param op - the parsed operation.
 * @param kind - the document kind being edited.
 * @returns a human-readable rejection, or `undefined` when acceptable.
 */
export function validateOpForKind(op: DocOp, kind: DocKind): string | undefined {
  switch (kind) {
    case 'docx':
      if (op.op !== 'replace_text' && op.op !== 'append_paragraph') {
        return `docx 仅支持 replace_text / append_paragraph，收到 ${op.op}`
      }
      if (op.op === 'replace_text' && op.find === '') return 'find 不能为空字符串'
      return undefined
    case 'xlsx':
      if (op.op !== 'set_cell' && op.op !== 'append_rows' && op.op !== 'add_sheet') {
        return `xlsx 仅支持 set_cell / append_rows / add_sheet，收到 ${op.op}`
      }
      if (op.op === 'set_cell') {
        if (op.row < 1) return 'row 必须 ≥ 1'
        if (op.col < 1) return 'col 必须 ≥ 1'
      }
      if (op.op === 'add_sheet' && op.name.trim() === '') return '工作表名称不能为空'
      return undefined
    case 'csv':
      if (op.op !== 'set_cell' && op.op !== 'append_rows') {
        return `csv 仅支持 set_cell / append_rows，收到 ${op.op}`
      }
      if (op.op === 'set_cell' && (op.row < 1 || op.col < 1)) return 'row/col 必须 ≥ 1'
      return undefined
    case 'pdf':
    case 'pptx':
    case 'text':
      return `${kind} 不支持就地编辑：请用 create_document 生成新文件`
  }
}
