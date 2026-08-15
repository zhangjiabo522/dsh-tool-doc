/**
 * XLSX engine over exceljs: creation from sheet specs, structured text
 * extraction, and cell-level editing with 1-based row/col addressing.
 * @module @deepseek-ai/dsh-tool-doc/src/xlsx
 */

import ExcelJS from 'exceljs'
import type { CellMatrix, CellValue, DocContent, DocOp, SheetSpec } from './types.ts'
import { serializeCsv } from './csv.ts'

/** Coerce one raw cell payload into an exceljs-writable value. */
function normalizeCell(value: unknown): string | number | boolean {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  if (typeof value === 'boolean') return value
  return String(value ?? '')
}

/** Normalize a sheet spec with a default name and typed rows. */
function normalizeSheet(spec: SheetSpec, index: number): SheetSpec {
  return { name: spec.name ?? `Sheet${index + 1}`, rows: spec.rows ?? [] }
}

/** Read all sheet specs from a creation payload. */
function sheetsOf(content: DocContent): SheetSpec[] {
  if (content.sheets !== undefined && content.sheets.length > 0) {
    return content.sheets.map((sheet, index) => normalizeSheet(sheet, index))
  }
  if (content.rows !== undefined) return [{ name: 'Sheet1', rows: content.rows }]
  return [{ name: 'Sheet1', rows: [] }]
}

/**
 * Build an XLSX file from a structured payload.
 * @param content - the creation payload (`sheets` or `rows`, optional `title`).
 * @returns the complete .xlsx file bytes.
 */
export async function createXlsxBuffer(content: DocContent): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook()
  if (content.title !== undefined) workbook.creator = content.title
  for (const sheet of sheetsOf(content)) {
    const worksheet = workbook.addWorksheet(sheet.name)
    sheet.rows.forEach((row, rowIndex) => {
      row.forEach((cell, colIndex) => {
        worksheet.getCell(rowIndex + 1, colIndex + 1).value = normalizeCell(cell)
      })
    })
  }
  return new Uint8Array(await workbook.xlsx.writeBuffer())
}

/** One sheet's extracted view: name plus a row-first string matrix. */
export interface XlsxSheetView {
  name: string
  rows: CellMatrix
}

/** Normalize one exceljs cell value into a lossless-JSON cell value. */
function readCellValue(value: ExcelJS.CellValue): CellValue {
  if (value === null || value === undefined) return ''
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value
  if (value instanceof Date) return value.toISOString()
  if (typeof value === 'object') {
    if ('result' in value && value.result !== undefined) return readCellValue(value.result)
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map(part => part.text).join('')
    }
    if ('text' in value && typeof value.text === 'string') return value.text
    if ('error' in value && value.error !== undefined) return String(value.error)
    return String(value)
  }
  return String(value)
}

/**
 * Extract every sheet of an XLSX file into row-first string matrices,
 * trimming trailing all-empty rows and columns.
 * @param bytes - the complete .xlsx file bytes.
 * @returns one view per worksheet, in workbook order.
 */
export async function readXlsx(bytes: Uint8Array): Promise<XlsxSheetView[]> {
  const workbook = new ExcelJS.Workbook()
  await workbook.xlsx.load(Buffer.from(bytes) as never)
  const views: XlsxSheetView[] = []
  for (const worksheet of workbook.worksheets) {
    const rows: CellMatrix = []
    worksheet.eachRow({ includeEmpty: false }, (row) => {
      const cells: CellValue[] = []
      for (let col = 1; col <= row.cellCount; col += 1) {
        cells.push(readCellValue(row.getCell(col).value))
      }
      // Trim trailing empty cells so round-trips stay compact; keep interior blanks.
      while (cells.length > 0 && cells[cells.length - 1] === '') cells.pop()
      if (cells.length > 0 || rows.length > 0) rows.push(cells)
    })
    views.push({ name: worksheet.name, rows })
  }
  return views
}

/** The edit summary produced by one xlsx edit pass. */
export interface XlsxEditSummary {
  /** How many cells were set (set_cell calls applied). */
  setCells: number
  /** How many rows were appended. */
  appendedRows: number
  /** How many sheets were added. */
  addedSheets: number
}

/**
 * Load, edit, and re-serialize an XLSX file in place.
 * @param bytes - the complete .xlsx file bytes.
 * @param ops - the ordered edit operations (set_cell / append_rows / add_sheet).
 * @returns the rewritten .xlsx bytes and the edit summary.
 */
export async function editXlsx(bytes: Uint8Array, ops: DocOp[]): Promise<{ bytes: Uint8Array; summary: XlsxEditSummary }> {
  const workbook = new ExcelJS.Workbook()
  await workbook.xlsx.load(Buffer.from(bytes) as never)
  const summary: XlsxEditSummary = { setCells: 0, appendedRows: 0, addedSheets: 0 }
  const pickSheet = (name: string | undefined): ExcelJS.Worksheet => {
    if (name !== undefined) {
      const found = workbook.worksheets.find(sheet => sheet.name === name)
      if (found !== undefined) return found
      throw new Error(`未找到工作表 ${JSON.stringify(name)}；现有工作表: ${workbook.worksheets.map(sheet => sheet.name).join(', ')}`)
    }
    const first = workbook.worksheets[0]
    if (first === undefined) throw new Error('工作簿没有任何工作表，请先用 add_sheet')
    return first
  }
  for (const op of ops) {
    if (op.op === 'set_cell') {
      const sheet = pickSheet(op.sheet)
      sheet.getCell(op.row, op.col).value = normalizeCell(op.value)
      summary.setCells += 1
    } else if (op.op === 'append_rows') {
      const sheet = pickSheet(op.sheet)
      const startRow = sheet.rowCount + 1
      op.rows.forEach((row, offset) => {
        row.forEach((cell, colIndex) => {
          sheet.getCell(startRow + offset, colIndex + 1).value = normalizeCell(cell)
        })
      })
      summary.appendedRows += op.rows.length
    } else if (op.op === 'add_sheet') {
      const sheet = workbook.addWorksheet(op.name)
      for (const [rowIndex, row] of (op.rows ?? []).entries()) {
        row.forEach((cell, colIndex) => {
          sheet.getCell(rowIndex + 1, colIndex + 1).value = normalizeCell(cell)
        })
      }
      summary.addedSheets += 1
    }
  }
  const output = new Uint8Array(await workbook.xlsx.writeBuffer())
  return { bytes: output, summary }
}

/**
 * Render sheet views as model-facing text: one `### Sheet: name` section per
 * sheet with tab-joined rows (CSV-serialized when a sheet needs quoting).
 * @param views - the extracted sheet views.
 * @returns the complete model-facing text.
 */
export function renderXlsxText(views: XlsxSheetView[]): string {
  return views.map((view) => {
    const header = `### 工作表: ${view.name}`
    const body = view.rows.length === 0 ? '(空)' : serializeCsv(view.rows, '\t')
    return `${header}\n${body}`
  }).join('\n\n')
}
