/**
 * RFC-4180-lite CSV reading and writing with delimiter sniffing. Quoted
 * fields, doubled-quote escapes, embedded newlines, BOM stripping and
 * CRLF/LF line endings are supported; encoding is UTF-8 only.
 * @module @deepseek-ai/dsh-tool-doc/src/csv
 */

import type { CellMatrix } from './types.ts'

/** Delimiter candidates in sniffing priority order. */
const DELIMITERS = [',', ';', '\t', '|'] as const

/**
 * Sniff the most plausible delimiter from the first non-empty line.
 * @param line - one raw CSV line.
 * @returns the delimiter with the highest occurrence count, or `,` on a tie/absence.
 */
function sniffDelimiter(line: string): string {
  let best = ','
  let bestCount = 0
  for (const candidate of DELIMITERS) {
    const count = line.split(candidate).length - 1
    if (count > bestCount) {
      best = candidate
      bestCount = count
    }
  }
  return best
}

/**
 * Parse CSV text into a row-first matrix of strings.
 * @param text - the complete CSV content.
 * @returns every record as `string[]` (field order preserved, empty lines kept).
 */
export function parseCsv(text: string): string[][] {
  const source = text.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n')
  const delimiter = sniffDelimiter(source.split('\n').find(line => line.trim() !== '') ?? '')
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let inQuotes = false
  let fieldStarted = false
  for (let index = 0; index < source.length; index += 1) {
    const char = source[index]
    if (inQuotes) {
      if (char === '"') {
        if (source[index + 1] === '"') {
          field += '"'
          index += 1
        } else {
          inQuotes = false
        }
      } else {
        field += char
      }
      continue
    }
    if (char === '"' && !fieldStarted) {
      inQuotes = true
      fieldStarted = true
      continue
    }
    if (char === delimiter) {
      row.push(field)
      field = ''
      fieldStarted = false
      continue
    }
    if (char === '\n') {
      row.push(field)
      rows.push(row)
      row = []
      field = ''
      fieldStarted = false
      continue
    }
    field += char
    fieldStarted = true
  }
  if (field !== '' || fieldStarted || row.length > 0) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

/** Quote one CSV field when it contains the delimiter, quotes, or newlines. */
function quoteField(field: string, delimiter: string): string {
  if (!field.includes(delimiter) && !field.includes('"') && !field.includes('\n') && !field.includes('\r')) {
    return field
  }
  return `"${field.replace(/"/g, '""')}"`
}

/**
 * Serialize a cell matrix to CSV text with `\r\n` line endings.
 * @param rows - the row-first matrix (non-string cells stringified as-is).
 * @param delimiter - the field delimiter; defaults to `,`.
 * @returns the serialized CSV text.
 */
export function serializeCsv(rows: CellMatrix, delimiter = ','): string {
  return rows.map(row => row.map(cell => quoteField(String(cell ?? ''), delimiter)).join(delimiter)).join('\r\n')
}
