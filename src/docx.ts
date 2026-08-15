/**
 * DOCX engine: creation through the `docx` builder, text extraction through
 * mammoth, and targeted paragraph edits through direct document.xml
 * manipulation (jszip). Headers/footers/fields are out of edit scope.
 * @module @deepseek-ai/dsh-tool-doc/src/docx
 */

import {
  AlignmentType, Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType,
} from 'docx'
import JSZip from 'jszip'
import mammoth from 'mammoth'
import type { CellMatrix, DocContent, DocOp } from './types.ts'

/**
 * Build a DOCX file from a structured payload. `text` is Markdown-lite:
 * one paragraph per line, `# `/`## `/`### ` headings and `- `/`* ` bullets.
 * @param content - the creation payload (`title`, `text`, `tables`).
 * @returns the complete .docx file bytes.
 */
export async function createDocxBuffer(content: DocContent): Promise<Uint8Array> {
  const children: (Paragraph | Table)[] = []
  if (content.title !== undefined && content.title !== '') {
    children.push(new Paragraph({
      text: content.title,
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
    }))
  }
  const lines = (content.text ?? '').split(/\r?\n/)
  for (const line of lines) {
    if (line.trim() === '') {
      children.push(new Paragraph({ spacing: { after: 120 } }))
      continue
    }
    if (line.startsWith('### ')) {
      children.push(new Paragraph({ text: line.slice(4), heading: HeadingLevel.HEADING_3 }))
    } else if (line.startsWith('## ')) {
      children.push(new Paragraph({ text: line.slice(3), heading: HeadingLevel.HEADING_2 }))
    } else if (line.startsWith('# ')) {
      children.push(new Paragraph({ text: line.slice(2), heading: HeadingLevel.HEADING_1 }))
    } else if (line.startsWith('- ') || line.startsWith('* ')) {
      children.push(new Paragraph({ text: line.slice(2), bullet: { level: 0 } }))
    } else {
      children.push(new Paragraph({ children: [new TextRun(line)] }))
    }
  }
  for (const table of content.tables ?? []) {
    const rows = table.rows.map(cells => new TableRow({
      children: cells.map(cell => new TableCell({
        children: [new Paragraph(String(cell ?? ''))],
        width: { size: Math.max(1, Math.floor(100 / Math.max(1, cells.length))), type: WidthType.PERCENTAGE },
      })),
    }))
    children.push(new Table({ rows }))
  }
  const doc = new Document({ sections: [{ children }] })
  return await Packer.toBuffer(doc)
}

/**
 * Extract plain text from a DOCX file (paragraphs and table cells, tab-joined).
 * @param bytes - the complete .docx file bytes.
 * @returns the extracted text.
 */
export async function readDocxText(bytes: Uint8Array): Promise<string> {
  const result = await mammoth.extractRawText({ buffer: Buffer.from(bytes) })
  return result.value
}

/** Escape one text node's content for embedding inside document.xml. */
function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** Unescape the content of one `<w:t>` node into plain text. */
function unescapeXml(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

/** One completed literal replacement for the edit summary. */
export interface DocxEditSummary {
  /** How many `replace_text` matches were replaced. */
  replaced: number
  /** How many paragraphs were appended. */
  appended: number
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
export function applyDocxOps(xml: string, ops: DocOp[]): { xml: string; summary: DocxEditSummary } {
  let output = xml
  let replaced = 0
  let appended = 0
  for (const op of ops) {
    if (op.op === 'replace_text') {
      let budget = op.count === 'all' ? Number.POSITIVE_INFINITY : (op.count ?? 1)
      output = output.replace(/(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g, (whole, open: string, inner: string, close: string) => {
        if (budget <= 0 || !inner.includes(op.find)) return whole
        let plain = unescapeXml(inner)
        const before = plain
        while (budget > 0) {
          const at = plain.indexOf(op.find)
          if (at < 0) break
          plain = plain.slice(0, at) + op.replace + plain.slice(at + op.find.length)
          budget -= 1
          replaced += 1
        }
        if (plain === before) return whole
        return `${open}${escapeXml(plain)}${close}`
      })
    } else if (op.op === 'append_paragraph') {
      const paragraphs = op.text.split(/\r?\n/).map(line => (
        `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`
      )).join('')
      if (output.includes('</w:body>')) {
        output = output.replace('</w:body>', `${paragraphs}</w:body>`)
        appended += op.text.split(/\r?\n/).length
      } else {
        output += paragraphs
        appended += op.text.split(/\r?\n/).length
      }
    }
  }
  return { xml: output, summary: { replaced, appended } }
}

/**
 * Load, edit, and re-serialize a complete DOCX file in place.
 * @param bytes - the complete .docx file bytes.
 * @param ops - the ordered edit operations.
 * @returns the rewritten .docx bytes and the edit summary.
 */
export async function editDocx(bytes: Uint8Array, ops: DocOp[]): Promise<{ bytes: Uint8Array; summary: DocxEditSummary }> {
  const zip = await JSZip.loadAsync(bytes)
  const entry = zip.file('word/document.xml')
  if (entry === null) throw new Error('docx 缺少 word/document.xml，文件可能已损坏')
  const xml = await entry.async('string')
  const { xml: next, summary } = applyDocxOps(xml, ops)
  zip.file('word/document.xml', next)
  const output = await zip.generateAsync({ type: 'nodebuffer' })
  return { bytes: output, summary }
}

/** Render a cell matrix as tab-joined lines (read tool's table view). */
export function renderTable(rows: CellMatrix): string {
  return rows.map(row => row.map(cell => String(cell ?? '')).join('\t')).join('\n')
}
