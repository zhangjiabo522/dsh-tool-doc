/**
 * PDF engine: creation through pdfkit with system CJK font discovery (no
 * bundled fonts), and text extraction through pdf-parse. Creation falls back
 * to the built-in Latin font when no usable CJK font file is found, and the
 * returned summary says so.
 * @module @deepseek-ai/dsh-tool-doc/src/pdf
 */

import { existsSync, unlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import PDFDocument from 'pdfkit'
import * as fontkit from 'fontkit'
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { DocContent } from './types.ts'

/** CJK-capable font file candidates, most-common system fonts first. */
export const CJK_FONT_CANDIDATES: readonly string[] = [
  // Windows
  'C:/Windows/Fonts/msyh.ttc',
  'C:/Windows/Fonts/msyhbd.ttc',
  'C:/Windows/Fonts/simhei.ttf',
  'C:/Windows/Fonts/simsun.ttc',
  'C:/Windows/Fonts/simfang.ttf',
  'C:/Windows/Fonts/simkai.ttf',
  'C:/Windows/Fonts/deng.ttf',
  // macOS
  '/System/Library/Fonts/PingFang.ttc',
  '/System/Library/Fonts/Hiragino Sans GB.ttc',
  '/System/Library/Fonts/STHeiti Light.ttc',
  '/Library/Fonts/Arial Unicode.ttf',
  // Linux
  '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
  '/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc',
  '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',
]

/** A usable CJK font path plus how to release it. */
export interface PreparedFont {
  /** Path pdfkit can register (a real .ttf/.otf file, never a collection). */
  path: string
  /** Releases a temp extraction when the font came from a .ttc collection. */
  cleanup: () => void
}

/**
 * Whether a fontkit open result is a .ttc collection. pdfkit's embedded-font
 * path calls `createSubset()` and rejects collections, so collections are
 * pre-extracted to a standalone TTF before registration.
 */
function isCollection(font: unknown): font is { fonts: readonly unknown[] } {
  return typeof font === 'object' && font !== null && Array.isArray((font as { fonts?: unknown }).fonts)
}

/**
 * Find the first CJK font file fontkit can open, extracting `.ttc`
 * collections to a temp standalone TTF pdfkit can embed. The extraction is
 * the collection's first face (full glyph coverage, subset at embed time).
 * @param override - explicit font path from plugin config; only this one is tried.
 * @returns the prepared font, or `undefined` when none works.
 */
export function findCjkFont(override: string | undefined): PreparedFont | undefined {
  const candidates = override !== undefined && override !== '' ? [override] : [...CJK_FONT_CANDIDATES]
  for (const candidate of candidates) {
    if (!existsSync(candidate)) continue
    try {
      const opened = fontkit.openSync(candidate)
      if (isCollection(opened)) {
        const face = opened.fonts[0]
        if (face === undefined) continue
        const encoded = (face as { encode?: () => Uint8Array }).encode
        if (typeof encoded !== 'function') continue
        const tmpPath = join(tmpdir(), `dsh-tool-doc-font-${process.pid}-${Date.now()}-${Math.floor(Math.random() * 1e6)}.ttf`)
        writeFileSync(tmpPath, Buffer.from(encoded()))
        return { path: tmpPath, cleanup: () => { try { unlinkSync(tmpPath) } catch { /* ignore */ } } }
      }
      return { path: candidate, cleanup: () => {} }
    } catch {
      // Unopenable candidate — try the next one.
    }
  }
  return undefined
}

/** The creation outcome summary: which font the PDF embedded. */
export interface PdfCreateSummary {
  /** Absolute font path used, or `undefined` for the built-in Latin font. */
  fontPath?: string
  /** Paragraph count written. */
  paragraphs: number
}

/** Split payload text into `{ level, text }` lines (Markdown-lite, like DOCX). */
function paragraphsOf(content: DocContent): { level: number; text: string }[] {
  const lines = (content.text ?? '').split(/\r?\n/)
  return lines.map((line) => {
    if (line.startsWith('### ')) return { level: 3, text: line.slice(4) }
    if (line.startsWith('## ')) return { level: 2, text: line.slice(3) }
    if (line.startsWith('# ')) return { level: 1, text: line.slice(2) }
    if (line.startsWith('- ') || line.startsWith('* ')) return { level: -1, text: line.slice(2) }
    return { level: 0, text: line }
  })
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
export async function createPdfBuffer(
  content: DocContent,
  fontPath: string | undefined,
): Promise<{ bytes: Uint8Array; summary: PdfCreateSummary }> {
  const prepared = findCjkFont(fontPath)
  const doc = new PDFDocument({ size: 'A4', margins: { top: 60, bottom: 60, left: 60, right: 60 } })
  let paragraphs = 0
  const chunks: Uint8Array[] = []
  doc.on('data', (chunk: Uint8Array) => { chunks.push(chunk) })
  const done = new Promise<void>((resolve, reject) => {
    doc.on('end', resolve)
    doc.on('error', reject)
  })
  let fontName = 'Helvetica'
  let embedded: string | undefined
  if (prepared !== undefined) {
    try {
      doc.registerFont('cjk', prepared.path)
      fontName = 'cjk'
      embedded = prepared.path
    } catch {
      // An exotic format pdfkit itself rejects — keep the built-in font.
    }
  }
  try {
    if (content.title !== undefined && content.title !== '') {
      doc.font(fontName).fontSize(20).text(content.title, { align: 'center' })
      doc.moveDown(0.6)
    }
    for (const paragraph of paragraphsOf(content)) {
      if (paragraph.text.trim() === '') {
        doc.moveDown(0.5)
        continue
      }
      if (paragraph.level === 1) doc.font(fontName).fontSize(16).text(paragraph.text)
      else if (paragraph.level === 2) doc.font(fontName).fontSize(14).text(paragraph.text)
      else if (paragraph.level === 3) doc.font(fontName).fontSize(12).text(paragraph.text)
      else if (paragraph.level === -1) doc.font(fontName).fontSize(11).text(`• ${paragraph.text}`)
      else doc.font(fontName).fontSize(11).text(paragraph.text)
      doc.moveDown(0.3)
      paragraphs += 1
    }
    doc.end()
    await done
    return {
      bytes: Buffer.concat(chunks.map(chunk => Buffer.from(chunk))),
      summary: { paragraphs, ...embedded === undefined ? {} : { fontPath: embedded } },
    }
  } finally {
    prepared?.cleanup()
  }
}

/** The read outcome: extracted text plus page metadata. */
export interface PdfReadResult {
  /** Extracted text (pages joined; scanned pages yield nothing). */
  text: string
  /** Page count reported by the document. */
  pages: number
}

/**
 * Extract text from a PDF file (pdf.js text layer, page by page).
 * @param bytes - the complete .pdf file bytes.
 * @returns extracted text and page count.
 */
export async function readPdfText(bytes: Uint8Array): Promise<PdfReadResult> {
  // pdf.js may detach the buffer it is handed; read from a private copy.
  const document = await getDocument({
    data: new Uint8Array(bytes),
    isEvalSupported: false,
    useSystemFonts: true,
  }).promise
  const pages: string[] = []
  try {
    for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
      const page = await document.getPage(pageNumber)
      const content = await page.getTextContent()
      const lines: string[] = []
      let line = ''
      for (const item of content.items) {
        if ('str' in item) {
          line += item.str
          if (item.hasEOL) {
            lines.push(line)
            line = ''
          }
        }
      }
      if (line !== '') lines.push(line)
      pages.push(lines.join('\n'))
    }
  } finally {
    await document.destroy()
  }
  return { text: pages.join('\n\n'), pages: document.numPages }
}
