/**
 * PPTX text extraction (read-only): unzip the presentation and concatenate
 * the `<a:t>` text runs of every slide in order. Creating or editing PPTX is
 * deliberately unsupported — use create_document for other formats.
 * @module @deepseek-ai/dsh-tool-doc/src/pptx
 */

import JSZip from 'jszip'

/** The read outcome: per-slide plain text plus the slide count. */
export interface PptxReadResult {
  /** Slide count. */
  slides: number
  /** One string per slide, in presentation order. */
  texts: string[]
}

/** Natural-numeric sort key: slide2 before slide10. */
function slideNumber(name: string): number {
  const match = /(\d+)/.exec(name)
  return match === null ? 0 : Number(match[1])
}

/**
 * Extract per-slide text from a PPTX file.
 * @param bytes - the complete .pptx file bytes.
 * @returns the per-slide text extraction.
 */
export async function readPptx(bytes: Uint8Array): Promise<PptxReadResult> {
  const zip = await JSZip.loadAsync(bytes)
  const entries = zip.file(/ppt\/slides\/slide\d+\.xml/)
    .sort((left, right) => slideNumber(left.name) - slideNumber(right.name))
  const texts: string[] = []
  for (const entry of entries) {
    const xml = await entry.async('string')
    const runs = [...xml.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g)].map(match => match[1] ?? '')
    texts.push(runs
      .join('')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&amp;/g, '&')
      .trim())
  }
  return { slides: texts.length, texts }
}

/**
 * Render the per-slide text as model-facing text.
 * @param result - the PPTX read outcome.
 * @returns the model-facing rendering.
 */
export function renderPptxText(result: PptxReadResult): string {
  return result.texts.map((text, index) => `### 第 ${index + 1} 页\n${text === '' ? '(无文本)' : text}`).join('\n\n')
}
