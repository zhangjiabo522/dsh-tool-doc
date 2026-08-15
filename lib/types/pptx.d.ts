/**
 * PPTX text extraction (read-only): unzip the presentation and concatenate
 * the `<a:t>` text runs of every slide in order. Creating or editing PPTX is
 * deliberately unsupported — use create_document for other formats.
 * @module @deepseek-ai/dsh-tool-doc/src/pptx
 */
/** The read outcome: per-slide plain text plus the slide count. */
export interface PptxReadResult {
    /** Slide count. */
    slides: number;
    /** One string per slide, in presentation order. */
    texts: string[];
}
/**
 * Extract per-slide text from a PPTX file.
 * @param bytes - the complete .pptx file bytes.
 * @returns the per-slide text extraction.
 */
export declare function readPptx(bytes: Uint8Array): Promise<PptxReadResult>;
/**
 * Render the per-slide text as model-facing text.
 * @param result - the PPTX read outcome.
 * @returns the model-facing rendering.
 */
export declare function renderPptxText(result: PptxReadResult): string;
//# sourceMappingURL=pptx.d.ts.map