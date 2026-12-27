/**
 * Generates a lightweight, spec-compliant 2-page academic sample PDF
 * with real PDF Outlines (bookmarks) and selectable text for CitePane's
 * 3-second first-run onboarding ("Try Sample Paper").
 */
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const OUT_PATH = path.resolve(__dirname, '..', 'assets', 'samples', 'CitePane-QuickStart.pdf');

function escPdf(str) {
  return str.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
}

function buildTextStream(ops) {
  return ops.join('\n') + '\n';
}

function line(font, size, x, y, text) {
  return `BT /${font} ${size} Tf ${x} ${y} Td (${escPdf(text)}) Tj ET`;
}

function makeSamplePdfBuffer() {
  const page1Ops = [
    // Header accent bar
    '0.31 0.27 0.90 rg 54 756 487 4 re f',
    '0 0 0 rg',
    line('F2', 17, 54, 728, 'CitePane: Precision Side-Pane Context Quoting for AI Research'),
    line('F1', 10, 54, 709, 'QuickStart Sample Paper  |  MCP Apps (SEP-1865)  |  Try selecting any sentence below & press Alt+Q'),
    '0.85 0.87 0.92 RG 0.8 w 54 698 m 541 698 l S',

    // Section 1: Abstract
    '0.22 0.25 0.32 rg',
    line('F2', 13, 54, 672, '1. Abstract'),
    '0.10 0.12 0.16 rg',
    line('F1', 10.5, 54, 650, 'Modern scientific reading increasingly pairs dense PDF papers with Large Language Models (LLMs).'),
    line('F1', 10.5, 54, 634, 'However, copying passages across windows strips away page numbers, section hierarchy, and exact'),
    line('F1', 10.5, 54, 618, 'provenance, often introducing garbled hyphenation and encouraging citation hallucination.'),
    line('F1', 10.5, 54, 598, 'CitePane solves this by embedding a 100% offline academic reader directly inside the AI side pane.'),
    line('F1', 10.5, 54, 582, 'Drag-select any passage here and click "Quote to Prompt" (or press Alt+Q) to inject a structured'),
    line('F1', 10.5, 54, 566, 'citation pill with automatic file path, page number, and section attribution into your next prompt.'),

    // Interactive Callout Box
    '0.94 0.95 1.00 rg 54 494 487 54 re f',
    '0.31 0.27 0.90 RG 1 w 54 494 487 54 re S',
    '0.19 0.17 0.60 rg',
    line('F2', 10.5, 68, 530, 'Try It Now (3-Second Test):'),
    '0.15 0.18 0.25 rg',
    line('F1', 10, 68, 513, '1) Drag across the Abstract paragraph above   2) Click "Quote to Prompt" or press Alt+Q'),
    line('F1', 10, 68, 499, '3) Ask your AI assistant: "Summarize the core problem stated in this quoted passage."'),

    // Section 2: Methodology
    '0.22 0.25 0.32 rg',
    line('F2', 13, 54, 458, '2. Methodology & Provenance Preservation'),
    '0.10 0.12 0.16 rg',
    line('F1', 10.5, 54, 436, 'Unlike generic clipboard paste, CitePane attaches structured provenance metadata to every excerpt.'),
    line('F1', 10.5, 54, 420, 'For academic PDFs, end-of-line hyphenation (e.g., trans-former -> transformer) is normalized while'),
    line('F1', 10.5, 54, 404, 'preserving paragraph boundaries and linking each quote to its nearest PDF bookmark heading.'),
    line('F1', 10.5, 54, 384, 'Our context grounding score G(q, d) measures attribution fidelity across long-context queries:'),

    // Formula box
    '0.97 0.97 0.98 rg 90 342 415 30 re f',
    '0.80 0.83 0.88 RG 0.6 w 90 342 415 30 re S',
    '0.10 0.12 0.16 rg',
    line('F3', 11, 124, 353, 'G(q, d) = (1 / |Q|) * sum_{i=1..|Q|} I[page(q_i) == ref_page(d_i)]'),

    line('F1', 10.5, 54, 316, 'where Q denotes the set of user-selected passages and ref_page(d_i) is the ground-truth page index.'),
    line('F1', 10.5, 54, 300, 'By anchoring every prompt with exact page and heading tags, models avoid drifting across sections.'),

    // Footer
    '0.45 0.50 0.58 rg',
    line('F1', 9, 54, 48, 'CitePane QuickStart Sample Paper  -  Page 1 of 2  (Try Ctrl+F to search "Grounding" across pages)'),
  ];

  const page2Ops = [
    '0.31 0.27 0.90 rg 54 756 487 4 re f',
    '0.22 0.25 0.32 rg',
    line('F2', 13, 54, 724, '3. Experimental Results & Workflow Comparison'),
    '0.10 0.12 0.16 rg',
    line('F1', 10.5, 54, 702, 'Table 1 summarizes a representative reading benchmark across 20 multi-page research papers.'),
    line('F1', 10.5, 54, 686, 'Notice that CitePane achieves 100% offline privacy with sub-second passage-to-prompt turnaround.'),

    // Simple crisp Table
    '0.93 0.94 0.97 rg 54 646 487 22 re f',
    '0.75 0.78 0.85 RG 0.7 w 54 574 487 94 re S',
    '54 646 m 541 646 l S',
    '54 622 m 541 622 l S',
    '54 598 m 541 598 l S',
    '0.10 0.12 0.16 rg',
    line('F2', 10, 64, 653, 'Workflow Method'),
    line('F2', 10, 245, 653, 'Quote Time'),
    line('F2', 10, 345, 653, 'Page Provenance'),
    line('F2', 10, 455, 653, 'Offline Local'),

    line('F1', 10, 64, 630, 'Manual Copy + Window Switch'),
    line('F1', 10, 245, 630, '14.2 sec'),
    line('F1', 10, 345, 630, 'Manual / Error-prone'),
    line('F1', 10, 455, 630, 'Yes'),

    line('F1', 10, 64, 606, 'Cloud PDF Chat Upload'),
    line('F1', 10, 245, 606, '8.5 sec'),
    line('F1', 10, 345, 606, 'Approximate'),
    line('F1', 10, 455, 606, 'No (Uploads)'),

    '0.19 0.17 0.60 rg',
    line('F2', 10, 64, 582, 'CitePane Side-Pane Quoter'),
    line('F2', 10, 245, 582, '1.1 sec'),
    line('F2', 10, 345, 582, 'Exact Page + Section'),
    line('F2', 10, 455, 582, '100% Local'),

    // Section 4: Conclusion
    '0.22 0.25 0.32 rg',
    line('F2', 13, 54, 534, '4. Key Features to Test in CitePane v1.1'),
    '0.10 0.12 0.16 rg',
    line('F1', 10.5, 54, 512, '- Cross-Page Search (Ctrl+F): Search "Grounding" or "Table 1" across every page instantly.'),
    line('F1', 10.5, 54, 494, '- Eye-Care Reading Themes: Click the Sun/Sepia/Moon button in the PDF bar for night reading.'),
    line('F1', 10.5, 54, 476, '- Outline Navigation: Use the Outline dropdown above to jump directly to Section 1, 2, 3, or 4.'),
    line('F1', 10.5, 54, 458, '- Multi-Format Support: Open PDF, Markdown (with LaTeX math), Word (OMML), Excel, and PPT.'),
    line('F1', 10.5, 54, 434, 'Tip: Try switching UI language (EN / Chinese) inside the "..." menu in the top-right corner.'),

    '0.45 0.50 0.58 rg',
    line('F1', 9, 54, 48, 'CitePane QuickStart Sample Paper  -  Page 2 of 2  |  MIT Open-Core Edition'),
  ];

  const stream1 = buildTextStream(page1Ops);
  const stream2 = buildTextStream(page2Ops);

  const objects = [];
  const addObj = (body) => {
    objects.push(body);
    return objects.length;
  };

  // Reserve indices carefully:
  // 1: Catalog, 2: Pages, 3: Font F1 (Helvetica), 4: Font F2 (Helvetica-Bold), 5: Font F3 (Courier)
  // 6: Page 1, 7: Stream 1, 8: Page 2, 9: Stream 2
  // 10: Outlines root, 11..14: Outline items (Abstract, Methodology, Experiments, Key Features)
  addObj('<< /Type /Catalog /Pages 2 0 R /Outlines 10 0 R /PageMode /UseOutlines >>');
  addObj('<< /Type /Pages /Kids [6 0 R 8 0 R] /Count 2 >>');
  addObj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  addObj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>');
  addObj('<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>');
  addObj('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R >> >> /Contents 7 0 R >>');
  addObj(`<< /Length ${Buffer.byteLength(stream1, 'utf-8')} >>\nstream\n${stream1}endstream`);
  addObj('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R >> >> /Contents 9 0 R >>');
  addObj(`<< /Length ${Buffer.byteLength(stream2, 'utf-8')} >>\nstream\n${stream2}endstream`);

  // Outlines (Bookmarks) so PDF Outline dropdown & section attribution work out of the box!
  addObj('<< /Type /Outlines /First 11 0 R /Last 14 0 R /Count 4 >>');
  addObj('<< /Title (1. Abstract) /Parent 10 0 R /Next 12 0 R /Dest [6 0 R /XYZ 0 690 0] >>');
  addObj('<< /Title (2. Methodology & Provenance) /Parent 10 0 R /Prev 11 0 R /Next 13 0 R /Dest [6 0 R /XYZ 0 475 0] >>');
  addObj('<< /Title (3. Experimental Results) /Parent 10 0 R /Prev 12 0 R /Next 14 0 R /Dest [8 0 R /XYZ 0 740 0] >>');
  addObj('<< /Title (4. Key Features to Test) /Parent 10 0 R /Prev 13 0 R /Dest [8 0 R /XYZ 0 550 0] >>');

  const chunks = ['%PDF-1.4\n'];
  const offsets = [0];
  let bytePos = Buffer.byteLength(chunks[0], 'utf-8');

  for (let i = 0; i < objects.length; i++) {
    offsets.push(bytePos);
    const entry = `${i + 1} 0 obj\n${objects[i]}\nendobj\n`;
    chunks.push(entry);
    bytePos += Buffer.byteLength(entry, 'utf-8');
  }

  const xrefStart = bytePos;
  chunks.push(`xref\n0 ${objects.length + 1}\n`);
  chunks.push('0000000000 65535 f \n');
  for (let i = 1; i <= objects.length; i++) {
    chunks.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`);
  }
  chunks.push(`trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`);

  return Buffer.from(chunks.join(''), 'utf-8');
}

async function main() {
  await fs.mkdir(path.dirname(OUT_PATH), { recursive: true });
  const buf = makeSamplePdfBuffer();
  await fs.writeFile(OUT_PATH, buf);
  console.log(`Generated sample PDF: ${OUT_PATH} (${buf.length} bytes)`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
