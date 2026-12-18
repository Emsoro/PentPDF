// Development-only DOCX layout oracle.
//
// Uses @docx-editor.dev/core (Apache-2.0, packages/core only) to open a DOCX with
// its headless OOXML package reader and lay it out with a fixed measurer. This
// never ships with PentPdf; it only produces JSON geometry that compare.mjs can
// compare with PentPdf's --selftest span dump.
//
// Usage:
//   node oracle.mjs [file.docx ...] [-o outputDir]
// With no file arguments, all python-mammoth fixtures in
// ../../tests/fixtures/mammoth are used.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readOoxmlPackage } from '@docx-editor.dev/core/store';
import {
  buildNumberingIndex,
  buildStyleCascadeTable,
  createFixedMeasurer,
  layoutSemanticDocument,
  paragraphFragmentsOf,
} from '@docx-editor.dev/core/layout';

const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, '../..');
const defaultDir = path.join(repoRoot, 'tests/fixtures/mammoth');

const args = process.argv.slice(2);
let outputDir = path.join(here, 'oracle-output');
const files = [];
for (let i = 0; i < args.length; ++i) {
  if (args[i] === '-o' || args[i] === '--output') {
    outputDir = path.resolve(args[++i]);
  } else if (!args[i].startsWith('-')) {
    files.push(path.resolve(args[i]));
  }
}
if (files.length === 0) {
  for (const name of fs.readdirSync(defaultDir).sort()) {
    if (name.toLowerCase().endsWith('.docx')) files.push(path.join(defaultDir, name));
  }
}
fs.mkdirSync(outputDir, { recursive: true });

const part = (pkg, name) => pkg.parts.get(name);
const root = (pkg, name) => part(pkg, name)?.root ?? null;
const round = (v) => Math.round((Number(v) || 0) * 1000) / 1000;

function layoutOne(file) {
  const bytes = new Uint8Array(fs.readFileSync(file));
  const opened = readOoxmlPackage(bytes);
  if (!opened.ok) return { fixture: path.basename(file), error: String(opened.reason) };

  const pkg = opened.package;
  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (!main) return { fixture: path.basename(file), error: 'missing main document part' };

  const stylesRoot = root(pkg, '/word/styles.xml');
  const numberingRoot = root(pkg, '/word/numbering.xml');
  const settingsRoot = root(pkg, '/word/settings.xml');
  const options = {
    measurer: createFixedMeasurer(6, 14),
    producer: 'pentpdf-docx-oracle/1.0',
    drawingLayoutEpoch: 'stable',
    projectionEpoch: 'stable',
    styleCascade: buildStyleCascadeTable(
      stylesRoot,
      undefined,
      settingsRoot,
      null
    ),
    numberingIndex: buildNumberingIndex(numberingRoot),
  };

  const layout = layoutSemanticDocument(main, 0, options);
  const spans = [];
  for (let p = 0; p < layout.pages.length; ++p) {
    const page = layout.pages[p];
    for (const fragment of paragraphFragmentsOf(page)) {
      for (const line of fragment.lines ?? []) {
        for (const span of line.spans ?? []) {
          if (!span.text) continue;
          const box = span.box ?? { x: 0, y: 0, width: 0, height: 0 };
          spans.push({
            fixture: path.basename(file),
            page: p + 1,
            text: span.text,
            x: round(box.x),
            y: round(box.y),
            w: round(box.width),
            h: round(box.height),
            lineX: round(line.box?.x),
            lineY: round(line.box?.y),
            pageW: round(page.box?.width),
            pageH: round(page.box?.height),
            source: 'docx-editor-core',
          });
        }
      }
    }
  }
  return {
    fixture: path.basename(file),
    pages: layout.pages.length,
    spans,
  };
}

const summary = [];
for (const file of files) {
  try {
    const result = layoutOne(file);
    summary.push({ fixture: result.fixture, pages: result.pages ?? 0, error: result.error ?? null, spans: result.spans?.length ?? 0 });
    const out = path.join(outputDir, path.basename(file, path.extname(file)) + '.oracle.json');
    fs.writeFileSync(out, JSON.stringify(result, null, 2) + '\n');
  } catch (e) {
    summary.push({ fixture: path.basename(file), pages: 0, error: e?.stack || String(e), spans: 0 });
  }
}
fs.writeFileSync(path.join(outputDir, 'summary.json'), JSON.stringify(summary, null, 2) + '\n');
for (const row of summary) {
  process.stdout.write(`${row.fixture}: pages=${row.pages} spans=${row.spans}${row.error ? ` error=${row.error}` : ''}\n`);
}
