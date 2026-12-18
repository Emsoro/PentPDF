// Compare PentPdf's --selftest span dump with the docx-editor core oracle.
//
// Usage:
//   node compare.mjs [pentSpansJson] [oracleDir]
//
// Defaults:
//   pentSpansJson = ../../build/docx-spans.json
//   oracleDir     = ./oracle-output
//
// Coordinates are normalized by each engine's own page size before comparison:
// PentPdf renders reflow pages fitted to the reader pane, while the oracle uses
// the fixed measurer's A4 sheet. This compares layout ORDER and RELATIVE geometry,
// not pixel-identical Word fidelity.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, '../..');
const pentPath = path.resolve(process.argv[2] || path.join(repoRoot, 'build/docx-spans.json'));
const oracleDir = path.resolve(process.argv[3] || path.join(here, 'oracle-output'));

const pentSpans = JSON.parse(fs.readFileSync(pentPath, 'utf8'));
const byText = new Map();
const pentPageText = new Map();
const pentPages = new Map();
for (const s of pentSpans) {
  if (!s.text || !s.text.trim()) continue;
  const key = `${s.fixture}\u0000${s.page}\u0000${s.text}`;
  if (!byText.has(key)) byText.set(key, []);
  byText.get(key).push(s);

  const pageKey = `${s.fixture}\u0000${s.page}`;
  pentPageText.set(pageKey, (pentPageText.get(pageKey) ?? '') + s.text);
  pentPages.set(s.fixture, Math.max(pentPages.get(s.fixture) ?? 0, Number(s.page) || 0));
}

const round = (v) => Math.round((Number(v) || 0) * 1000) / 1000;
const median = (values) => {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >> 1;
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
};

const report = [];
const files = fs.readdirSync(oracleDir).filter((f) => f.endsWith('.oracle.json')).sort();
for (const file of files) {
  const oracle = JSON.parse(fs.readFileSync(path.join(oracleDir, file), 'utf8'));
  if (!Array.isArray(oracle.spans)) continue;
  const missingInPent = [];
  const deltas = [];
  let matched = 0;
  let oracleTextCount = 0;
  let textCovered = 0;

  for (const o of oracle.spans) {
    if (!o.text || !o.text.trim()) continue;
    ++oracleTextCount;
    const pageText = pentPageText.get(`${o.fixture}\u0000${o.page}`) ?? '';
    if (pageText.includes(o.text)) ++textCovered;
    const key = `${o.fixture}\u0000${o.page}\u0000${o.text}`;
    const candidates = byText.get(key) ?? [];
    if (!candidates.length) {
      missingInPent.push({ page: o.page, text: o.text });
      continue;
    }
    const p = candidates.shift();
    ++matched;
    const oPageW = Number(o.pageW) || 1;
    const oPageH = Number(o.pageH) || 1;
    const pPageW = Number(p.pageW) || 1;
    const pPageH = Number(p.pageH) || 1;
    const mappedX = (Number(o.x) / oPageW) * pPageW;
    const mappedY = (Number(o.y) / oPageH) * pPageH;
    deltas.push({
      dx: round(mappedX - Number(p.x)),
      dy: round(mappedY - Number(p.y)),
      dwRatio: round((Number(o.w) / oPageW) / (Number(p.w) / pPageW || 1)),
      dhRatio: round((Number(o.h) / oPageH) / (Number(p.h) / pPageH || 1)),
    });
  }

  const leftovers = [];
  for (const [key, list] of byText) {
    const [fixture, page, text] = key.split('\u0000');
    if (fixture !== oracle.fixture) continue;
    for (const p of list) leftovers.push({ page: Number(page), text });
  }

  report.push({
    fixture: oracle.fixture,
    oraclePages: oracle.pages ?? 0,
    pentPages: pentPages.get(oracle.fixture) ?? 0,
    oracleSpans: oracle.spans.length,
    matched,
    textCoverage: oracleTextCount ? round(textCovered / oracleTextCount) : 0,
    missingInPent,
    extraInPent: leftovers,
    medianDx: median(deltas.map((d) => d.dx)),
    medianDy: median(deltas.map((d) => d.dy)),
    medianWidthRatio: median(deltas.map((d) => d.dwRatio)),
    medianHeightRatio: median(deltas.map((d) => d.dhRatio)),
  });
}

const outPath = path.join(oracleDir, 'comparison.json');
fs.writeFileSync(outPath, JSON.stringify(report, null, 2) + '\n');
for (const r of report) {
  process.stdout.write(
    `${r.fixture}: pages=${r.oraclePages}/${r.pentPages} oracleSpans=${r.oracleSpans} ` +
      `matched=${r.matched} textCoverage=${r.textCoverage} ` +
      `medianDx=${r.medianDx} medianDy=${r.medianDy} ` +
      `wRatio=${r.medianWidthRatio} hRatio=${r.medianHeightRatio}\n`
  );
}
process.stdout.write(`report=${outPath}\n`);
