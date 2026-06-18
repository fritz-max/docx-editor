#!/usr/bin/env bun
/**
 * Turn a .docx into a fillable template.
 *
 *   bun scripts/make-template.ts <input.docx> [outputDir]
 *
 * Finds every bracketed `[…]` placeholder, wraps each in an inline content
 * control (tagged `f1`, `f2`, …), and writes two files next to the input (or in
 * `outputDir`):
 *   - `<name>.template.docx` — the document with addressable content controls
 *   - `<name>.fields.json`   — one entry per field with an inferred data type
 *                              (text / date / select / checkbox), for a UI to
 *                              render typed inputs and fill the controls by tag.
 *
 * The controls themselves stay `richText` (so they fill via plain text); the
 * data type is metadata the form UI uses to pick the right input + formatting.
 */

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';

import { parseDocx } from '../packages/core/src/docx/parser';
import { createDocx } from '../packages/core/src/docx/rezip';
import { findContentControls } from '../packages/core/src/agent/contentControls';
import { wrapMatchesInContentControls } from '../packages/core/src/agent/wrapContentControl';

type FieldType = 'text' | 'date' | 'select' | 'checkbox';

interface FieldMeta {
  type: FieldType;
  options?: string[];
  dateFormat?: string;
  trueLabel?: string;
  falseLabel?: string;
}

/** Best-effort data type for a placeholder, from its text. Tweak the JSON after. */
function inferType(text: string): FieldMeta {
  const t = text.toLowerCase();
  if (/\byes\b|\bno\b|please (delete|see)|tick|check box|☐|☒/.test(t)) {
    return { type: 'checkbox', trueLabel: 'Yes', falseLabel: 'No' };
  }
  if (/\bdate\b|first day|last day|\bday of\b|effective|commencement|\bterm\b/.test(t)) {
    return { type: 'date', dateFormat: 'd MMMM yyyy' };
  }
  if (/please select|as applicable|insert\/delete|select as/.test(t)) {
    return { type: 'select', options: ['Option A', 'Option B', 'N/A'] };
  }
  return { type: 'text' };
}

/** Shorten a placeholder into a human label for the form. */
function toLabel(text: string): string {
  const inner = text.replace(/^\[|\]$/g, '').trim();
  const clean = inner.replace(/^(INSERT|PLEASE)\b[:\s]*/i, '').trim() || inner;
  return clean.length > 60 ? `${clean.slice(0, 57)}…` : clean;
}

async function main() {
  const input = process.argv[2];
  if (!input) {
    console.error('Usage: bun scripts/make-template.ts <input.docx> [outputDir]');
    process.exit(1);
  }
  const outDir = process.argv[3] ?? dirname(input);
  mkdirSync(outDir, { recursive: true });

  const buf = readFileSync(input);
  const doc = await parseDocx(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));

  const meta = new Map<string, FieldMeta>();
  let n = 1;
  const { doc: templated, wrapped } = wrapMatchesInContentControls(doc, /\[[^\]]+\]/g, (m) => {
    const tag = `f${n++}`;
    meta.set(tag, inferType(m.text));
    return { tag, alias: toLabel(m.text), sdtType: 'richText', showingPlaceholder: true };
  });

  // Re-read in document order so the form's fields follow the document.
  const fields = findContentControls(templated)
    .filter((c) => c.tag && meta.has(c.tag))
    .map((c) => ({
      tag: c.tag!,
      label: c.alias ?? c.tag!,
      placeholder: c.text,
      ...meta.get(c.tag!)!,
    }));

  const bytes = await createDocx(templated);
  const base = basename(input).replace(/\.docx$/i, '');
  const docxOut = join(outDir, `${base}.template.docx`);
  const jsonOut = join(outDir, `${base}.fields.json`);
  writeFileSync(docxOut, Buffer.from(bytes));
  writeFileSync(jsonOut, JSON.stringify({ version: 1, source: basename(input), fields }, null, 2));

  const byType = fields.reduce<Record<string, number>>((acc, f) => {
    acc[f.type] = (acc[f.type] ?? 0) + 1;
    return acc;
  }, {});
  console.log(`Wrapped ${wrapped} placeholders → ${fields.length} fields`);
  console.log(
    `  types: ${Object.entries(byType)
      .map(([k, v]) => `${k}=${v}`)
      .join(', ')}`
  );
  console.log(`  ${docxOut}`);
  console.log(`  ${jsonOut}`);
}

void main();
