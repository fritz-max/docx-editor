/**
 * Rapid-iteration harness for "content controls everywhere" — discovering,
 * wrapping, and filling inline content controls anywhere in a document
 * (including inside table cells), exercised against a real legal-contract
 * template plus small synthetic fixtures.
 *
 * Run just this file for sub-second feedback:
 *   bun test packages/core/src/agent/__tests__/wrapContentControls.test.ts
 */

import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, test } from 'bun:test';

import { parseDocx } from '../../docx/parser';
import { createDocx } from '../../docx/rezip';
import { findContentControl, findContentControls, setContentControlContent } from '../contentControls';
import { setContentControlValue } from '../contentControlValues';
import { wrapMatchesInContentControls } from '../wrapContentControl';
import type { Document } from '../../types/document';
import type { ControlLocation } from '../sdtWalk';

/** Placeholder pattern: bracketed text like `[INSERT]` / `[PLEASE SELECT…]`. */
const PLACEHOLDER = /\[[^\]]+\]/g;

const FIXTURES = join(import.meta.dir, '../../../../../e2e/fixtures');

async function load(name: string): Promise<Document> {
  const buf = readFileSync(join(FIXTURES, name));
  return parseDocx(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
}

/** True if the control's address descends through a table cell. */
function isInCell(location: ControlLocation): boolean {
  return location.steps.some((s) => s.kind === 'cell');
}

describe('discovery: inline controls in body (synthetic fixture)', () => {
  test('finds the inline checkbox controls the old API missed', async () => {
    const doc = await load('inline-checkbox-controls.docx');
    const all = findContentControls(doc);
    // 5 inline SDTs in this fixture, all checkboxes.
    expect(all.length).toBe(5);
    expect(all.every((c) => c.kind === 'inline')).toBe(true);
    expect(all.every((c) => c.sdtType === 'checkbox')).toBe(true);
    // Every control still carries a block-index path (to its containing block).
    expect(all.every((c) => Array.isArray(c.path))).toBe(true);
  });

  test('includeInline:false restores the old block-only behavior', async () => {
    const doc = await load('inline-checkbox-controls.docx');
    expect(findContentControls(doc, {}, { includeInline: false }).length).toBe(0);
  });
});

describe('discovery: inline controls inside table cells (real template)', () => {
  test('discovers the in-table checkbox controls with a cell location', async () => {
    const doc = await load('bw_euGlobalSupplyOfServices.docx');
    const all = findContentControls(doc);
    // The document ships with inline checkbox controls living inside table cells.
    const checkboxes = all.filter((c) => c.sdtType === 'checkbox');
    expect(checkboxes.length).toBeGreaterThanOrEqual(3);
    // Every one of them must be inline and addressed through a table cell —
    // exactly the controls the old body-block-only API reported as "not found".
    expect(checkboxes.every((c) => c.kind === 'inline')).toBe(true);
    expect(checkboxes.some((c) => isInCell(c.location))).toBe(true);
  });
});

describe('wrap: turn bracketed placeholders into fillable controls (real template)', () => {
  test('wraps placeholders everywhere and they survive a save → reparse round-trip', async () => {
    const doc = await load('bw_euGlobalSupplyOfServices.docx');
    let n = 0;
    const { doc: templated, wrapped } = wrapMatchesInContentControls(doc, PLACEHOLDER, (m) => ({
      tag: `ph-${n++}`,
      alias: m.text.slice(0, 40),
      sdtType: 'richText',
      showingPlaceholder: true,
    }));

    // The document is dense with bracketed placeholders, most inside tables.
    expect(wrapped).toBeGreaterThan(40);

    // Every wrapped control is discoverable by its tag, in-memory…
    const tagged = findContentControls(templated, {}).filter((c) => c.tag?.startsWith('ph-'));
    expect(tagged.length).toBe(wrapped);

    // …and after a full DOCX round-trip.
    const bytes = await createDocx(templated);
    const reparsed = await parseDocx(bytes);
    const afterTrip = findContentControls(reparsed, {}).filter((c) => c.tag?.startsWith('ph-'));
    expect(afterTrip.length).toBe(wrapped);

    // The bulk of them live inside table cells — exactly the controls the old
    // top-level-only API could neither create nor find.
    const inCells = afterTrip.filter((c) => c.location.steps.some((s) => s.kind === 'cell'));
    expect(inCells.length).toBeGreaterThan(30);

    // A specific placeholder is now an addressable control carrying its text.
    const insert = afterTrip.find((c) => c.text === '[INSERT]');
    expect(insert).toBeDefined();
    expect(insert!.kind).toBe('inline');
  });

  test('does not disturb the controls the document already had', async () => {
    const doc = await load('bw_euGlobalSupplyOfServices.docx');
    const before = findContentControls(doc).filter((c) => c.sdtType === 'checkbox').length;
    const { doc: templated } = wrapMatchesInContentControls(doc, PLACEHOLDER, () => ({
      tag: 't',
      sdtType: 'richText',
    }));
    const after = findContentControls(templated).filter((c) => c.sdtType === 'checkbox').length;
    expect(after).toBe(before);
  });
});

describe('fill: edit inline controls living inside table cells (the M3 gap)', () => {
  test('fill a wrapped in-cell placeholder by tag, surviving a round-trip', async () => {
    const doc = await load('bw_euGlobalSupplyOfServices.docx');
    let n = 0;
    const { doc: templated } = wrapMatchesInContentControls(doc, PLACEHOLDER, (m) => ({
      tag: `ph-${n++}`,
      alias: m.text.slice(0, 40),
      sdtType: 'richText',
      showingPlaceholder: true,
    }));

    // Pick a placeholder that the address proves is inside a table cell.
    const target = findContentControls(templated)
      .filter((c) => c.tag?.startsWith('ph-'))
      .find((c) => c.location.steps.some((s) => s.kind === 'cell'))!;
    expect(target).toBeDefined();

    const filled = setContentControlContent(templated, { tag: target.tag! }, 'Acme Corporation Ltd');

    const bytes = await createDocx(filled);
    const reparsed = await parseDocx(bytes);
    const after = findContentControl(reparsed, { tag: target.tag! })!;
    expect(after.text).toBe('Acme Corporation Ltd');
    expect(after.showingPlaceholder).toBeFalsy(); // placeholder flag cleared on write
    // Untouched siblings remain.
    expect(findContentControls(reparsed).filter((c) => c.tag?.startsWith('ph-')).length).toBe(n);
  });

  test('toggle an existing in-cell checkbox by id, surviving a round-trip', async () => {
    const doc = await load('bw_euGlobalSupplyOfServices.docx');
    const checkbox = findContentControls(doc).find((c) => c.sdtType === 'checkbox' && c.id != null)!;
    expect(checkbox).toBeDefined();
    expect(checkbox.checked).toBeFalsy();

    const toggled = setContentControlValue(doc, { id: checkbox.id! }, { kind: 'checkbox', checked: true });
    const reparsed = await parseDocx(await createDocx(toggled));
    expect(findContentControl(reparsed, { id: checkbox.id! })!.checked).toBe(true);
  });
});

describe('corpus: every BW template wraps + round-trips consistently', () => {
  const fixtures = readdirSync(FIXTURES)
    .filter((f) => f.startsWith('bw_') && f.endsWith('.docx'))
    .sort();

  test('the BW corpus is present', () => {
    expect(fixtures.length).toBeGreaterThanOrEqual(11);
  });

  for (const file of fixtures) {
    test(`${file}: placeholders wrap, are addressable, and survive a round-trip`, async () => {
      const doc = await load(file);
      let n = 0;
      const { doc: templated, wrapped } = wrapMatchesInContentControls(doc, PLACEHOLDER, () => ({
        tag: `ph-${n++}`,
        sdtType: 'richText',
        showingPlaceholder: true,
      }));
      // Every BW fixture is a real contract template, so it has placeholders.
      expect(wrapped).toBeGreaterThan(0);
      // Each wrapped control is addressable by its unique tag, in-memory…
      const inMem = findContentControls(templated).filter((c) => c.tag?.startsWith('ph-'));
      expect(inMem.length).toBe(wrapped);
      // …and all of them survive a full save → reparse round-trip.
      const reparsed = await parseDocx(await createDocx(templated));
      const afterTrip = findContentControls(reparsed).filter((c) => c.tag?.startsWith('ph-'));
      expect(afterTrip.length).toBe(wrapped);
    });
  }

  test('table templates yield in-cell controls; NoTables variants yield none', async () => {
    const wrapAll = async (file: string) => {
      let n = 0;
      const { doc } = wrapMatchesInContentControls(await load(file), PLACEHOLDER, () => ({
        tag: `ph-${n++}`,
        sdtType: 'richText',
      }));
      return findContentControls(doc).filter((c) => c.tag?.startsWith('ph-') && isInCell(c.location));
    };
    expect((await wrapAll('bw_apsSupplyOfServices.docx')).length).toBeGreaterThan(0);
    expect((await wrapAll('bw_noTablesApsSupplyOfServices.docx')).length).toBe(0);
  });
});

describe('back-compat: block controls keep their path/depth', () => {
  test('comprehensive fixture still reports 11 block controls with paths', async () => {
    const doc = await load('block-sdt-comprehensive.docx');
    const all = findContentControls(doc);
    expect(all.length).toBe(11);
    expect(all.every((c) => c.kind === 'block')).toBe(true);
    // Body block controls retain the block-index path.
    expect(all.every((c) => Array.isArray(c.path))).toBe(true);
  });
});
