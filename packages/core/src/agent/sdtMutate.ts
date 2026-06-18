/**
 * Location-based mutation for content controls.
 *
 * Discovery ({@link walkAllControls}) hands back a {@link ControlLocation} for
 * every control. This module replays that address to edit exactly that control —
 * block or inline, in the body, a table cell, nested in another control, or in a
 * header/footer part — by rebuilding only the spine of the tree it touches.
 * Pure: returns a new {@link Document}.
 *
 * It is deliberately predicate-based (not filter-based) so it has no dependency
 * on `contentControls`; the public, filter-driven mutators there call into here.
 */

import type {
  Document,
  DocumentBody,
  BlockContent,
  BlockSdt,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Table,
} from '../types/document';
import {
  walkAllControls,
  type ControlLocation,
  type LocationStep,
  type WalkControl,
} from './sdtWalk';

/** Replace the control at a block step with 0..n blocks. */
export type BlockOp = (control: BlockSdt) => BlockContent[];
/** Replace the control at an inline step with 0..n inline items. */
export type InlineOp = (control: InlineSdt) => InlineSdt['content'];

/** The first control (in document order) satisfying `predicate`, with its address. */
export function locateFirstControl(
  input: Document | DocumentBody,
  predicate: (control: WalkControl) => boolean
): { location: ControlLocation; control: WalkControl } | undefined {
  let found: { location: ControlLocation; control: WalkControl } | undefined;
  walkAllControls(input, (visit) => {
    if (found) return;
    if (predicate(visit.control)) found = { location: visit.location, control: visit.control };
  });
  return found;
}

function replaceAt<T>(arr: readonly T[], index: number, value: T): T[] {
  const out = arr.slice();
  out[index] = value;
  return out;
}

function spliceAt<T>(arr: readonly T[], index: number, items: readonly T[]): T[] {
  return [...arr.slice(0, index), ...items, ...arr.slice(index + 1)];
}

/**
 * Apply `ops` to the control addressed by `location`, returning a new document.
 * Exactly one of `ops.block` / `ops.inline` is invoked, matching the located
 * control's kind. Throws if the address doesn't resolve to the expected node
 * shape (a programming error — locations come from the same walker).
 */
export function applyAtLocation(
  doc: Document,
  location: ControlLocation,
  ops: { block?: BlockOp; inline?: InlineOp }
): Document {
  const editInline = (content: ParagraphContent[], steps: LocationStep[]): ParagraphContent[] => {
    const step = steps[0];
    if (step.kind !== 'inline') throw new Error(`expected inline step, got ${step.kind}`);
    const item = content[step.index];
    const rest = steps.slice(1);
    if (rest.length === 0) {
      if (item.type !== 'inlineSdt') throw new Error('inline location is not an inlineSdt');
      if (!ops.inline) throw new Error('no inline op for an inline control');
      return spliceAt(content, step.index, ops.inline(item));
    }
    if (item.type !== 'inlineSdt') throw new Error('inline path descends through a non-inlineSdt');
    // Recurse into the nested control's content. Its element type is narrower
    // than ParagraphContent, but only ever holds inline-content items, so the
    // cast back is sound by construction.
    const inner = editInline(item.content as ParagraphContent[], rest) as InlineSdt['content'];
    return replaceAt(content, step.index, { ...item, content: inner });
  };

  const editCell = (table: Table, row: number, col: number, steps: LocationStep[]): Table => {
    const r = table.rows[row];
    const cell = r.cells[col];
    const newContent = editBlocks(cell.content as BlockContent[], steps) as (Paragraph | Table)[];
    const newCells = replaceAt(r.cells, col, { ...cell, content: newContent });
    return { ...table, rows: replaceAt(table.rows, row, { ...r, cells: newCells }) };
  };

  const editBlocks = (blocks: BlockContent[], steps: LocationStep[]): BlockContent[] => {
    const step = steps[0];
    if (step.kind !== 'block') throw new Error(`expected block step, got ${step.kind}`);
    const block = blocks[step.index];
    const rest = steps.slice(1);

    if (rest.length === 0) {
      if (block.type !== 'blockSdt') throw new Error('block location is not a blockSdt');
      if (!ops.block) throw new Error('no block op for a block control');
      return spliceAt(blocks, step.index, ops.block(block));
    }

    const next = rest[0];
    if (next.kind === 'sdtContent') {
      if (block.type !== 'blockSdt') throw new Error('sdtContent step on a non-blockSdt');
      return replaceAt(blocks, step.index, {
        ...block,
        content: editBlocks(block.content, rest.slice(1)),
      });
    }
    if (next.kind === 'cell') {
      if (block.type !== 'table') throw new Error('cell step on a non-table');
      return replaceAt(blocks, step.index, editCell(block, next.row, next.col, rest.slice(1)));
    }
    if (next.kind === 'inline') {
      if (block.type !== 'paragraph') throw new Error('inline step on a non-paragraph');
      return replaceAt(blocks, step.index, { ...block, content: editInline(block.content, rest) });
    }
    throw new Error(`unexpected step after block: ${next.kind}`);
  };

  const region = location.region;
  if (region.kind === 'body') {
    const content = editBlocks(doc.package.document.content, location.steps);
    return { ...doc, package: { ...doc.package, document: { ...doc.package.document, content } } };
  }

  const map = region.kind === 'header' ? doc.package.headers : doc.package.footers;
  const hf = map?.get(region.rId);
  if (!map || !hf) throw new Error(`region ${region.kind}:${region.rId} not found`);
  const nextMap = new Map(map);
  nextMap.set(region.rId, { ...hf, content: editBlocks(hf.content, location.steps) });
  return {
    ...doc,
    package: {
      ...doc.package,
      ...(region.kind === 'header' ? { headers: nextMap } : { footers: nextMap }),
    },
  };
}
