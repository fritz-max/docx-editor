/**
 * Region-aware content-control (SDT) traversal.
 *
 * The original addressing API (`findContentControls`) only walked the document
 * body and only descended into block-level controls nested in other block-level
 * controls. That misses two whole classes of control that the parser already
 * round-trips: **inline** controls (run-level `w:sdt` inside a paragraph) and
 * any control living **inside a table cell** or in a **header/footer**.
 *
 * This module is the single traversal both discovery and mutation build on. It
 * visits every content control — block and inline — in document order, across
 * the body and (for a full {@link Document}) every header/footer part, and hands
 * each one a {@link ControlLocation}: a structured, unambiguous address that can
 * later be replayed to mutate exactly that control regardless of how deeply it
 * is nested in tables / controls / paragraphs.
 */

import type {
  Document,
  DocumentBody,
  BlockContent,
  BlockSdt,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  HeaderFooter,
} from '../types/document';
import { getRunText, getHyperlinkText } from './text-utils';

/** Which content tree a control lives in. Headers/footers are keyed by rId. */
export type ControlRegion =
  | { kind: 'body' }
  | { kind: 'header'; rId: string }
  | { kind: 'footer'; rId: string };

/**
 * One step in the descent from a region root to a control node.
 *
 * - `block` — index into a `BlockContent[]` (body, cell content, or a blockSdt's content).
 * - `cell` — descend into the `[row][col]` cell's content of the table at the
 *   preceding `block` step.
 * - `sdtContent` — descend into a blockSdt's `content`.
 * - `inline` — index into a `Paragraph.content[]` or an `InlineSdt.content[]`
 *   (both are flat inline arrays).
 */
export type LocationStep =
  | { kind: 'block'; index: number }
  | { kind: 'cell'; row: number; col: number }
  | { kind: 'sdtContent' }
  | { kind: 'inline'; index: number };

/** A structured, unambiguous address for a content control anywhere in a document. */
export interface ControlLocation {
  /** Body, or a specific header/footer part. */
  region: ControlRegion;
  /** Ordered steps from the region root to the control node. */
  steps: LocationStep[];
  /** True for an `InlineSdt`, false for a `BlockSdt`. */
  inline: boolean;
}

/** A visited control: either a block-level or an inline node, with its address. */
export type WalkControl =
  | { kind: 'block'; node: BlockSdt }
  | { kind: 'inline'; node: InlineSdt };

/** One control surfaced by {@link walkControls} / {@link walkAllControls}. */
export interface WalkVisit {
  control: WalkControl;
  location: ControlLocation;
  /** Nesting among content controls only (0 = not inside another control). */
  depth: number;
}

type Visit = (v: WalkVisit) => void;

/** Plain text of an inline control's content (runs, hyperlinks, nested controls). */
export function getInlineControlText(sdt: InlineSdt): string {
  const parts: string[] = [];
  for (const item of sdt.content) {
    if (item.type === 'run') parts.push(getRunText(item));
    else if (item.type === 'hyperlink') parts.push(getHyperlinkText(item));
    else if (item.type === 'inlineSdt') parts.push(getInlineControlText(item));
    else if (item.type === 'simpleField') {
      for (const c of item.content) {
        if (c.type === 'run') parts.push(getRunText(c));
        else if (c.type === 'hyperlink') parts.push(getHyperlinkText(c));
      }
    } else if (item.type === 'complexField') {
      for (const r of item.fieldResult) parts.push(getRunText(r));
    }
  }
  return parts.join('');
}

/** Visit the inline controls inside a paragraph's (or inline control's) content. */
function walkInlineContent(
  content: ParagraphContent[] | InlineSdt['content'],
  region: ControlRegion,
  baseSteps: LocationStep[],
  depth: number,
  visit: Visit
): void {
  for (let i = 0; i < content.length; i++) {
    const item = content[i];
    if (item.type === 'inlineSdt') {
      const steps = [...baseSteps, { kind: 'inline' as const, index: i }];
      visit({ control: { kind: 'inline', node: item }, location: { region, steps, inline: true }, depth });
      // Nested inline controls live inside this one's content.
      walkInlineContent(item.content, region, steps, depth + 1, visit);
    }
  }
}

function walkParagraph(
  para: Paragraph,
  region: ControlRegion,
  baseSteps: LocationStep[],
  depth: number,
  visit: Visit
): void {
  walkInlineContent(para.content, region, baseSteps, depth, visit);
}

/**
 * Visit every content control (block + inline) in a region's block list, in
 * document order. Recurses into tables (cell content), block-control content,
 * and paragraph inline content.
 */
export function walkControls(
  blocks: BlockContent[],
  region: ControlRegion,
  visit: Visit,
  baseSteps: LocationStep[] = [],
  depth = 0
): void {
  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const steps = [...baseSteps, { kind: 'block' as const, index: i }];
    if (block.type === 'paragraph') {
      walkParagraph(block, region, steps, depth, visit);
    } else if (block.type === 'table') {
      for (let r = 0; r < block.rows.length; r++) {
        const cells = block.rows[r].cells;
        for (let c = 0; c < cells.length; c++) {
          const cellSteps = [...steps, { kind: 'cell' as const, row: r, col: c }];
          walkControls(cells[c].content, region, visit, cellSteps, depth);
        }
      }
    } else if (block.type === 'blockSdt') {
      visit({ control: { kind: 'block', node: block }, location: { region, steps, inline: false }, depth });
      walkControls(block.content, region, visit, [...steps, { kind: 'sdtContent' }], depth + 1);
    }
  }
}

/** Iterate header/footer parts in a stable (rId-sorted) order. */
function* regionEntries(
  map: Map<string, HeaderFooter> | undefined,
  kind: 'header' | 'footer'
): Generator<{ region: ControlRegion; content: BlockContent[] }> {
  if (!map) return;
  for (const rId of [...map.keys()].sort()) {
    const hf = map.get(rId)!;
    yield { region: { kind, rId }, content: hf.content };
  }
}

/**
 * Visit every content control in a whole document: the body first, then every
 * header part, then every footer part (each in rId order). When given a bare
 * {@link DocumentBody} (no package) only the body is walked — headers/footers
 * are unreachable, matching the historical body-only behavior.
 */
export function walkAllControls(
  input: Document | DocumentBody,
  visit: Visit,
  opts: { includeHeadersFooters?: boolean; region?: ControlRegion } = {}
): void {
  const isDoc = 'package' in input;
  const body: DocumentBody = isDoc ? input.package.document : input;
  const only = opts.region;

  const inRegion = (r: ControlRegion): boolean =>
    !only ||
    (only.kind === r.kind && (only.kind === 'body' || (only as { rId: string }).rId === (r as { rId: string }).rId));

  if (inRegion({ kind: 'body' })) {
    walkControls(body.content, { kind: 'body' }, visit);
  }
  if (isDoc && opts.includeHeadersFooters !== false) {
    for (const { region, content } of regionEntries(input.package.headers, 'header')) {
      if (inRegion(region)) walkControls(content, region, visit);
    }
    for (const { region, content } of regionEntries(input.package.footers, 'footer')) {
      if (inRegion(region)) walkControls(content, region, visit);
    }
  }
}

/**
 * Back-compat body-block path: the block-index path the original walker
 * produced, valid ONLY for body controls reachable purely through block /
 * sdtContent steps (i.e. exactly the set the old API discovered). Returns
 * `undefined` for inline, in-cell, or header/footer controls.
 */
export function bodyBlockPath(location: ControlLocation): number[] | undefined {
  if (location.region.kind !== 'body') return undefined;
  const path: number[] = [];
  for (const step of location.steps) {
    if (step.kind === 'block') path.push(step.index);
    else if (step.kind === 'sdtContent') continue;
    else return undefined; // a cell or inline step → not a pure block path
  }
  return path;
}
