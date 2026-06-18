/**
 * Template-creation API: scan a document for placeholder text and wrap each
 * match in a new inline content control carrying a tag/alias. This is the
 * "turn a Word document into a fillable template" primitive — the inverse of
 * the fill side (`setContentControlContent` / `setContentControlValue`).
 *
 * Works anywhere a paragraph lives: the body, inside table cells, inside other
 * controls, and in header/footer parts. Pure: returns a new {@link Document}.
 */

import type {
  Document,
  BlockContent,
  Paragraph,
  Table,
  HeaderFooter,
  SdtType,
  SdtProperties,
} from '../types/document';
import { getParagraphText } from './text-utils';
import { walkAllControls, type ControlRegion } from './sdtWalk';
import { wrapRangeInParagraph, WrapRangeError } from './paragraphTextRange';

export { WrapRangeError } from './paragraphTextRange';

/** Properties for a control created by the wrap API. */
export interface WrapProps {
  /** Developer identifier (`w:tag`). */
  tag?: string;
  /** Friendly name (`w:alias`). */
  alias?: string;
  /** Control type (default `richText`). */
  sdtType?: SdtType;
  /** Lock setting (`w:lock`). */
  lock?: SdtProperties['lock'];
  /** Mark the wrapped text as placeholder (`w:showingPlcHdr`). */
  showingPlaceholder?: boolean;
}

/** A text match handed to the caller's `propsFactory`. */
export interface WrapMatch {
  /** The matched text. */
  text: string;
  /** Start offset within the paragraph's plain text. */
  start: number;
  /** End offset (exclusive). */
  end: number;
  /** Regex capture groups (empty for a function matcher). */
  groups: string[];
  /** Which content tree the paragraph lives in. */
  region: ControlRegion;
}

/**
 * How to find placeholder ranges. A `RegExp` (global or not) matches the
 * paragraph's plain text; a function returns explicit `[start, end)` ranges for
 * full control (e.g. NLP-driven detection).
 */
export type RangeMatcher =
  | RegExp
  | ((text: string, ctx: { region: ControlRegion }) => Array<{ start: number; end: number }>);

/** Options for {@link wrapMatchesInContentControls}. */
export interface WrapMatchesOptions {
  /** Restrict wrapping to one region. */
  region?: ControlRegion;
  /** Include header/footer parts. Default `true`. */
  includeHeadersFooters?: boolean;
}

function sameRegion(a: ControlRegion, b: ControlRegion): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === 'body') return true;
  return (a as { rId: string }).rId === (b as { rId: string }).rId;
}

type ParaFn = (para: Paragraph, ctx: { region: ControlRegion }) => Paragraph;

function mapBlocks(blocks: BlockContent[], region: ControlRegion, fn: ParaFn): BlockContent[] {
  return blocks.map((block) => {
    if (block.type === 'paragraph') return fn(block, { region });
    if (block.type === 'table') return mapTable(block, region, fn);
    if (block.type === 'blockSdt') return { ...block, content: mapBlocks(block.content, region, fn) };
    return block;
  });
}

function mapTable(table: Table, region: ControlRegion, fn: ParaFn): Table {
  return {
    ...table,
    rows: table.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        // Cell content stays (Paragraph | Table)[]: we only rewrite paragraphs
        // and recurse tables, never introducing a block-level control here.
        content: mapBlocks(cell.content, region, fn) as (Paragraph | Table)[],
      })),
    })),
  };
}

function mapHFMap(
  map: Map<string, HeaderFooter> | undefined,
  kind: 'header' | 'footer',
  fn: ParaFn,
  inRegion: (r: ControlRegion) => boolean
): Map<string, HeaderFooter> | undefined {
  if (!map) return map;
  const next = new Map<string, HeaderFooter>();
  for (const [rId, hf] of map) {
    const region: ControlRegion = { kind, rId };
    next.set(rId, inRegion(region) ? { ...hf, content: mapBlocks(hf.content, region, fn) } : hf);
  }
  return next;
}

/**
 * Apply `fn` to every paragraph in the document (body, table cells, control
 * content, and — unless excluded — header/footer parts), returning a new
 * {@link Document}. Pure; untouched parts keep their identity.
 */
export function mapParagraphsInDoc(
  doc: Document,
  fn: ParaFn,
  opts: { region?: ControlRegion; includeHeadersFooters?: boolean } = {}
): Document {
  const inRegion = (r: ControlRegion): boolean => !opts.region || sameRegion(opts.region, r);
  const body = inRegion({ kind: 'body' })
    ? mapBlocks(doc.package.document.content, { kind: 'body' }, fn)
    : doc.package.document.content;
  const includeHF = opts.includeHeadersFooters !== false;
  return {
    ...doc,
    package: {
      ...doc.package,
      document: { ...doc.package.document, content: body },
      headers: includeHF ? mapHFMap(doc.package.headers, 'header', fn, inRegion) : doc.package.headers,
      footers: includeHF ? mapHFMap(doc.package.footers, 'footer', fn, inRegion) : doc.package.footers,
    },
  };
}

/** Highest content-control `w:id` anywhere in the document (0 if none/negative). */
function maxControlIdInDoc(doc: Document): number {
  let max = 0;
  walkAllControls(doc, ({ control }) => {
    const id = control.node.properties.id;
    if (typeof id === 'number' && id > max) max = id;
  });
  return max;
}

function buildProps(wp: WrapProps, id: number): SdtProperties {
  // No rawPropertiesXml: the serializer synthesizes a clean, sequence-valid
  // w:sdtPr from these fields (including the w:id we mint here).
  return {
    sdtType: wp.sdtType ?? 'richText',
    id,
    tag: wp.tag,
    alias: wp.alias,
    lock: wp.lock,
    showingPlaceholder: wp.showingPlaceholder,
  };
}

interface Range {
  start: number;
  end: number;
  groups: string[];
}

function computeRanges(text: string, matcher: RangeMatcher, region: ControlRegion): Range[] {
  if (typeof matcher === 'function') {
    return matcher(text, { region }).map((r) => ({ start: r.start, end: r.end, groups: [] }));
  }
  const re = matcher.global ? new RegExp(matcher.source, matcher.flags) : new RegExp(matcher.source, matcher.flags + 'g');
  const out: Range[] = [];
  re.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    if (m[0].length === 0) {
      re.lastIndex++; // never spin on a zero-width match
      continue;
    }
    out.push({ start: m.index, end: m.index + m[0].length, groups: m.slice(1) });
  }
  return out;
}

/**
 * Find every placeholder match (regex or explicit ranges) across the document
 * and wrap each in its own inline content control built from
 * `propsFactory(match)`. Matches within a paragraph are wrapped right-to-left so
 * earlier offsets stay valid. Each control gets a fresh, unique `w:id`. A match
 * whose boundaries can't be placed on run seams (e.g. it splits a field) is
 * skipped, not fatal.
 *
 * @returns the new document and how many controls were created.
 */
export function wrapMatchesInContentControls(
  doc: Document,
  matcher: RangeMatcher,
  propsFactory: (match: WrapMatch) => WrapProps,
  opts: WrapMatchesOptions = {}
): { doc: Document; wrapped: number } {
  let nextId = maxControlIdInDoc(doc) + 1;
  let wrapped = 0;

  const out = mapParagraphsInDoc(
    doc,
    (para, ctx) => {
      const text = getParagraphText(para);
      if (!text) return para;
      const ranges = computeRanges(text, matcher, ctx.region);
      if (!ranges.length) return para;

      let p = para;
      for (let i = ranges.length - 1; i >= 0; i--) {
        const r = ranges[i];
        const match: WrapMatch = {
          text: text.slice(r.start, r.end),
          start: r.start,
          end: r.end,
          groups: r.groups,
          region: ctx.region,
        };
        const properties = buildProps(propsFactory(match), nextId);
        try {
          p = wrapRangeInParagraph(p, r.start, r.end, properties);
          nextId++;
          wrapped++;
        } catch (e) {
          if (e instanceof WrapRangeError) continue; // unsplittable match → skip
          throw e;
        }
      }
      return p;
    },
    { region: opts.region, includeHeadersFooters: opts.includeHeadersFooters }
  );

  return { doc: out, wrapped };
}
