/**
 * Locate a character range within a paragraph's runs and wrap it in a new inline
 * content control — the structural primitive behind template creation
 * ("find `[INSERT]`, turn it into a fillable field").
 *
 * Offsets are measured against the same plain text {@link getParagraphText}
 * produces (run text + hyperlink text; inline controls, bookmarks, fields and
 * other markers are zero-width), so a match found over `getParagraphText(para)`
 * addresses exactly the right runs here. Runs straddling a boundary are split,
 * preserving each fragment's formatting and `xml:space` handling.
 */

import type { Paragraph, ParagraphContent, Run, RunContent, InlineSdt, SdtProperties } from '../types/document';
import { getRunText, getHyperlinkText } from './text-utils';

/** A range could not be placed on run/text seams (e.g. it splits a field or bookmark). */
export class WrapRangeError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'WrapRangeError';
  }
}

/** Inline items that may legally live inside an inline content control. */
type InlineContentItem = InlineSdt['content'][number];

function isInlineContentItem(item: ParagraphContent): item is InlineContentItem {
  return (
    item.type === 'run' ||
    item.type === 'hyperlink' ||
    item.type === 'simpleField' ||
    item.type === 'complexField' ||
    item.type === 'inlineSdt' ||
    item.type === 'mathEquation'
  );
}

/**
 * Text length of a paragraph item under the {@link getParagraphText} measure:
 * only runs and hyperlinks carry width; everything else is zero-width so its
 * presence never shifts a match offset.
 */
function itemTextLength(item: ParagraphContent): number {
  if (item.type === 'run') return getRunText(item).length;
  if (item.type === 'hyperlink') return getHyperlinkText(item).length;
  return 0;
}

/**
 * Split a run at text offset `k` (0..runTextLength) into `[left, right]`. Either
 * side may be `null` when empty. Run formatting and tracked property changes are
 * copied to both halves; a `TextContent` straddling `k` is divided in place.
 */
function splitRunAtTextOffset(run: Run, k: number): [Run | null, Run | null] {
  if (k <= 0) return [null, run];
  const left: RunContent[] = [];
  const right: RunContent[] = [];
  let acc = 0;
  for (const item of run.content) {
    if (item.type === 'text') {
      const len = item.text.length;
      if (acc >= k) right.push(item);
      else if (acc + len <= k) left.push(item);
      else {
        const at = k - acc;
        left.push({ ...item, text: item.text.slice(0, at) });
        right.push({ ...item, text: item.text.slice(at) });
      }
      acc += len;
    } else {
      // Zero-width run content (tab, break, drawing…) attaches by position.
      if (acc >= k) right.push(item);
      else left.push(item);
    }
  }
  const mk = (content: RunContent[]): Run | null => (content.length ? { ...run, content } : null);
  return [mk(left), mk(right)];
}

/**
 * Return a copy of `para` with the half-open text range `[start, end)` wrapped in
 * a new {@link InlineSdt} carrying `properties`. The wrapped runs become the
 * control's content; surrounding content is preserved untouched.
 *
 * Throws {@link WrapRangeError} when the range is empty/inverted, selects no
 * content, or a boundary falls inside a non-splittable item (field, bookmark,
 * tracked-change marker) — callers wrapping many matches should catch and skip.
 */
export function wrapRangeInParagraph(
  para: Paragraph,
  start: number,
  end: number,
  properties: SdtProperties
): Paragraph {
  if (!(start < end)) throw new WrapRangeError(`empty or inverted range [${start}, ${end})`);

  const before: ParagraphContent[] = [];
  const inside: InlineContentItem[] = [];
  const after: ParagraphContent[] = [];
  let pos = 0;

  for (const item of para.content) {
    const len = itemTextLength(item);
    const itemStart = pos;
    const itemEnd = pos + len;
    pos = itemEnd;

    if (itemEnd <= start) {
      before.push(item);
      continue;
    }
    if (itemStart >= end) {
      after.push(item);
      continue;
    }

    if (item.type === 'run') {
      const localStart = Math.max(0, start - itemStart);
      const localEnd = Math.min(len, end - itemStart);
      const [l1, rest] = splitRunAtTextOffset(item, localStart);
      if (l1) before.push(l1);
      const [mid, r2] = rest ? splitRunAtTextOffset(rest, localEnd - localStart) : [null, null];
      if (mid) inside.push(mid);
      if (r2) after.push(r2);
      continue;
    }

    // Non-run item overlapping the range: wrap it whole if fully contained and
    // legal inside a control; otherwise the range can't be placed cleanly.
    if (itemStart >= start && itemEnd <= end && isInlineContentItem(item)) {
      inside.push(item);
      continue;
    }
    throw new WrapRangeError(`range boundary falls inside a ${item.type}`);
  }

  if (inside.length === 0) throw new WrapRangeError('range selected no wrappable content');

  const sdt: InlineSdt = { type: 'inlineSdt', properties, content: inside };
  return { ...para, content: [...before, sdt, ...after] };
}
