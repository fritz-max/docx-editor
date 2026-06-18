import React, { useCallback, useEffect, useRef, useState } from 'react';
import type { DocxEditorRef } from '@eigenpal/docx-editor-react';
import type { PMContentControl } from '@eigenpal/docx-editor-core/prosemirror';
// Template-creation helper: wrap every bracketed placeholder in a content control.
import { wrapMatchesInContentControls } from '@eigenpal/docx-editor-core/agent';

/** Build the smallest filter that uniquely addresses a control (tag › id › alias). */
function filterFor(c: PMContentControl): { tag?: string; id?: number; alias?: string } | null {
  if (c.tag) return { tag: c.tag };
  if (typeof c.id === 'number') return { id: c.id };
  if (c.alias) return { alias: c.alias };
  return null;
}

const btn: React.CSSProperties = {
  padding: '5px 9px',
  fontSize: 12,
  background: 'var(--doc-surface)',
  border: '1px solid var(--doc-border)',
  borderRadius: 6,
  cursor: 'pointer',
  fontWeight: 500,
  color: 'var(--doc-text)',
  whiteSpace: 'nowrap',
};

/**
 * Manual test panel for the "content controls everywhere" feature. Lets you:
 *  1. wrap the current editor selection in a new inline content control,
 *  2. one-click convert every bracketed `[…]` placeholder into a control,
 *  3. list every control (block + inline, incl. inside tables) and fill it.
 *
 * Workflow: wrap/convert → Save (downloads .docx) → Open DOCX (reload) → Fill.
 */
export function ContentControlPanel({
  editorRef,
}: {
  editorRef: React.RefObject<DocxEditorRef | null>;
}) {
  const [open, setOpen] = useState(true);
  const [controls, setControls] = useState<PMContentControl[]>([]);
  const [tag, setTag] = useState('');
  const [msg, setMsg] = useState('');
  const counter = useRef(1);

  const refresh = useCallback(() => {
    setControls(editorRef.current?.getContentControls() ?? []);
  }, [editorRef]);

  // Keep the list in sync: refresh once the editor mounts, then on every edit.
  useEffect(() => {
    let unsub: (() => void) | undefined;
    let timer: ReturnType<typeof setTimeout>;
    const trySub = () => {
      const ref = editorRef.current;
      if (!ref) {
        timer = setTimeout(trySub, 300);
        return;
      }
      refresh();
      unsub = ref.onContentChange(() => refresh());
    };
    timer = setTimeout(trySub, 300);
    return () => {
      clearTimeout(timer);
      unsub?.();
    };
  }, [editorRef, refresh]);

  const flash = (m: string) => {
    setMsg(m);
    setTimeout(() => setMsg(''), 3000);
  };

  const wrapSelection = () => {
    const t = tag.trim() || `field-${counter.current++}`;
    const ok = editorRef.current?.wrapSelectionInContentControl({ tag: t, alias: t });
    if (ok) {
      flash(`Wrapped selection as "${t}".`);
      setTag('');
      refresh();
    } else {
      flash('Select some text in the document first.');
    }
  };

  const convertAll = () => {
    const doc = editorRef.current?.getDocument();
    if (!doc) {
      flash('No document loaded.');
      return;
    }
    let n = 1;
    const { doc: wrapped, wrapped: count } = wrapMatchesInContentControls(
      doc,
      /\[[^\]]+\]/g,
      (m) => ({
        tag: `ph-${n++}`,
        alias: m.text.slice(0, 30),
        sdtType: 'richText',
        showingPlaceholder: true,
      })
    );
    editorRef.current?.loadDocument(wrapped);
    flash(`Wrapped ${count} bracketed placeholder${count === 1 ? '' : 's'}.`);
    setTimeout(refresh, 250);
  };

  const fill = (c: PMContentControl) => {
    const f = filterFor(c);
    if (!f) {
      flash('This control has no tag/id/alias to address.');
      return;
    }
    const value = window.prompt(`Fill "${c.tag ?? c.alias ?? c.id}" with:`, c.text);
    if (value == null) return;
    const ok = editorRef.current?.setContentControlContent(f, value);
    flash(
      ok ? `Filled "${c.tag ?? c.alias ?? c.id}".` : 'Could not fill (locked or typed control).'
    );
    refresh();
  };

  const scrollTo = (c: PMContentControl) => {
    const f = filterFor(c);
    if (f) editorRef.current?.scrollToContentControl(f);
  };

  // preventDefault on mousedown keeps the editor focused + its selection alive,
  // which "Wrap selection" depends on (a plain click would blur/collapse it).
  const stop = (e: React.MouseEvent) => e.preventDefault();

  const panel: React.CSSProperties = {
    position: 'fixed',
    left: 12,
    bottom: 12,
    width: 320,
    maxHeight: '60vh',
    display: 'flex',
    flexDirection: 'column',
    background: 'var(--doc-surface)',
    border: '1px solid var(--doc-border)',
    borderRadius: 10,
    boxShadow: '0 6px 24px rgba(0,0,0,0.18)',
    zIndex: 50,
    fontSize: 13,
    color: 'var(--doc-text)',
    overflow: 'hidden',
  };

  return (
    <div style={panel} onMouseDown={(e) => e.stopPropagation()}>
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        onMouseDown={stop}
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          padding: '8px 12px',
          background: 'var(--doc-bg-subtle)',
          border: 'none',
          borderBottom: open ? '1px solid var(--doc-border)' : 'none',
          cursor: 'pointer',
          font: 'inherit',
          fontWeight: 600,
          color: 'var(--doc-text)',
        }}
      >
        <span>🏷️ Content Controls{controls.length ? ` (${controls.length})` : ''}</span>
        <span style={{ color: 'var(--doc-text-subtle)' }}>{open ? '▾' : '▸'}</span>
      </button>

      {open && (
        <div
          style={{ padding: 10, display: 'flex', flexDirection: 'column', gap: 8, minHeight: 0 }}
        >
          <div style={{ display: 'flex', gap: 6 }}>
            <input
              value={tag}
              onChange={(e) => setTag(e.target.value)}
              placeholder="tag (optional)"
              style={{
                flex: 1,
                minWidth: 0,
                padding: '5px 8px',
                fontSize: 12,
                borderRadius: 6,
                border: '1px solid var(--doc-border)',
                background: 'var(--doc-bg-subtle)',
                color: 'var(--doc-text)',
              }}
            />
            <button type="button" style={btn} onMouseDown={stop} onClick={wrapSelection}>
              Wrap selection
            </button>
          </div>

          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              style={{ ...btn, flex: 1 }}
              onMouseDown={stop}
              onClick={convertAll}
            >
              Convert all “[…]” placeholders
            </button>
            <button
              type="button"
              style={btn}
              onMouseDown={stop}
              onClick={refresh}
              title="Refresh list"
            >
              ↻
            </button>
          </div>

          {msg && (
            <div
              role="status"
              style={{
                fontSize: 11,
                color: 'var(--doc-text-muted)',
                padding: '4px 8px',
                background: 'var(--doc-bg-subtle)',
                borderRadius: 4,
              }}
            >
              {msg}
            </div>
          )}

          <div style={{ overflow: 'auto', display: 'flex', flexDirection: 'column', gap: 4 }}>
            {controls.length === 0 && (
              <div style={{ color: 'var(--doc-text-subtle)', fontSize: 12, padding: '4px 2px' }}>
                No content controls yet. Select text and “Wrap selection”, or “Convert all”.
              </div>
            )}
            {controls.map((c, i) => {
              const label = c.tag ?? c.alias ?? (c.id != null ? `#${c.id}` : '(untagged)');
              return (
                <div
                  key={`${label}-${i}`}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 6,
                    padding: '4px 6px',
                    borderRadius: 6,
                    border: '1px solid var(--doc-border)',
                    background: 'var(--doc-bg-subtle)',
                  }}
                >
                  <button
                    type="button"
                    onMouseDown={stop}
                    onClick={() => scrollTo(c)}
                    title="Scroll to control"
                    style={{
                      flex: 1,
                      minWidth: 0,
                      textAlign: 'left',
                      border: 'none',
                      background: 'transparent',
                      cursor: 'pointer',
                      color: 'var(--doc-text)',
                      font: 'inherit',
                    }}
                  >
                    <div
                      style={{
                        fontWeight: 600,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {label}
                      <span style={{ fontWeight: 400, color: 'var(--doc-text-subtle)' }}>
                        {' · '}
                        {c.sdtType}
                      </span>
                    </div>
                    <div
                      style={{
                        color: 'var(--doc-text-muted)',
                        fontSize: 11,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {c.text || '∅'}
                    </div>
                  </button>
                  <button type="button" style={btn} onMouseDown={stop} onClick={() => fill(c)}>
                    Fill
                  </button>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}
