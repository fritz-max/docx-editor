import React, { useCallback, useEffect, useState } from 'react';
import type { DocxEditorRef } from '@eigenpal/docx-editor-react';
import { formatSdtDate } from '@eigenpal/docx-editor-core/agent';

type FieldType = 'text' | 'number' | 'date' | 'select' | 'checkbox';

interface FieldDef {
  tag: string;
  label?: string;
  placeholder?: string;
  type: FieldType;
  options?: string[];
  dateFormat?: string;
  trueLabel?: string;
  falseLabel?: string;
}

interface FieldsFile {
  version?: number;
  source?: string;
  fields: FieldDef[];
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

const input: React.CSSProperties = {
  width: '100%',
  boxSizing: 'border-box',
  padding: '5px 8px',
  fontSize: 12,
  borderRadius: 6,
  border: '1px solid var(--doc-border)',
  background: 'var(--doc-surface)',
  color: 'var(--doc-text)',
};

/**
 * Loads a `fields.json` (produced by `scripts/make-template.ts`) and renders one
 * typed input per field — text, date picker, dropdown, or checkbox. Editing a
 * field writes its formatted value straight into the matching content control in
 * the open document (`setContentControlContent` by tag), so you fill the
 * template live and then Save.
 *
 * Flow: Open the `*.template.docx` (title-bar "Open DOCX") → load its
 * `*.fields.json` here → fill → Save.
 */
export function TemplateFillPanel({
  editorRef,
}: {
  editorRef: React.RefObject<DocxEditorRef | null>;
}) {
  const [open, setOpen] = useState(true);
  const [fields, setFields] = useState<FieldDef[]>([]);
  const [source, setSource] = useState('');
  const [values, setValues] = useState<Record<string, string | boolean>>({});
  const [present, setPresent] = useState<Set<string>>(new Set());
  const [msg, setMsg] = useState('');

  // Which field tags actually exist in the currently open document. Polled so it
  // survives the editor remounting on Open DOCX / New.
  const syncPresence = useCallback(() => {
    const tags = (editorRef.current?.getContentControls() ?? [])
      .map((c) => c.tag)
      .filter((t): t is string => !!t);
    setPresent(new Set(tags));
  }, [editorRef]);

  useEffect(() => {
    if (!open) return;
    syncPresence();
    const id = setInterval(syncPresence, 1000);
    return () => clearInterval(id);
  }, [open, syncPresence]);

  const flash = (m: string) => {
    setMsg(m);
    setTimeout(() => setMsg(''), 2500);
  };

  const loadJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const data = JSON.parse(await file.text()) as FieldsFile;
      if (!Array.isArray(data.fields)) throw new Error('missing fields[]');
      setFields(data.fields);
      setSource(data.source ?? file.name);
      setValues({});
      flash(`Loaded ${data.fields.length} fields.`);
      setTimeout(syncPresence, 50);
    } catch {
      flash('Invalid fields JSON.');
    }
    e.target.value = '';
  };

  const displayFor = (f: FieldDef, raw: string | boolean): string => {
    if (f.type === 'checkbox') return raw ? (f.trueLabel ?? 'Yes') : (f.falseLabel ?? 'No');
    if (f.type === 'date') {
      const iso = String(raw || '');
      return iso ? formatSdtDate(iso, f.dateFormat) : '';
    }
    return String(raw ?? '');
  };

  const fill = (f: FieldDef, raw: string | boolean) => {
    setValues((v) => ({ ...v, [f.tag]: raw }));
    const ok = editorRef.current?.setContentControlContent({ tag: f.tag }, displayFor(f, raw));
    if (ok === false) flash(`"${f.tag}" is not in this document.`);
  };

  const fillAll = () => {
    let count = 0;
    for (const f of fields) {
      const raw = values[f.tag];
      if (raw === undefined || raw === '') continue;
      if (editorRef.current?.setContentControlContent({ tag: f.tag }, displayFor(f, raw)))
        count += 1;
    }
    flash(`Filled ${count} field${count === 1 ? '' : 's'}.`);
  };

  const renderInput = (f: FieldDef) => {
    const v = values[f.tag];
    if (f.type === 'checkbox') {
      return (
        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 6, fontSize: 12 }}>
          <input type="checkbox" checked={v === true} onChange={(e) => fill(f, e.target.checked)} />
          {v === true ? (f.trueLabel ?? 'Yes') : (f.falseLabel ?? 'No')}
        </label>
      );
    }
    if (f.type === 'select') {
      return (
        <select style={input} value={String(v ?? '')} onChange={(e) => fill(f, e.target.value)}>
          <option value="">— choose —</option>
          {(f.options ?? []).map((o) => (
            <option key={o} value={o}>
              {o}
            </option>
          ))}
        </select>
      );
    }
    if (f.type === 'date') {
      return (
        <input
          type="date"
          style={input}
          value={String(v ?? '')}
          onChange={(e) => fill(f, e.target.value)}
        />
      );
    }
    return (
      <input
        type={f.type === 'number' ? 'number' : 'text'}
        style={input}
        value={String(v ?? '')}
        placeholder={f.placeholder}
        onChange={(e) => fill(f, e.target.value)}
      />
    );
  };

  const panel: React.CSSProperties = {
    position: 'fixed',
    right: 12,
    top: 64,
    bottom: 12,
    width: 340,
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

  const matched = fields.filter((f) => present.has(f.tag)).length;

  return (
    <div style={panel} onMouseDown={(e) => e.stopPropagation()}>
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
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
        <span>📝 Fill template{fields.length ? ` (${matched}/${fields.length})` : ''}</span>
        <span style={{ color: 'var(--doc-text-subtle)' }}>{open ? '▾' : '▸'}</span>
      </button>

      {open && (
        <div
          style={{
            padding: 10,
            display: 'flex',
            flexDirection: 'column',
            gap: 8,
            minHeight: 0,
            flex: 1,
          }}
        >
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <label style={{ ...btn, flex: 1, textAlign: 'center' }}>
              <input type="file" accept=".json" onChange={loadJson} style={{ display: 'none' }} />
              Load fields.json
            </label>
            {fields.length > 0 && (
              <button type="button" style={btn} onClick={fillAll} title="Write all current values">
                Fill all
              </button>
            )}
          </div>

          {fields.length === 0 ? (
            <div style={{ color: 'var(--doc-text-subtle)', fontSize: 12, lineHeight: 1.5 }}>
              1. Run <code>bun scripts/make-template.ts your.docx</code>
              <br />
              2. “Open DOCX” the generated <code>*.template.docx</code>
              <br />
              3. Load its <code>*.fields.json</code> here to fill it.
            </div>
          ) : (
            <div style={{ fontSize: 11, color: 'var(--doc-text-subtle)' }}>
              {source} · {matched} of {fields.length} fields found in the open document
            </div>
          )}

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

          <div
            style={{
              overflow: 'auto',
              display: 'flex',
              flexDirection: 'column',
              gap: 10,
              paddingRight: 2,
            }}
          >
            {fields.map((f) => {
              const here = present.has(f.tag);
              return (
                <div
                  key={f.tag}
                  style={{
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 3,
                    opacity: here ? 1 : 0.5,
                  }}
                >
                  <button
                    type="button"
                    title={here ? 'Scroll to this field' : 'Not found in the open document'}
                    onClick={() =>
                      here && editorRef.current?.scrollToContentControl({ tag: f.tag })
                    }
                    style={{
                      display: 'flex',
                      alignItems: 'baseline',
                      gap: 6,
                      border: 'none',
                      background: 'transparent',
                      padding: 0,
                      cursor: here ? 'pointer' : 'default',
                      color: 'var(--doc-text)',
                      font: 'inherit',
                      textAlign: 'left',
                    }}
                  >
                    <span style={{ color: here ? 'var(--doc-text)' : 'var(--doc-text-subtle)' }}>
                      {here ? '●' : '○'}
                    </span>
                    <span
                      style={{
                        fontWeight: 600,
                        fontSize: 12,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {f.label || f.tag}
                    </span>
                    <span
                      style={{ marginLeft: 'auto', fontSize: 10, color: 'var(--doc-text-subtle)' }}
                    >
                      {f.type}
                    </span>
                  </button>
                  {renderInput(f)}
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}
