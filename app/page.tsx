'use client';

import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  downloadCsv,
  downloadJson,
  downloadPdf,
  downloadText,
  downloadXls,
  downloadXlsx,
  openEmailDraft,
} from '@/lib/exporters';

interface HistoryItem {
  id: number;
  target_url: string;
  created_at: string;
  matches: string[];
}

interface ExtractResult {
  target: string;
  matches: string[];
  count: number;
  format?: string;
  rows?: number;
  headers?: string[];
  preview?: string[][];
  fullText?: string;
  contentLines?: string[];
}

type Tab = 'emails' | 'table' | 'content';

export default function AdminDashboard() {
  const [url, setUrl] = useState('');
  const [botToken, setBotToken] = useState('');
  const [chatId, setChatId] = useState('');
  const [adminEmail, setAdminEmail] = useState('');
  const [showAdvanced, setShowAdvanced] = useState(false);

  const [loading, setLoading] = useState(false);
  const [progress, setProgress] = useState(0);
  const [result, setResult] = useState<ExtractResult | null>(null);
  const [status, setStatus] = useState<{
    type: 'success' | 'error' | 'info';
    text: string;
  } | null>(null);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [tab, setTab] = useState<Tab>('emails');
  const [search, setSearch] = useState('');
  const [selected, setSelected] = useState<Set<string>>(new Set());

  const fetchHistory = useCallback(async () => {
    try {
      const res = await fetch('/api/parse');
      const data = await res.json();
      if (data.status === 'success') setHistory(data.history || []);
    } catch {
      /* ignore */
    }
  }, []);

  useEffect(() => {
    fetchHistory();
  }, [fetchHistory]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setProgress(12);
    setStatus({ type: 'info', text: 'Scanning target · detecting format…' });
    setResult(null);
    setSelected(new Set());
    setTab('emails');

    const tick = window.setInterval(() => {
      setProgress((p) => (p < 88 ? p + 4 : p));
    }, 400);

    try {
      const res = await fetch('/api/parse', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          url,
          bot_token: botToken,
          chat_id: chatId,
          admin_email: adminEmail,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Extraction failed');

      const emails: string[] = data.matches || data.emails || [];
      const previewRows: string[][] = data.preview || data.rows || [];
      const rowCount =
        typeof data.row_count === 'number'
          ? data.row_count
          : Array.isArray(data.rows)
            ? data.rows.length
            : previewRows.length;
      const contentLines: string[] =
        data.content_lines ||
        (previewRows.length && (data.headers?.[0] === 'line' || data.headers?.[0] === 'text')
          ? previewRows.map((r: string[]) => String(r[0] ?? '')).filter(Boolean)
          : []);

      const next: ExtractResult = {
        target: data.target || url,
        matches: emails,
        count: data.count ?? data.email_count ?? emails.length,
        format: data.format || data.detected_format,
        rows: rowCount,
        headers: data.headers || ['email'],
        preview: previewRows,
        fullText: data.full_text || '',
        contentLines,
      };
      setResult(next);
      setProgress(100);

      const fmt = (next.format || 'unknown').toUpperCase();
      setStatus({
        type: 'success',
        text: `${(next.count || 0).toLocaleString()} email${next.count === 1 ? '' : 's'} · ${(next.rows || 0).toLocaleString()} rows · ${fmt}`,
      });

      if (emails.length === 0 && (contentLines.length > 0 || previewRows.length > 0)) {
        setTab(contentLines.length ? 'content' : 'table');
      }

      fetchHistory();
    } catch (err: any) {
      setStatus({ type: 'error', text: err.message || 'Extraction failed' });
    } finally {
      window.clearInterval(tick);
      setLoading(false);
      setTimeout(() => setProgress(0), 600);
    }
  };

  const emails = result?.matches || [];
  const headers = result?.headers?.length ? result.headers : ['email'];
  const tableRows =
    result?.preview && result.preview.length
      ? result.preview
      : emails.map((e) => [e]);
  const contentLines = result?.contentLines || [];
  const fullText = result?.fullText || '';

  const visibleEmails = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return emails;
    return emails.filter((e) => e.toLowerCase().includes(q));
  }, [emails, search]);

  const visibleLines = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return contentLines;
    return contentLines.filter((l) => l.toLowerCase().includes(q));
  }, [contentLines, search]);

  const exportRows = useMemo(() => {
    if (selected.size > 0) {
      return emails.filter((e) => selected.has(e)).map((e) => [e]);
    }
    return tableRows;
  }, [selected, emails, tableRows]);

  const exportEmails = useMemo(() => {
    if (selected.size > 0) return emails.filter((e) => selected.has(e));
    return emails;
  }, [selected, emails]);

  const toggleEmail = (email: string) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(email)) next.delete(email);
      else next.add(email);
      return next;
    });
  };

  const selectVisible = () => {
    setSelected((prev) => {
      const next = new Set(prev);
      visibleEmails.forEach((e) => next.add(e));
      return next;
    });
  };

  const clearSelection = () => setSelected(new Set());

  const copyAll = async () => {
    if (fullText.trim()) {
      await navigator.clipboard.writeText(fullText);
      setStatus({ type: 'success', text: 'Full file content copied.' });
      return;
    }
    if (contentLines.length) {
      await navigator.clipboard.writeText(contentLines.join('\n'));
      setStatus({
        type: 'success',
        text: `${contentLines.length.toLocaleString()} lines copied.`,
      });
      return;
    }
    const list = exportEmails.length ? exportEmails : emails;
    if (!list.length) return;
    await navigator.clipboard.writeText(list.join('\n'));
    setStatus({
      type: 'success',
      text: `${list.length.toLocaleString()} addresses copied.`,
    });
  };

  const onExport = async (kind: string) => {
    const list = exportEmails.length ? exportEmails : emails;
    const rows = exportRows.length ? exportRows : list.map((e) => [e]);
    const cols = headers.length ? headers : ['email'];
    const stamp = new Date().toISOString().slice(0, 10);
    const base = `extract-${stamp}`;

    try {
      if (kind === 'txt') {
        if (fullText.trim()) {
          downloadText(fullText.split(/\r?\n/), `${base}.txt`);
        } else if (contentLines.length) {
          downloadText(contentLines, `${base}.txt`);
        } else {
          downloadText(
            list.length ? list : rows.map((r) => r.join('\t')),
            `${base}.txt`
          );
        }
      } else if (kind === 'csv') downloadCsv(cols, rows, `${base}.csv`);
      else if (kind === 'json') {
        const objects = rows.map((r) => {
          const o: Record<string, string> = {};
          cols.forEach((h, i) => {
            o[h] = String(r[i] ?? '');
          });
          return o;
        });
        downloadJson(
          {
            count: list.length,
            rows: objects,
            emails: list,
            full_text: fullText || undefined,
            content_lines: contentLines.length ? contentLines : undefined,
          },
          `${base}.json`
        );
      } else if (kind === 'xlsx') await downloadXlsx(cols, rows, `${base}.xlsx`);
      else if (kind === 'xls') await downloadXls(cols, rows, `${base}.xls`);
      else if (kind === 'pdf')
        downloadPdf(
          fullText.trim()
            ? fullText.split(/\r?\n/).slice(0, 5000)
            : contentLines.length
              ? contentLines.slice(0, 5000)
              : list.length
                ? list
                : rows.map((r) => r.join(' | ')),
          `${base}.pdf`
        );
      else if (kind === 'email') {
        if (!list.length) {
          setStatus({ type: 'error', text: 'No emails to send.' });
          return;
        }
        openEmailDraft(list);
      }
      setStatus({
        type: 'success',
        text: `Exported ${Math.max(list.length, rows.length, contentLines.length).toLocaleString()} as ${kind.toUpperCase()}.`,
      });
    } catch (err: any) {
      setStatus({ type: 'error', text: err.message || 'Export failed' });
    }
  };

  const hasData =
    emails.length > 0 || tableRows.length > 0 || contentLines.length > 0 || !!fullText.trim();

  return (
    <main className="page">
      <div className="shell">
        <header className="hero">
          <div>
            <div className="eyebrow">TEXT PARSER · SCANNER</div>
            <h1>URL Intelligence Extractor</h1>
            <p className="subtitle">
              Pull full content, emails, and structured rows from PDF, HTML,
              JavaScript, TXT, TEXT, MD, CSV, JSON, Excel, or any webpage. Export
              as TXT, CSV, XLS, XLSX, PDF, JSON — or seed an email draft.
            </p>
          </div>
          <div className="privacy">
            <span>●</span>
            Multi-format · bulk export
          </div>
        </header>

        <section className="url-box">
          <div className="section-heading">
            <div>
              <h2>Target URL</h2>
              <p>Paste a direct file link (.txt .text .md) or a full webpage address.</p>
            </div>
            <button
              type="button"
              className="small"
              onClick={() => setShowAdvanced((v) => !v)}
            >
              {showAdvanced ? 'Hide channels' : 'Telegram / email'}
            </button>
          </div>

          <form onSubmit={handleSubmit}>
            <label className="field">
              Source
              <input
                type="url"
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                placeholder="https://example.com/data.txt"
                required
              />
            </label>

            {showAdvanced && (
              <div className="advanced-grid">
                <label className="field">
                  Telegram bot token
                  <input
                    type="text"
                    value={botToken}
                    onChange={(e) => setBotToken(e.target.value)}
                    placeholder="Optional"
                  />
                </label>
                <label className="field">
                  Chat ID
                  <input
                    type="text"
                    value={chatId}
                    onChange={(e) => setChatId(e.target.value)}
                    placeholder="Optional"
                  />
                </label>
                <label className="field">
                  Admin report email
                  <input
                    type="email"
                    value={adminEmail}
                    onChange={(e) => setAdminEmail(e.target.value)}
                    placeholder="Optional"
                  />
                </label>
              </div>
            )}

            <div className="button-row">
              <button
                type="submit"
                className="primary"
                disabled={loading || !url.trim()}
              >
                {loading ? 'Scanning…' : 'Run extraction'}
              </button>
              <button
                type="button"
                className="small"
                onClick={() => {
                  setResult(null);
                  setStatus(null);
                  setSelected(new Set());
                  setSearch('');
                }}
              >
                Clear results
              </button>
            </div>
          </form>
        </section>

        {loading && (
          <section className="progress-box">
            <div className="progress-header">
              <span>Processing source…</span>
              <strong>{Math.round(progress)}%</strong>
            </div>
            <div className="progress-track">
              <div className="progress-bar" style={{ width: `${progress}%` }} />
            </div>
          </section>
        )}

        {status && <div className={`status ${status.type}`}>{status.text}</div>}

        <section className="stats">
          <div className="stat">
            <span>Emails</span>
            <strong>{emails.length.toLocaleString()}</strong>
          </div>
          <div className="stat">
            <span>Rows / lines</span>
            <strong>
              {(result?.rows ?? Math.max(tableRows.length, contentLines.length)).toLocaleString()}
            </strong>
          </div>
          <div className="stat">
            <span>Format</span>
            <strong style={{ fontSize: 16 }}>
              {(result?.format || '—').toUpperCase()}
            </strong>
          </div>
          <div className="stat">
            <span>Selected</span>
            <strong>{selected.size.toLocaleString()}</strong>
          </div>
        </section>

        <section className="toolbar">
          <div className="filters">
            <input
              type="search"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search emails or lines…"
            />
          </div>
          <div className="button-row" style={{ marginTop: 0 }}>
            <button type="button" className="small" disabled={!visibleEmails.length} onClick={selectVisible}>
              Select visible
            </button>
            <button type="button" className="small" disabled={!selected.size} onClick={clearSelection}>
              Deselect
            </button>
            <button type="button" className="small" disabled={!hasData} onClick={() => void copyAll()}>
              Copy all content
            </button>
          </div>
        </section>

        <section className="export-bar">
          <strong>Export</strong>
          {['txt', 'csv', 'xls', 'xlsx', 'pdf', 'json'].map((k) => (
            <button key={k} type="button" className="small" disabled={!hasData} onClick={() => void onExport(k)}>
              {k.toUpperCase()}
            </button>
          ))}
          <button type="button" className="small" disabled={!emails.length} onClick={() => void onExport('email')}>
            Email draft
          </button>
        </section>

        <section className="results">
          <div className="tabs">
            <button type="button" className={tab === 'emails' ? 'tab active' : 'tab'} onClick={() => setTab('emails')}>
              Emails ({emails.length.toLocaleString()})
            </button>
            <button type="button" className={tab === 'table' ? 'tab active' : 'tab'} onClick={() => setTab('table')}>
              Data table ({tableRows.length.toLocaleString()})
            </button>
            <button type="button" className={tab === 'content' ? 'tab active' : 'tab'} onClick={() => setTab('content')}>
              Full content ({contentLines.length.toLocaleString() || (fullText ? 'file' : '0')})
            </button>
          </div>

          <div className="results-header">
            <div>
              <span>Showing</span>
              <strong>
                {tab === 'emails'
                  ? visibleEmails.length.toLocaleString()
                  : tab === 'content'
                    ? visibleLines.length.toLocaleString()
                    : tableRows.length.toLocaleString()}
              </strong>
            </div>
            <span>{result?.target ? result.target : 'No run yet'}</span>
          </div>

          {tab === 'emails' && (
            <div className="email-list">
              {visibleEmails.length === 0 ? (
                <div className="empty-results">
                  No email addresses found. Open Full content or Data table for the rest of the file.
                </div>
              ) : (
                visibleEmails.map((email) => (
                  <label className="email-item" key={email}>
                    <input type="checkbox" checked={selected.has(email)} onChange={() => toggleEmail(email)} />
                    <span>{email}</span>
                    <em>{email.split('@')[1] || ''}</em>
                    <button
                      type="button"
                      className="small"
                      onClick={async (ev) => {
                        ev.preventDefault();
                        await navigator.clipboard.writeText(email);
                        setStatus({ type: 'success', text: 'Copied 1 address.' });
                      }}
                    >
                      Copy
                    </button>
                  </label>
                ))
              )}
            </div>
          )}

          {tab === 'table' && (
            <div className="table-wrap">
              {tableRows.length === 0 ? (
                <div className="empty-results">No tabular rows returned.</div>
              ) : (
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>#</th>
                      {headers.map((h, i) => (
                        <th key={i}>{h || `col_${i}`}</th>
                      ))}
                      <th></th>
                    </tr>
                  </thead>
                  <tbody>
                    {tableRows.map((row, ri) => (
                      <tr key={ri}>
                        <td>{ri + 1}</td>
                        {row.map((cell, ci) => (
                          <td key={ci} title={String(cell ?? '')}>
                            {String(cell ?? '')}
                          </td>
                        ))}
                        <td>
                          <button
                            type="button"
                            className="small"
                            onClick={async () => {
                              await navigator.clipboard.writeText(row.map((c) => String(c ?? '')).join('\t'));
                              setStatus({ type: 'success', text: 'Row copied.' });
                            }}
                          >
                            Copy
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}

          {tab === 'content' && (
            <div className="email-list">
              {!contentLines.length && !fullText.trim() ? (
                <div className="empty-results">No plain-text content returned.</div>
              ) : (
                <>
                  <div style={{ marginBottom: 10 }}>
                    <button
                      type="button"
                      className="small"
                      onClick={async () => {
                        const body = fullText.trim() || contentLines.join('\n');
                        await navigator.clipboard.writeText(body);
                        setStatus({ type: 'success', text: 'Full content copied.' });
                      }}
                    >
                      Copy entire file
                    </button>
                  </div>
                  {(visibleLines.length ? visibleLines : fullText.split(/\r?\n/).filter(Boolean)).map(
                    (line, i) => (
                      <label className="email-item" key={`${i}-${line.slice(0, 24)}`}>
                        <span style={{ flex: 1, wordBreak: 'break-all' }}>{line}</span>
                        <button
                          type="button"
                          className="small"
                          onClick={async (ev) => {
                            ev.preventDefault();
                            await navigator.clipboard.writeText(line);
                            setStatus({ type: 'success', text: 'Line copied.' });
                          }}
                        >
                          Copy
                        </button>
                      </label>
                    )
                  )}
                </>
              )}
            </div>
          )}
        </section>

        {history.length > 0 && (
          <section style={{ marginTop: 22 }}>
            <div className="eyebrow">AUDIT TRAIL</div>
            <div className="history-grid">
              {history.map((h) => (
                <article className="history-card" key={h.id}>
                  <div className="history-meta">
                    <span>#{h.id}</span>
                    <span>{(h.matches || []).length} items</span>
                  </div>
                  <p>{h.target_url}</p>
                  <div className="history-meta">
                    <span>{h.created_at}</span>
                    <button
                      type="button"
                      className="small"
                      onClick={() => {
                        setUrl(h.target_url);
                        setStatus({ type: 'info', text: 'URL loaded from history.' });
                      }}
                    >
                      Reuse
                    </button>
                  </div>
                </article>
              ))}
            </div>
          </section>
        )}

        <footer>
          <span>Text Parser Pipeline</span>
          <span>PDF · HTML · JS · TXT · TEXT · MD · CSV · JSON · XLSX · WEB</span>
        </footer>
      </div>
    </main>
  );
}
