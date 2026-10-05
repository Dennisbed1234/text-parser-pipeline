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
}

type Tab = 'emails' | 'table';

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

      const next: ExtractResult = {
        target: data.target,
        matches: data.matches || [],
        count: data.count || 0,
        format: data.format,
        rows: data.rows,
        headers: data.headers || ['email'],
        preview: data.preview || [],
      };
      setResult(next);
      setProgress(100);
      setStatus({
        type: 'success',
        text: `${(next.count || 0).toLocaleString()} email${next.count === 1 ? '' : 's'} · ${(next.rows || 0).toLocaleString()} rows · ${(next.format || 'unknown').toUpperCase()}`,
      });
      if ((next.matches || []).length === 0 && (next.preview || []).length > 0) {
        setTab('table');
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

  const visibleEmails = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return emails;
    return emails.filter((e) => e.toLowerCase().includes(q));
  }, [emails, search]);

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
      if (kind === 'txt')
        downloadText(
          list.length ? list : rows.map((r) => r.join('\t')),
          `${base}.txt`
        );
      else if (kind === 'csv') downloadCsv(cols, rows, `${base}.csv`);
      else if (kind === 'json') {
        const objects = rows.map((r) => {
          const o: Record<string, string> = {};
          cols.forEach((h, i) => {
            o[h] = String(r[i] ?? '');
          });
          return o;
        });
        downloadJson(
          { count: list.length, rows: objects, emails: list },
          `${base}.json`
        );
      } else if (kind === 'xlsx') await downloadXlsx(cols, rows, `${base}.xlsx`);
      else if (kind === 'xls') await downloadXls(cols, rows, `${base}.xls`);
      else if (kind === 'pdf')
        downloadPdf(
          list.length ? list : rows.map((r) => r.join(' | ')),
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
        text: `Exported ${Math.max(list.length, rows.length).toLocaleString()} as ${kind.toUpperCase()}.`,
      });
    } catch (err: any) {
      setStatus({ type: 'error', text: err.message || 'Export failed' });
    }
  };

  const hasData = emails.length > 0 || tableRows.length > 0;

  return (
    <main className="page">
      <div className="shell">
        <header className="hero">
          <div>
            <div className="eyebrow">TEXT PARSER · SCANNER</div>
            <h1>URL Intelligence Extractor</h1>
            <p className="subtitle">
              Pull emails and structured rows from PDF, HTML, JavaScript, CSV,
              JSON, Excel, or any webpage. Export as TXT, CSV, XLS, XLSX, PDF,
              JSON — or seed an email draft.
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
              <p>Paste a direct file link or a full webpage address.</p>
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
                placeholder="https://example.com/report.pdf"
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
            <span>Rows</span>
            <strong>{(result?.rows ?? tableRows.length).toLocaleString()}</strong>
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
              placeholder="Search emails…"
            />
          </div>
          <div className="button-row" style={{ marginTop: 0 }}>
            <button
              type="button"
              className="small"
              disabled={!visibleEmails.length}
              onClick={selectVisible}
            >
              Select visible
            </button>
            <button
              type="button"
              className="small"
              disabled={!selected.size}
              onClick={clearSelection}
            >
              Deselect
            </button>
            <button
              type="button"
              className="small"
              disabled={!emails.length}
              onClick={() => void copyAll()}
            >
              Copy all
            </button>
          </div>
        </section>

        <section className="export-bar">
          <strong>Export</strong>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('txt')}
          >
            TXT
          </button>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('csv')}
          >
            CSV
          </button>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('xls')}
          >
            XLS
          </button>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('xlsx')}
          >
            XLSX
          </button>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('pdf')}
          >
            PDF
          </button>
          <button
            type="button"
            className="small"
            disabled={!hasData}
            onClick={() => void onExport('json')}
          >
            JSON
          </button>
          <button
            type="button"
            className="small"
            disabled={!emails.length}
            onClick={() => void onExport('email')}
          >
            Email draft
          </button>
          <span style={{ color: 'var(--muted)', fontSize: 12, marginLeft: 4 }}>
            {selected.size > 0
              ? `Using ${selected.size.toLocaleString()} selected`
              : 'Using full extract'}
          </span>
        </section>

        <section className="results">
          <div className="tabs">
            <button
              type="button"
              className={tab === 'emails' ? 'tab active' : 'tab'}
              onClick={() => setTab('emails')}
            >
              Emails ({emails.length.toLocaleString()})
            </button>
            <button
              type="button"
              className={tab === 'table' ? 'tab active' : 'tab'}
              onClick={() => setTab('table')}
            >
              Data table ({tableRows.length.toLocaleString()})
            </button>
          </div>

          <div className="results-header">
            <div>
              <span>Showing</span>
              <strong>
                {tab === 'emails'
                  ? visibleEmails.length.toLocaleString()
                  : tableRows.length.toLocaleString()}
              </strong>
            </div>
            <span>{result?.target ? result.target : 'No run yet'}</span>
          </div>

          {tab === 'emails' && (
            <div className="email-list">
              {visibleEmails.length === 0 ? (
                <div className="empty-results">No email addresses found.</div>
              ) : (
                visibleEmails.map((email) => (
                  <label className="email-item" key={email}>
                    <input
                      type="checkbox"
                      checked={selected.has(email)}
                      onChange={() => toggleEmail(email)}
                    />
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
                      </tr>
                    ))}
                  </tbody>
                </table>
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
                        setStatus({
                          type: 'info',
                          text: 'URL loaded from history.',
                        });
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
          <span>PDF · HTML · JS · CSV · JSON · XLSX · WEB</span>
        </footer>
      </div>
    </main>
  );
}
