'use client';

import React, { useState, useEffect, useCallback } from 'react';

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

type Tab = 'emails' | 'table' | 'raw';

function CopyButton({ text, label }: { text: string; label?: string }) {
  const [copied, setCopied] = useState(false);
  const onCopy = async (e: React.MouseEvent) => {
    e.stopPropagation();
    try {
      await navigator.clipboard.writeText(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 1400);
    } catch {
      /* ignore */
    }
  };
  return (
    <button type="button" onClick={onCopy} className="copy-btn" title="Copy">
      {copied ? '\u2713' : label || 'Copy'}
    </button>
  );
}

function FormatBadge({ format }: { format?: string }) {
  if (!format) return null;
  return <span className="badge format">{format.toUpperCase()}</span>;
}

export default function AdminDashboard() {
  const [url, setUrl] = useState('');
  const [botToken, setBotToken] = useState('');
  const [chatId, setChatId] = useState('');
  const [adminEmail, setAdminEmail] = useState('');
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<ExtractResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [tab, setTab] = useState<Tab>('emails');
  const [showAdvanced, setShowAdvanced] = useState(false);
  const [filter, setFilter] = useState('');

  const fetchHistory = useCallback(async () => {
    try {
      const res = await fetch('/api/parse');
      const data = await res.json();
      if (data.status === 'success') setHistory(data.history || []);
    } catch (err) {
      console.error('Failed to fetch history', err);
    }
  }, []);

  useEffect(() => {
    fetchHistory();
  }, [fetchHistory]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setError(null);
    setResult(null);
    setTab('emails');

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

      setResult({
        target: data.target,
        matches: data.matches || [],
        count: data.count || 0,
        format: data.format,
        rows: data.rows,
        headers: data.headers || [],
        preview: data.preview || [],
      });
      if ((data.matches || []).length === 0 && (data.preview || []).length > 0) {
        setTab('table');
      }
      fetchHistory();
    } catch (err: any) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  const filteredEmails = (result?.matches || []).filter((m) =>
    m.toLowerCase().includes(filter.toLowerCase())
  );

  const copyAllEmails = async () => {
    if (!result?.matches?.length) return;
    await navigator.clipboard.writeText(result.matches.join('\n'));
  };

  const copyAllAsCsv = async () => {
    if (!result) return;
    const headers = result.headers?.length ? result.headers : ['email'];
    const rows = result.preview?.length
      ? result.preview
      : result.matches.map((m) => [m]);
    const lines = [
      headers.join(','),
      ...rows.map((r) =>
        r.map((c) => `"${String(c ?? '').replace(/"/g, '""')}"`).join(',')
      ),
    ];
    await navigator.clipboard.writeText(lines.join('\n'));
  };

  const copyAllAsJson = async () => {
    if (!result) return;
    const headers = result.headers?.length ? result.headers : ['email'];
    const rows = result.preview?.length
      ? result.preview
      : result.matches.map((m) => [m]);
    const objects = rows.map((r) => {
      const o: Record<string, string> = {};
      headers.forEach((h, i) => {
        o[h] = String(r[i] ?? '');
      });
      return o;
    });
    await navigator.clipboard.writeText(JSON.stringify(objects, null, 2));
  };

  return (
    <div className="shell">
      <div className="grid-bg" aria-hidden />

      <header className="topbar">
        <div className="brand">
          <span className="brand-mark">\u25C8</span>
          <div>
            <h1>NEXUS PARSER</h1>
            <p className="tagline">Multi-format intelligence extraction</p>
          </div>
        </div>
        <div className="top-stats">
          {result && (
            <>
              <div className="stat">
                <span className="stat-val">{result.count}</span>
                <span className="stat-label">emails</span>
              </div>
              <div className="stat">
                <span className="stat-val">{result.rows ?? 0}</span>
                <span className="stat-label">rows</span>
              </div>
              <FormatBadge format={result.format} />
            </>
          )}
        </div>
      </header>

      <div className="layout">
        <section className="panel controls">
          <h2 className="panel-title">Target acquisition</h2>
          <form onSubmit={handleSubmit}>
            <label>
              Source URL
              <input
                type="url"
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                placeholder="https://\u2026  pdf \u00b7 html \u00b7 js \u00b7 xlsx \u00b7 csv \u00b7 web"
                required
              />
            </label>

            <button
              type="button"
              className="linkish"
              onClick={() => setShowAdvanced((v) => !v)}
            >
              {showAdvanced ? 'Hide' : 'Show'} advanced channels
            </button>

            {showAdvanced && (
              <div className="advanced">
                <label>
                  Telegram bot token
                  <input
                    type="text"
                    value={botToken}
                    onChange={(e) => setBotToken(e.target.value)}
                    placeholder="Optional"
                  />
                </label>
                <label>
                  Telegram chat ID
                  <input
                    type="text"
                    value={chatId}
                    onChange={(e) => setChatId(e.target.value)}
                    placeholder="Optional"
                  />
                </label>
                <label>
                  Admin email report
                  <input
                    type="email"
                    value={adminEmail}
                    onChange={(e) => setAdminEmail(e.target.value)}
                    placeholder="admin@example.com"
                  />
                </label>
              </div>
            )}

            <button type="submit" className="run-btn" disabled={loading}>
              {loading ? (
                <span className="pulse">Extracting signal\u2026</span>
              ) : (
                'Run extraction'
              )}
            </button>
          </form>
          {error && <p className="error">{error}</p>}

          <div className="formats-hint">
            <span>PDF</span>
            <span>HTML</span>
            <span>JS</span>
            <span>CSV</span>
            <span>JSON</span>
            <span>XLSX</span>
            <span>WEB</span>
          </div>
        </section>

        <section className="panel results">
          {!result && !loading && (
            <div className="empty">
              <div className="empty-icon">\u2B21</div>
              <p>No extraction yet. Paste a URL and run the pipeline.</p>
            </div>
          )}

          {loading && (
            <div className="empty">
              <div className="loader" />
              <p>Parsing source \u00b7 detecting format \u00b7 extracting entities\u2026</p>
            </div>
          )}

          {result && (
            <>
              <div className="result-head">
                <div>
                  <h2 className="panel-title">Extraction payload</h2>
                  <p className="target-url" title={result.target}>
                    {result.target}
                  </p>
                </div>
                <div className="bulk-actions">
                  <button type="button" className="ghost-btn" onClick={copyAllEmails}>
                    Copy emails
                  </button>
                  <button type="button" className="ghost-btn" onClick={copyAllAsCsv}>
                    Copy CSV
                  </button>
                  <button type="button" className="ghost-btn" onClick={copyAllAsJson}>
                    Copy JSON
                  </button>
                </div>
              </div>

              <div className="tabs">
                <button
                  type="button"
                  className={tab === 'emails' ? 'tab active' : 'tab'}
                  onClick={() => setTab('emails')}
                >
                  Emails ({result.count})
                </button>
                <button
                  type="button"
                  className={tab === 'table' ? 'tab active' : 'tab'}
                  onClick={() => setTab('table')}
                >
                  Data table ({result.preview?.length || 0})
                </button>
                <button
                  type="button"
                  className={tab === 'raw' ? 'tab active' : 'tab'}
                  onClick={() => setTab('raw')}
                >
                  Raw
                </button>
              </div>

              {tab === 'emails' && (
                <div className="emails-panel">
                  <input
                    className="filter"
                    type="search"
                    placeholder="Filter emails\u2026"
                    value={filter}
                    onChange={(e) => setFilter(e.target.value)}
                  />
                  <div className="item-list">
                    {filteredEmails.length === 0 && (
                      <p className="muted">No emails in this extract.</p>
                    )}
                    {filteredEmails.map((email, i) => (
                      <div key={`${email}-${i}`} className="item-row">
                        <span className="item-idx">{i + 1}</span>
                        <span className="item-text mono">{email}</span>
                        <CopyButton text={email} />
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {tab === 'table' && (
                <div className="table-wrap">
                  {(!result.preview || result.preview.length === 0) && (
                    <p className="muted">No tabular rows returned for this format.</p>
                  )}
                  {result.preview && result.preview.length > 0 && (
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>#</th>
                          {(result.headers || []).map((h, i) => (
                            <th key={i}>{h || `col_${i}`}</th>
                          ))}
                          <th></th>
                        </tr>
                      </thead>
                      <tbody>
                        {result.preview.map((row, ri) => {
                          const line = row.join('\t');
                          return (
                            <tr key={ri}>
                              <td className="idx">{ri + 1}</td>
                              {row.map((cell, ci) => (
                                <td key={ci}>
                                  <span className="cell">{String(cell ?? '')}</span>
                                </td>
                              ))}
                              <td>
                                <CopyButton text={line} label="\u2398" />
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  )}
                  {(result.rows || 0) > (result.preview?.length || 0) && (
                    <p className="muted small">
                      Showing first {result.preview?.length} of {result.rows} rows.
                      Full set is in the emailed Excel report.
                    </p>
                  )}
                </div>
              )}

              {tab === 'raw' && (
                <div className="raw-panel">
                  <pre className="raw-pre">
                    {JSON.stringify(
                      {
                        format: result.format,
                        target: result.target,
                        count: result.count,
                        rows: result.rows,
                        headers: result.headers,
                        matches: result.matches,
                        preview: result.preview,
                      },
                      null,
                      2
                    )}
                  </pre>
                  <CopyButton
                    text={JSON.stringify(result, null, 2)}
                    label="Copy full JSON"
                  />
                </div>
              )}
            </>
          )}
        </section>
      </div>

      <section className="panel history">
        <h2 className="panel-title">Audit trail</h2>
        {history.length === 0 ? (
          <p className="muted">No prior runs recorded.</p>
        ) : (
          <div className="history-grid">
            {history.map((h) => (
              <div key={h.id} className="history-card">
                <div className="history-top">
                  <span className="badge">#{h.id}</span>
                  <CopyButton text={h.target_url} label="URL" />
                </div>
                <p className="history-url">{h.target_url}</p>
                <div className="history-meta">
                  <span>{h.created_at}</span>
                  <span>{h.matches?.length || 0} items</span>
                </div>
                {(h.matches || []).slice(0, 3).map((m, i) => (
                  <div key={i} className="item-row compact">
                    <span className="item-text mono">{m}</span>
                    <CopyButton text={m} />
                  </div>
                ))}
                {(h.matches?.length || 0) > 3 && (
                  <p className="muted small">+{(h.matches?.length || 0) - 3} more</p>
                )}
              </div>
            ))}
          </div>
        )}
      </section>

      <link rel="stylesheet" href="/nexus-ui.css" />
    </div>
  );
}
