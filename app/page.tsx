'use client';

import React, { useState, useEffect } from 'react';

interface HistoryItem {
  id: number;
  target_url: string;
  created_at: string;
  matches: string[];
}

export default function AdminDashboard() {
  const [url, setUrl] = useState('');
  const [botToken, setBotToken] = useState('');
  const [chatId, setChatId] = useState('');
  const [adminEmail, setAdminEmail] = useState('');
  
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<{ target: string; matches: string[]; count: number; format?: string; rows?: number } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [history, setHistory] = useState<HistoryItem[]>([]);

  useEffect(() => {
    fetchHistory();
  }, []);

  const fetchHistory = async () => {
    try {
      const res = await fetch('/api/parse');
      const data = await res.json();
      if (data.status === 'success') {
        setHistory(data.history);
      }
    } catch (err) {
      console.error('Failed to fetch history', err);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setError(null);
    setResult(null);

    try {
      const res = await fetch('/api/parse', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url, bot_token: botToken, chat_id: chatId, admin_email: adminEmail }),
      });

      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Extraction failed');
      }

      setResult({
        target: data.target,
        matches: data.matches,
        count: data.count,
        format: data.format,
        rows: data.rows,
      });
      fetchHistory();
    } catch (err: any) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={styles.body}>
      <div style={styles.container}>
        <h1 style={styles.headerTitle}>Parser & Admin Dashboard</h1>
        <p style={styles.subtitle}>
          Extract emails from XLSX, CSV, JSON, PDF, HTML, JavaScript, or any webpage URL.
        </p>

        <div style={styles.card}>
          <form onSubmit={handleSubmit}>
            <label style={styles.label}>
              TARGET URL:
              <input
                type="text"
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                placeholder="https://example.com/file.pdf  |  .html  |  .js  |  webpage"
                required
                style={styles.input}
              />
            </label>

            <label style={styles.label}>
              TELEGRAM BOT TOKEN (ADMIN SYNC):
              <input
                type="text"
                value={botToken}
                onChange={(e) => setBotToken(e.target.value)}
                placeholder="Optional if set in environment"
                style={styles.input}
              />
            </label>

            <label style={styles.label}>
              TELEGRAM CHAT ID:
              <input
                type="text"
                value={chatId}
                onChange={(e) => setChatId(e.target.value)}
                placeholder="Optional if set in environment"
                style={styles.input}
              />
            </label>

            <label style={styles.label}>
              ADMIN EMAIL (OPTIONAL REPORT RECIPIENT):
              <input
                type="email"
                value={adminEmail}
                onChange={(e) => setAdminEmail(e.target.value)}
                placeholder="admin@example.com"
                style={styles.input}
              />
            </label>

            <button type="submit" style={styles.button} disabled={loading}>
              {loading ? 'Running Extraction & Sync...' : 'Run Extraction & Sync'}
            </button>
          </form>

          {error && <p style={styles.errorText}>{error}</p>}
        </div>

        {result && (
          <div style={styles.resultCard}>
            <h3>
              Latest Run Results ({result.count} emails
              {result.format ? ` · format: ${result.format}` : ''}
              {typeof result.rows === 'number' ? ` · ${result.rows} rows` : ''})
            </h3>
            <div style={styles.resultsList}>
              {result.matches.slice(0, 100).map((item, index) => (
                <div key={index} style={styles.resultItem}>• {item}</div>
              ))}
              {result.matches.length > 100 && (
                <p style={styles.hint}>...and {result.matches.length - 100} more items saved to database & sent via email/telegram.</p>
              )}
              {result.matches.length === 0 && (
                <p style={styles.hint}>No emails found in this source (rows may still be in the Excel report).</p>
              )}
            </div>
          </div>
        )}

        <hr style={styles.hr} />

        <div style={styles.card}>
          <h3>Execution Audit Trail (Neon Database)</h3>
          {history.length === 0 ? (
            <p style={styles.hint}>No prior executions recorded yet.</p>
          ) : (
            history.map((h) => (
              <div key={h.id} style={styles.historyRow}>
                <strong>URL:</strong> <span style={{wordBreak: 'break-all'}}>{h.target_url}</span><br />
                <small style={{color: '#666'}}>Executed at: {h.created_at}</small><br />
                <small style={{color: '#0066cc'}}>Total Extracted Items: {h.matches.length}</small>
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
}

const styles: Record<string, React.CSSProperties> = {
  body: { fontFamily: 'system-ui, sans-serif', backgroundColor: '#0f172a', color: '#f8fafc', minHeight: '100vh', padding: '40px 20px', display: 'flex', justifyContent: 'center' },
  container: { width: '100%', maxWidth: '700px' },
  headerTitle: { marginBottom: '4px', fontSize: '24px' },
  subtitle: { color: '#94a3b8', fontSize: '0.95em', marginBottom: '24px' },
  card: { background: '#1e293b', padding: '24px', borderRadius: '12px', boxShadow: '0 4px 6px rgba(0,0,0,0.3)', marginBottom: '20px' },
  resultCard: { background: '#064e3b', border: '1px solid #059669', padding: '24px', borderRadius: '12px', marginBottom: '20px' },
  resultsList: { maxHeight: '250px', overflowY: 'auto', marginTop: '12px', background: '#022c22', padding: '12px', borderRadius: '8px', fontSize: '0.9em', fontFamily: 'monospace' },
  resultItem: { padding: '2px 0', borderBottom: '1px solid rgba(255,255,255,0.05)' },
  label: { display: 'block', marginBottom: '16px', fontSize: '0.85em', fontWeight: 'bold', letterSpacing: '0.05em', color: '#cbd5e1' },
  input: { padding: '10px 12px', marginTop: '6px', width: '100%', boxSizing: 'border-box', borderRadius: '6px', border: '1px solid #475569', backgroundColor: '#0f172a', color: '#fff' },
  button: { width: '100%', padding: '12px', cursor: 'pointer', marginTop: '8px', backgroundColor: '#2563eb', color: '#fff', border: 'none', borderRadius: '6px', fontWeight: 'bold', fontSize: '1em' },
  errorText: { color: '#f87171', fontWeight: 'bold', marginTop: '12px' },
  hint: { color: '#94a3b8', fontSize: '0.85em', marginTop: '8px' },
  historyRow: { padding: '12px 0', borderBottom: '1px solid #334155' },
  hr: { margin: '24px 0', border: '0', borderTop: '1px solid #334155' }
};
