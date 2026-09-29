'use client';

import { useState, useEffect } from 'react';

export default function Dashboard() {
  const [url, setUrl] = useState('');
  const [botToken, setBotToken] = useState('');
  const [chatId, setChatId] = useState('');
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<any>(null);
  const [history, setHistory] = useState<any[]>([]);
  const [error, setError] = useState('');

  // 1. Load saved credentials from browser storage on initial page load
  useEffect(() => {
    const savedToken = localStorage.getItem('saved_bot_token');
    const savedChatId = localStorage.getItem('saved_chat_id');
    if (savedToken) setBotToken(savedToken);
    if (savedChatId) setChatId(savedChatId);
    fetchHistory();
  }, []);

  // Handlers that update state and save to localStorage simultaneously
  const handleTokenChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const val = e.target.value;
    setBotToken(val);
    localStorage.setItem('saved_bot_token', val);
  };

  const handleChatIdChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const val = e.target.value;
    setChatId(val);
    localStorage.setItem('saved_chat_id', val);
  };

  // Fetch past execution history from Neon on load
  const fetchHistory = async () => {
    try {
      const res = await fetch('/api/parse');
      const data = await res.json();
      if (res.ok && data.history) {
        setHistory(data.history);
      }
    } catch (err) {
      console.error('Failed to load history', err);
    }
  };

  const handleRunPipeline = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setError('');
    setResult(null);

    try {
      const res = await fetch('/api/parse', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url, bot_token: botToken, chat_id: chatId }),
      });

      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to process request');
      setResult(data);
      fetchHistory(); // Refresh history table automatically
    } catch (err: any) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  return (
    <main style={{ maxWidth: '800px', margin: '40px auto', fontFamily: 'sans-serif', padding: '20px' }}>
      <h1>Parser & Admin Dashboard</h1>
      <p style={{ color: '#666' }}>Manage extraction targets, trigger alerts, and audit historical results.</p>

      <form onSubmit={handleRunPipeline} style={{ display: 'flex', flexDirection: 'column', gap: '15px', marginTop: '20px' }}>
        <div>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px' }}>Target URL:</label>
          <input
            type="url"
            value={url}
            onChange={(e) => setUrl(e.target.value)}
            placeholder="https://example.com"
            required
            style={{ width: '100%', padding: '10px', borderRadius: '4px', border: '1px solid #ccc' }}
          />
        </div>

        <div>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px' }}>Telegram Bot Token (Admin Sync):</label>
          <input
            type="text"
            value={botToken}
            onChange={handleTokenChange}
            placeholder="123456789:ABCdefGhIJKlmNoPQRsTUVwxyZ"
            style={{ width: '100%', padding: '10px', borderRadius: '4px', border: '1px solid #ccc' }}
          />
        </div>

        <div>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '5px' }}>Telegram Chat ID:</label>
          <input
            type="text"
            value={chatId}
            onChange={handleChatIdChange}
            placeholder="-100123456789"
            style={{ width: '100%', padding: '10px', borderRadius: '4px', border: '1px solid #ccc' }}
          />
        </div>

        <button
          type="submit"
          disabled={loading}
          style={{ padding: '12px', background: '#0070f3', color: '#fff', border: 'none', borderRadius: '4px', fontWeight: 'bold', cursor: 'pointer' }}
        >
          {loading ? 'Processing Pipeline...' : 'Run Extraction & Sync'}
        </button>
      </form>

      {error && (
        <div style={{ marginTop: '20px', padding: '15px', background: '#ffebee', color: '#c62828', borderRadius: '4px' }}>
          <strong>Error:</strong> {error}
        </div>
      )}

      {result && (
        <div style={{ marginTop: '20px', padding: '15px', background: '#e8f5e9', border: '1px solid #c8e6c9', borderRadius: '4px', color: '#1b5e20' }}>
          <h3 style={{ marginTop: 0, color: '#1b5e20' }}>Latest Run Results ({result.count} found)</h3>
          <ul style={{ maxHeight: '150px', overflowY: 'auto', paddingLeft: '20px', color: '#2e7d32' }}>
            {result.matches.map((item: string, idx: number) => (
              <li key={idx} style={{ fontFamily: 'monospace', color: '#0d3b10' }}>{item}</li>
            ))}
          </ul>
        </div>
      )}

      <hr style={{ margin: '40px 0', border: '0', borderTop: '1px solid #ddd' }} />

      <h2>Execution Audit Trail (Neon Database)</h2>
      {history.length === 0 ? (
        <p style={{ color: '#777' }}>No historical runs recorded yet.</p>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '15px', marginTop: '15px' }}>
          {history.map((run) => (
            <div key={run.id} style={{ border: '1px solid #ddd', padding: '15px', borderRadius: '6px', background: '#fafafa' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '8px' }}>
                <strong style={{ color: '#0070f3' }}>{run.target_url}</strong>
                <span style={{ fontSize: '0.85rem', color: '#666' }}>{run.created_at}</span>
              </div>
              <div style={{ fontSize: '0.9rem', color: '#444' }}>
                <strong>Matches ({run.matches.length}):</strong>
                <div style={{ fontFamily: 'monospace', background: '#fff', padding: '8px', borderRadius: '4px', marginTop: '5px', maxHeight: '100px', overflowY: 'auto', border: '1px solid #eee' }}>
                  {run.matches.join(', ')}
                </div>
              </div>
            </div>
          ))}
        </div>
      )}
    </main>
  );
}
