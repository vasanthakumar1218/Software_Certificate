import { useState } from 'react';
import { Loader2, Lock } from 'lucide-react';
import { api } from '../api';
import type { AuthUser } from '../types';

interface LoginScreenProps {
  onSuccess: (user: AuthUser) => void;
}

export function LoginScreen({ onSuccess }: LoginScreenProps) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!username.trim() || !password) {
      setError('Enter both username and password.');
      return;
    }
    setError(null);
    setBusy(true);
    try {
      const res = await api.login(username.trim(), password);
      onSuccess(res.user);
    } catch (err: any) {
      setError(err.message || 'Login failed.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="container" style={{ maxWidth: 420, marginTop: 90 }}>
      <div className="card">
        <div className="card-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <div className="brand-badge">AII</div>
            <div>
              <h2 className="card-title">Accurate India Instruments</h2>
              <span className="card-subtitle">Authorized Calibration Portal Login</span>
            </div>
          </div>
        </div>
        <div className="card-body">
          {error && (
            <div className="alert alert-error" style={{ marginBottom: 14 }}>
              {error}
            </div>
          )}
          <form onSubmit={handleSubmit} className="stack-sm">
            <div className="field">
              <label>Username</label>
              <input
                type="text"
                className="input-editable"
                autoComplete="username"
                placeholder="Enter username"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
              />
            </div>
            <div className="field">
              <label>Password</label>
              <input
                type="password"
                className="input-editable"
                autoComplete="current-password"
                placeholder="Enter password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
              />
            </div>
            <button type="submit" className="btn btn-primary" disabled={busy} style={{ marginTop: 6 }}>
              {busy ? <Loader2 size={15} className="spin" /> : <Lock size={15} />}
              Sign In
            </button>
          </form>
        </div>
      </div>
    </div>
  );
}
