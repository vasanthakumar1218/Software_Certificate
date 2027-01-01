import { useEffect, useState } from 'react';
import { KeyRound, Plus, Shield, Trash2 } from 'lucide-react';
import { api } from '../api';
import type { AuthRole, AuthUser } from '../types';

interface UserManagerProps {
  currentUser: AuthUser;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export function UserManager({ currentUser, notify }: UserManagerProps) {
  const [users, setUsers] = useState<AuthUser[]>([]);
  const [username, setUsername] = useState('');
  const [fullName, setFullName] = useState('');
  const [role, setRole] = useState<AuthRole>('engineer');
  const [password, setPassword] = useState('');
  const [busy, setBusy] = useState(false);

  const [curPw, setCurPw] = useState('');
  const [newPw, setNewPw] = useState('');

  const load = async () => {
    if (currentUser.role !== 'admin') return;
    try {
      setUsers(await api.listUsers());
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  useEffect(() => {
    load();
  }, [currentUser.role]);

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!username.trim() || !fullName.trim() || password.length < 8) {
      notify('Provide username, full name, and a password of at least 8 characters.', 'error');
      return;
    }
    setBusy(true);
    try {
      await api.createUser({
        username: username.trim(),
        full_name: fullName.trim(),
        role,
        password,
        is_active: true,
      });
      setUsername('');
      setFullName('');
      setRole('engineer');
      setPassword('');
      await load();
      notify('User account created.', 'success');
    } catch (err: any) {
      notify(err.message, 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleToggleActive = async (u: AuthUser) => {
    try {
      await api.updateUser(u.id, {
        full_name: u.full_name,
        role: u.role,
        is_active: !u.is_active,
      });
      await load();
      notify(`Updated ${u.username}.`, 'info');
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  const handleDelete = async (u: AuthUser) => {
    if (!window.confirm(`Delete user "${u.username}"?`)) return;
    try {
      await api.deleteUser(u.id);
      await load();
      notify(`Deleted ${u.username}.`, 'info');
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  const handleChangeOwnPassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (newPw.length < 8) {
      notify('New password must be at least 8 characters.', 'error');
      return;
    }
    try {
      await api.changePassword(curPw, newPw);
      setCurPw('');
      setNewPw('');
      notify('Password updated successfully.', 'success');
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  return (
    <div className="stack-sm" style={{ gap: 16 }}>
      <div className="card">
        <div className="card-header">
          <h2 className="card-title">
            <KeyRound size={16} /> Change Your Password ({currentUser.username})
          </h2>
        </div>
        <div className="card-body">
          <form onSubmit={handleChangeOwnPassword} className="grid-3" style={{ alignItems: 'end' }}>
            <div className="field">
              <label>Current Password</label>
              <input
                type="password"
                className="input-editable"
                value={curPw}
                onChange={(e) => setCurPw(e.target.value)}
              />
            </div>
            <div className="field">
              <label>New Password (min 8 chars)</label>
              <input
                type="password"
                className="input-editable"
                value={newPw}
                onChange={(e) => setNewPw(e.target.value)}
              />
            </div>
            <button type="submit" className="btn btn-primary">
              Update Password
            </button>
          </form>
        </div>
      </div>

      {currentUser.role === 'admin' && (
        <>
          <div className="card">
            <div className="card-header">
              <h2 className="card-title">
                <Shield size={16} /> Add User Account (RBAC)
              </h2>
            </div>
            <div className="card-body">
              <form onSubmit={handleCreate} className="grid-2" style={{ gap: 12 }}>
                <div className="field">
                  <label>Username</label>
                  <input
                    className="input-editable"
                    placeholder="e.g. mohana"
                    value={username}
                    onChange={(e) => setUsername(e.target.value)}
                  />
                </div>
                <div className="field">
                  <label>Full Name</label>
                  <input
                    className="input-editable"
                    placeholder="e.g. S.M.S. Mohana"
                    value={fullName}
                    onChange={(e) => setFullName(e.target.value)}
                  />
                </div>
                <div className="field">
                  <label>Role</label>
                  <select
                    className="select-editable"
                    value={role}
                    onChange={(e) => setRole(e.target.value as AuthRole)}
                  >
                    <option value="engineer">Engineer (Create / Edit / Calculate)</option>
                    <option value="admin">Admin (Full Access + Delete + Masters + Users)</option>
                    <option value="viewer">Viewer (Read-Only + Export)</option>
                  </select>
                </div>
                <div className="field">
                  <label>Initial Password (min 8 chars)</label>
                  <div className="row-wrap">
                    <input
                      type="password"
                      className="input-editable"
                      style={{ flex: 1 }}
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                    />
                    <button type="submit" className="btn btn-primary" disabled={busy}>
                      <Plus size={14} /> Add User
                    </button>
                  </div>
                </div>
              </form>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <h2 className="card-title">Authorized Accounts ({users.length})</h2>
            </div>
            <div className="card-body">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>Username</th>
                    <th>Full Name</th>
                    <th>Role</th>
                    <th>Status</th>
                    <th>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {users.map((u) => (
                    <tr key={u.id}>
                      <td className="mono" style={{ fontWeight: 700 }}>{u.username}</td>
                      <td>{u.full_name}</td>
                      <td><span className="badge badge-info">{u.role}</span></td>
                      <td>
                        <span className={`badge ${u.is_active ? 'badge-calculated' : 'badge-draft'}`}>
                          {u.is_active ? 'active' : 'disabled'}
                        </span>
                      </td>
                      <td>
                        <div className="row-wrap">
                          {u.id !== currentUser.id && (
                            <>
                              <button
                                className="btn btn-secondary btn-sm"
                                onClick={() => handleToggleActive(u)}
                              >
                                {u.is_active ? 'Disable' : 'Enable'}
                              </button>
                              <button
                                className="btn btn-danger btn-sm"
                                onClick={() => handleDelete(u)}
                              >
                                <Trash2 size={13} />
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
}
