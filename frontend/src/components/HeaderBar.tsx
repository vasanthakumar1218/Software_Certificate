import { FileSpreadsheet, FolderOpen, LogOut, Shield, ShieldAlert, Users, Wrench } from 'lucide-react';
import type { AuthUser } from '../types';

export type ActiveTab = 'editor' | 'list' | 'masters' | 'employees' | 'account';

interface HeaderBarProps {
  activeTab: ActiveTab;
  templateCount?: number;
  currentUser: AuthUser;
  onSelectTab: (tab: ActiveTab) => void;
  onOpenAudit: () => void;
  onNewCertificate: () => void;
  onLogout: () => void;
}

export function HeaderBar({
  activeTab,
  templateCount,
  currentUser,
  onSelectTab,
  onOpenAudit,
  onNewCertificate,
  onLogout,
}: HeaderBarProps) {
  return (
    <header className="topbar">
      <div className="topbar-inner">
        <div className="brand">
          <div className="brand-badge">AII</div>
          <div>
            <p className="brand-title">Accurate India Instruments</p>
            <p className="brand-sub">
              Multi-Instrument Calibration Certificate Automation ({templateCount || 6} Templates — Uncertainty Excluded)
            </p>
          </div>
        </div>

        <nav className="nav-tabs" aria-label="Main navigation">
          <button
            className={`nav-tab ${activeTab === 'editor' ? 'active' : ''}`}
            onClick={() => onSelectTab('editor')}
          >
            <FileSpreadsheet size={15} />
            Certificate Editor
          </button>
          <button
            className={`nav-tab ${activeTab === 'list' ? 'active' : ''}`}
            onClick={() => onSelectTab('list')}
          >
            <FolderOpen size={15} />
            Certificates
          </button>
          <button
            className={`nav-tab ${activeTab === 'masters' ? 'active' : ''}`}
            onClick={() => onSelectTab('masters')}
          >
            <Wrench size={15} />
            Master Equipment
          </button>
          <button
            className={`nav-tab ${activeTab === 'employees' ? 'active' : ''}`}
            onClick={() => onSelectTab('employees')}
          >
            <Users size={15} />
            Employees & Signatories
          </button>
          <button className="nav-tab" onClick={onOpenAudit} title="Inspect Excel template formulas">
            <ShieldAlert size={15} />
            Formula Audit
          </button>
          <button
            className={`nav-tab ${activeTab === 'account' ? 'active' : ''}`}
            onClick={() => onSelectTab('account')}
          >
            <Shield size={15} />
            {currentUser.role === 'admin' ? 'Users & Security' : 'Account'}
          </button>
          <button
            className="nav-tab"
            style={{ background: 'rgba(255,255,255,0.18)', borderColor: 'rgba(255,255,255,0.3)' }}
            onClick={onNewCertificate}
          >
            + New Certificate
          </button>
          <button
            className="nav-tab"
            onClick={onLogout}
            title={`Signed in as ${currentUser.username} (${currentUser.role})`}
          >
            <LogOut size={15} />
            Logout ({currentUser.username})
          </button>
        </nav>
      </div>
    </header>
  );
}
