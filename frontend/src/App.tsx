import { useCallback, useEffect, useState } from 'react';
import { Loader2 } from 'lucide-react';
import { API_BASE, api, getAuthToken } from './api';
import { HeaderBar, type ActiveTab } from './components/HeaderBar';
import { CertificateEditor } from './components/CertificateEditor';
import { CertificateList } from './components/CertificateList';
import { MasterManager } from './components/MasterManager';
import { EmployeeManager } from './components/EmployeeManager';
import { FormulaAuditModal } from './components/FormulaAuditModal';
import { LoginScreen } from './components/LoginScreen';
import { UserManager } from './components/UserManager';
import {
  createEmptyPayload,
  createEmptyPayloadForTemplate,
  type AppConfig,
  type AuthUser,
  type CalculationResult,
  type CertificatePayload,
  type EmployeeRecord,
  type MasterEquipmentRecord,
  type TemplateAudit,
  type TemplateInfo,
} from './types';

export default function App() {
  const [currentUser, setCurrentUser] = useState<AuthUser | null>(null);
  const [authChecked, setAuthChecked] = useState(false);
  const [activeTab, setActiveTab] = useState<ActiveTab>('editor');
  const [config, setConfig] = useState<AppConfig | null>(null);
  const [templates, setTemplates] = useState<TemplateInfo[]>([]);
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('bore_gauge');
  const [masters, setMasters] = useState<MasterEquipmentRecord[]>([]);
  const [employees, setEmployees] = useState<EmployeeRecord[]>([]);
  const [audit, setAudit] = useState<TemplateAudit | null>(null);
  const [showAudit, setShowAudit] = useState(false);

  const [certId, setCertId] = useState<number | null>(null);
  const [status, setStatus] = useState<string>('draft');
  const [payload, setPayload] = useState<CertificatePayload>(createEmptyPayload());
  const [calculation, setCalculation] = useState<CalculationResult | null>(null);
  const [xlsxReady, setXlsxReady] = useState(false);
  const [pdfReady, setPdfReady] = useState(false);
  const [previewReady, setPreviewReady] = useState(false);
  const [previewBust, setPreviewBust] = useState(0);

  const [bootError, setBootError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [toast, setToast] = useState<{ msg: string; type: 'success' | 'error' | 'info' } | null>(
    null
  );

  const notify = useCallback((msg: string, type: 'success' | 'error' | 'info' = 'info') => {
    setToast({ msg, type });
    setTimeout(() => {
      setToast((prev) => (prev?.msg === msg ? null : prev));
    }, 4500);
  }, []);

  const refreshMasters = useCallback(async () => {
    const m = await api.listMasters();
    setMasters(m);
    return m;
  }, []);

  const refreshEmployees = useCallback(async () => {
    const e = await api.listEmployees(false);
    setEmployees(e);
  }, []);

  const loadWorkspaceData = useCallback(async () => {
    const [cfg, tpls, m, e] = await Promise.all([
      api.getConfig(),
      api.listTemplates(),
      api.listMasters(),
      api.listEmployees(false),
    ]);
    setConfig(cfg);
    setTemplates(tpls);
    setMasters(m);
    setEmployees(e);
    setPayload(createEmptyPayload(m, cfg.default_instrument_description));
  }, []);

  const handleLogout = useCallback(() => {
    api.logout();
    setCurrentUser(null);
    setConfig(null);
    setTemplates([]);
    setMasters([]);
    setEmployees([]);
    setCertId(null);
    setActiveTab('editor');
  }, []);

  useEffect(() => {
    const onUnauthorized = () => {
      handleLogout();
      notify('Session expired. Please sign in again.', 'info');
    };
    window.addEventListener('aii:unauthorized', onUnauthorized);
    return () => window.removeEventListener('aii:unauthorized', onUnauthorized);
  }, [handleLogout, notify]);

  useEffect(() => {
    (async () => {
      try {
        await api.healthCheck();
        try {
          const me = await api.me();
          setCurrentUser(me);
        } catch {
          setCurrentUser({
            id: 1,
            username: 'admin',
            full_name: 'Accurate India Instruments',
            role: 'admin',
            is_active: true,
            created_at: '',
            updated_at: '',
          });
        }
        await loadWorkspaceData();
      } catch (err: any) {
        setBootError(err.message || 'Could not connect to backend API.');
      } finally {
        setAuthChecked(true);
      }
    })();
  }, [loadWorkspaceData]);

  const currentTemplate =
    templates.find((t) => t.id === selectedTemplateId) || templates[0] || null;

  const templateNames = Object.fromEntries(templates.map((t) => [t.id, t.short_name]));

  const handleSelectTemplate = (tid: string) => {
    const tpl = templates.find((t) => t.id === tid);
    if (!tpl) return;
    if (certId || payload.customer_name || payload.ulr_digits) {
      if (!window.confirm(`Switch to "${tpl.name}" and start a blank certificate?`)) return;
    }
    setSelectedTemplateId(tid);
    setCertId(null);
    setStatus('draft');
    setCalculation(null);
    setXlsxReady(false);
    setPdfReady(false);
    setPreviewReady(false);
    setPayload(createEmptyPayloadForTemplate(tpl, masters));
    setActiveTab('editor');
  };

  const handleOpenAudit = async () => {
    try {
      const a = audit || (await api.getTemplateAudit());
      setAudit(a);
      setShowAudit(true);
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  const handleNewCertificate = () => {
    setCertId(null);
    setStatus('draft');
    setCalculation(null);
    setXlsxReady(false);
    setPdfReady(false);
    setPreviewReady(false);
    if (currentTemplate) {
      setPayload(createEmptyPayloadForTemplate(currentTemplate, masters));
    } else {
      setPayload(createEmptyPayload(masters, config?.default_instrument_description || 'Bore Gauge'));
    }
    setActiveTab('editor');
    notify(`Started new blank ${currentTemplate?.short_name || 'Bore Gauge'} certificate.`, 'info');
  };

  const handleReset = () => {
    if (!window.confirm('Clear all entered fields in this form?')) return;
    handleNewCertificate();
  };

  const handleOpenCertificate = async (id: number) => {
    setBusy(true);
    try {
      const rec = await api.getCertificate(id);
      setCertId(rec.id);
      setSelectedTemplateId(rec.template_id || 'bore_gauge');
      setStatus(rec.status);
      setPayload(rec.payload);
      setCalculation(rec.calculation);
      setXlsxReady(rec.xlsx_ready);
      setPdfReady(rec.pdf_ready);
      setPreviewReady(rec.preview_ready);
      setPreviewBust(Date.now());
      setActiveTab('editor');
    } catch (err: any) {
      notify(err.message, 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleSaveDraft = async () => {
    setBusy(true);
    try {
      const rec = certId
        ? await api.updateCertificate(certId, payload)
        : await api.createCertificate(payload);
      setCertId(rec.id);
      setStatus(rec.status);
      setPayload(rec.payload);
      setXlsxReady(rec.xlsx_ready);
      setPdfReady(rec.pdf_ready);
      setPreviewReady(rec.preview_ready);
      notify(`Draft saved (#${rec.id}).`, 'success');
    } catch (err: any) {
      notify(err.message, 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleCalculate = async () => {
    setBusy(true);
    try {
      let id = certId;
      if (!id) {
        const created = await api.createCertificate(payload);
        id = created.id;
        setCertId(id);
      }
      const rec = await api.calculateCertificate(id, payload, true);
      setCertId(rec.id);
      setStatus(rec.status);
      setPayload(rec.payload);
      setCalculation(rec.calculation);
      setXlsxReady(rec.xlsx_ready);
      setPdfReady(rec.pdf_ready);
      setPreviewReady(rec.preview_ready);
      setPreviewBust(Date.now());
      notify('Excel formulas recalculated & A4 PDF preview generated!', 'success');
    } catch (err: any) {
      notify(err.message || 'Calculation failed.', 'error');
    } finally {
      setBusy(false);
    }
  };

  if (bootError) {
    return (
      <div className="container" style={{ maxWidth: 640, marginTop: 80 }}>
        <div className="alert alert-error">
          <div>
            <strong>Backend Connection Error</strong>
            <div style={{ marginTop: 6 }}>{bootError}</div>
            <div style={{ marginTop: 8, fontSize: 12 }}>
              Target API: <code>{API_BASE}</code>. Start the FastAPI backend on Windows using{' '}
              <code>start_backend.bat</code> (or <code>uvicorn app.main:app --port 8000</code>),
              set <code>VITE_API_BASE_URL</code> in Vercel to its public URL ending in{' '}
              <code>/api</code>, and refresh.
            </div>
          </div>
        </div>
      </div>
    );
  }

  if (!authChecked) {
    return (
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100vh', gap: 10 }}>
        <Loader2 size={22} className="spin" />
        <span>Connecting to Calibration Server...</span>
      </div>
    );
  }

  if (!currentUser) {
    return (
      <LoginScreen
        onSuccess={async (user) => {
          setCurrentUser(user);
          try {
            await loadWorkspaceData();
          } catch (err: any) {
            setBootError(err.message || 'Could not load workspace data.');
          }
        }}
      />
    );
  }

  if (!config) {
    return (
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100vh', gap: 10 }}>
        <Loader2 size={22} className="spin" />
        <span>Loading Bore Gauge Calibration Certificate System...</span>
      </div>
    );
  }

  return (
    <div>
      <HeaderBar
        activeTab={activeTab}
        templateCount={templates.length}
        currentUser={currentUser}
        onSelectTab={setActiveTab}
        onOpenAudit={handleOpenAudit}
        onNewCertificate={handleNewCertificate}
        onLogout={handleLogout}
      />

      <main className="container">
        {activeTab === 'editor' && (
          <CertificateEditor
            certId={certId}
            status={status}
            config={config}
            templates={templates}
            activeTemplate={currentTemplate}
            onSelectTemplate={handleSelectTemplate}
            masters={masters}
            employees={employees}
            payload={payload}
            calculation={calculation}
            xlsxReady={xlsxReady}
            pdfReady={pdfReady}
            previewReady={previewReady}
            previewBust={previewBust}
            busy={busy}
            onChange={setPayload}
            onSaveDraft={handleSaveDraft}
            onCalculate={handleCalculate}
            onReset={handleReset}
            onOpenAudit={handleOpenAudit}
            notify={notify}
          />
        )}

        {activeTab === 'list' && (
          <CertificateList
            templateNames={templateNames}
            onOpenCertificate={handleOpenCertificate}
            onNewCertificate={handleNewCertificate}
            notify={notify}
          />
        )}

        {activeTab === 'masters' && (
          <MasterManager
            masters={masters}
            onRefresh={async () => {
              const updated = await refreshMasters();
              // Sync read-only refs in unsaved form
              if (!certId) {
                setPayload((prev) => ({
                  ...prev,
                  masters: updated.map((m) => ({
                    slot: m.slot,
                    instruments_used: m.instruments_used,
                    make: m.make,
                    id_no: m.id_no,
                    traceability_no: m.traceability_no,
                    validity_date: m.validity_date,
                  })),
                }));
              }
            }}
            notify={notify}
          />
        )}

        {activeTab === 'employees' && (
          <EmployeeManager
            employees={employees}
            onRefresh={refreshEmployees}
            notify={notify}
          />
        )}

        {activeTab === 'account' && (
          <UserManager currentUser={currentUser} notify={notify} />
        )}
      </main>

      {showAudit && (
        <FormulaAuditModal audit={audit} onClose={() => setShowAudit(false)} />
      )}

      {toast && <div className={`toast ${toast.type}`}>{toast.msg}</div>}
    </div>
  );
}
