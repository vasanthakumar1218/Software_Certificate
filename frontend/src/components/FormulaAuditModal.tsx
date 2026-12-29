import { AlertTriangle, CheckCircle2, Info, X } from 'lucide-react';
import type { TemplateAudit } from '../types';

interface FormulaAuditModalProps {
  audit: TemplateAudit | null;
  onClose: () => void;
}

export function FormulaAuditModal({ audit, onClose }: FormulaAuditModalProps) {
  if (!audit) return null;

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="card-header">
          <div>
            <h2 className="card-title">Master Excel Template — Formula & Integrity Audit</h2>
            <span className="card-subtitle">
              Read-only inspection of original BORE GAUGE.xlsx (never modified by software)
            </span>
          </div>
          <button className="btn btn-secondary btn-sm" onClick={onClose}>
            <X size={14} /> Close
          </button>
        </div>

        <div className="modal-body stack-sm" style={{ gap: 16 }}>
          <div className="alert alert-ok">
            <CheckCircle2 size={16} style={{ flexShrink: 0, marginTop: 2 }} />
            <div>
              <strong>Master Template Untouched:</strong>{' '}
              <span className="mono">{audit.template_path}</span>
              <br />
              <strong>SHA-256:</strong>{' '}
              <span className="mono" style={{ fontSize: 11.5 }}>{audit.sha256}</span>
              <br />
              <strong>Print Area:</strong> <span className="mono">{audit.print_area}</span> |{' '}
              <strong>Sheets:</strong>{' '}
              {audit.sheets.map((s) => `${s.name} (${s.state})`).join(', ')}
            </div>
          </div>

          <div>
            <h3 style={{ fontSize: 13.5, margin: '0 0 8px' }}>
              Technical Verification Items Detected in Original Template
            </h3>
            <div className="stack-sm">
              {audit.known_anomalies.map((a) => (
                <div
                  key={a.cell}
                  className={`alert ${a.severity === 'warning' ? 'alert-warning' : 'alert-info'}`}
                >
                  {a.severity === 'warning' ? (
                    <AlertTriangle size={16} style={{ flexShrink: 0, marginTop: 2 }} />
                  ) : (
                    <Info size={16} style={{ flexShrink: 0, marginTop: 2 }} />
                  )}
                  <div>
                    <strong>
                      Cell {a.cell} — {a.label}
                    </strong>{' '}
                    <span className="mono" style={{ fontSize: 11.5 }}>
                      ({a.template_value})
                    </span>
                    <div style={{ marginTop: 3 }}>{a.description}</div>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div>
            <h3 style={{ fontSize: 13.5, margin: '0 0 8px' }}>Complete Formula Check Table (FRONT Sheet)</h3>
            <table className="data-table">
              <thead>
                <tr>
                  <th>Cell</th>
                  <th>Label</th>
                  <th>Formula in Template</th>
                  <th>Original Sample Value</th>
                  <th>Status</th>
                </tr>
              </thead>
              <tbody>
                {audit.formula_checks.map((fc) => (
                  <tr key={fc.cell}>
                    <td className="mono" style={{ fontWeight: 700 }}>{fc.cell}</td>
                    <td>{fc.label}</td>
                    <td className="mono">{fc.formula || <em style={{ color: '#b91c1c' }}>NONE (Hardcoded!)</em>}</td>
                    <td className="mono">{fc.cached_value ?? '—'}</td>
                    <td>
                      {fc.status === 'ok' ? (
                        <span className="badge badge-calculated">Formula OK</span>
                      ) : fc.status === 'suspicious_reference' ? (
                        <span className="badge badge-info">Verify Ref</span>
                      ) : (
                        <span className="badge badge-warning">Missing Formula</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}
