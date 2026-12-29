import { useState } from 'react';
import { AlertTriangle, CheckCircle2, Save } from 'lucide-react';
import { api } from '../api';
import type { MasterEquipmentRecord } from '../types';

interface MasterManagerProps {
  masters: MasterEquipmentRecord[];
  onRefresh: () => Promise<void>;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export function MasterManager({ masters, onRefresh, notify }: MasterManagerProps) {
  const [edits, setEdits] = useState<
    Record<number, { traceability_no: string; validity_date: string }>
  >({});
  const [savingSlot, setSavingSlot] = useState<number | null>(null);

  const getValue = (m: MasterEquipmentRecord) =>
    edits[m.slot] || { traceability_no: m.traceability_no, validity_date: m.validity_date };

  const isExpired = (iso: string) => {
    if (!iso) return false;
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const d = new Date(iso);
    return !Number.isNaN(d.getTime()) && d < today;
  };

  const handleSave = async (m: MasterEquipmentRecord) => {
    const val = getValue(m);
    setSavingSlot(m.slot);
    try {
      await api.updateMaster(m.slot, val.traceability_no, val.validity_date);
      await onRefresh();
      setEdits((prev) => {
        const next = { ...prev };
        delete next[m.slot];
        return next;
      });
      notify(`Updated ${m.instruments_used} (${m.id_no})`, 'success');
    } catch (e: any) {
      notify(e.message, 'error');
    } finally {
      setSavingSlot(null);
    }
  };

  return (
    <div className="card">
      <div className="card-header">
        <div>
          <h2 className="card-title">Master Equipment Details</h2>
          <span className="card-subtitle">
            Instruments Used, Make, and ID Number are locked to preserve the approved Excel template.
            Only Traceability Number and Validity Date are editable.
          </span>
        </div>
      </div>
      <div className="card-body">
        <div className="alert alert-info" style={{ marginBottom: 16 }}>
          Changes saved here become the defaults for newly created certificates. Existing saved
          certificates keep their recorded traceability snapshot.
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table className="data-table">
            <thead>
              <tr>
                <th>Slot</th>
                <th>Instruments Used (Locked)</th>
                <th>Make (Locked)</th>
                <th>ID No (Locked)</th>
                <th style={{ minWidth: 280 }}>Master Traceability No (Editable)</th>
                <th style={{ minWidth: 180 }}>Validity Date (Editable)</th>
                <th>Status</th>
                <th>Action</th>
              </tr>
            </thead>
            <tbody>
              {masters.map((m) => {
                const v = getValue(m);
                const expired = isExpired(v.validity_date);
                return (
                  <tr key={m.slot}>
                    <td className="mono">#{m.slot}</td>
                    <td>
                      <input className="input-readonly" readOnly value={m.instruments_used} />
                    </td>
                    <td>
                      <input className="input-readonly" readOnly value={m.make} />
                    </td>
                    <td>
                      <input className="input-readonly mono" readOnly value={m.id_no} />
                    </td>
                    <td>
                      <textarea
                        className="textarea-editable mono"
                        rows={2}
                        style={{ minHeight: 58, fontSize: 12.5 }}
                        value={v.traceability_no}
                        onChange={(e) =>
                          setEdits((prev) => ({
                            ...prev,
                            [m.slot]: { ...v, traceability_no: e.target.value },
                          }))
                        }
                      />
                    </td>
                    <td>
                      <input
                        type="date"
                        className="input-editable"
                        value={v.validity_date}
                        onChange={(e) =>
                          setEdits((prev) => ({
                            ...prev,
                            [m.slot]: { ...v, validity_date: e.target.value },
                          }))
                        }
                      />
                    </td>
                    <td>
                      {expired ? (
                        <span className="badge badge-error">
                          <AlertTriangle size={11} /> Expired
                        </span>
                      ) : v.validity_date ? (
                        <span className="badge badge-calculated">
                          <CheckCircle2 size={11} /> Valid
                        </span>
                      ) : (
                        <span className="badge badge-warning">Missing</span>
                      )}
                    </td>
                    <td>
                      <button
                        className="btn btn-primary btn-sm"
                        disabled={savingSlot === m.slot}
                        onClick={() => handleSave(m)}
                      >
                        <Save size={13} /> Save
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
