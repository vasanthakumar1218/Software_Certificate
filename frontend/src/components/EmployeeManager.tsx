import { useState } from 'react';
import { Plus, Trash2, Upload, UserCheck, X } from 'lucide-react';
import { api } from '../api';
import type { EmployeeRecord } from '../types';
import { AuthImage } from './AuthImage';

interface EmployeeManagerProps {
  employees: EmployeeRecord[];
  onRefresh: () => Promise<void>;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export function EmployeeManager({ employees, onRefresh, notify }: EmployeeManagerProps) {
  const [name, setName] = useState('');
  const [designation, setDesignation] = useState('');
  const [roleType, setRoleType] = useState<'calibrated_by' | 'signatory' | 'both'>('both');
  const [submitting, setSubmitting] = useState(false);

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim() || !designation.trim()) {
      notify('Enter both Employee Name and Designation.', 'error');
      return;
    }
    setSubmitting(true);
    try {
      await api.createEmployee({
        name: name.trim(),
        designation: designation.trim(),
        role_type: roleType,
        is_active: true,
      });
      setName('');
      setDesignation('');
      setRoleType('both');
      await onRefresh();
      notify('Employee added to directory.', 'success');
    } catch (err: any) {
      notify(err.message, 'error');
    } finally {
      setSubmitting(false);
    }
  };

  const [sigBust, setSigBust] = useState(0);

  const handleUploadSig = async (emp: EmployeeRecord, file: File | undefined) => {
    if (!file) return;
    try {
      await api.uploadEmployeeSignature(emp.id, file);
      await onRefresh();
      setSigBust(Date.now());
      notify(`Signature uploaded for ${emp.name}.`, 'success');
    } catch (err: any) {
      notify(err.message || 'Signature upload failed.', 'error');
    }
  };

  const handleRemoveSig = async (emp: EmployeeRecord) => {
    try {
      await api.deleteEmployeeSignature(emp.id);
      await onRefresh();
      setSigBust(Date.now());
      notify(`Signature removed for ${emp.name}.`, 'info');
    } catch (err: any) {
      notify(err.message || 'Failed to remove signature.', 'error');
    }
  };

  const handleDelete = async (emp: EmployeeRecord) => {
    if (!window.confirm(`Remove ${emp.name}?`)) return;
    try {
      await api.deleteEmployee(emp.id);
      await onRefresh();
      notify('Employee removed.', 'info');
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  return (
    <div className="stack-sm" style={{ gap: 16 }}>
      <div className="card">
        <div className="card-header">
          <div>
            <h2 className="card-title">Add Authorized Employee / Signatory</h2>
            <span className="card-subtitle">
              Signatures are never automatically reassigned between employees.
            </span>
          </div>
        </div>
        <div className="card-body">
          <form onSubmit={handleAdd} className="grid-3" style={{ alignItems: 'end' }}>
            <div className="field">
              <label>
                Employee Name <span className="req-star">*</span>
              </label>
              <input
                className="input-editable"
                placeholder="e.g. R. KARTHIK"
                value={name}
                onChange={(e) => setName(e.target.value)}
              />
            </div>
            <div className="field">
              <label>
                Designation <span className="req-star">*</span>
              </label>
              <input
                className="input-editable"
                placeholder="e.g. CALIBRATION ENGINEER"
                value={designation}
                onChange={(e) => setDesignation(e.target.value)}
              />
            </div>
            <div className="field">
              <label>Authorized Role</label>
              <div className="row-wrap">
                <select
                  className="select-editable"
                  style={{ flex: 1 }}
                  value={roleType}
                  onChange={(e) => setRoleType(e.target.value as any)}
                >
                  <option value="both">Both (Calibrated By & Signatory)</option>
                  <option value="calibrated_by">Calibrated By Only</option>
                  <option value="signatory">Authorised Signatory Only</option>
                </select>
                <button className="btn btn-primary" type="submit" disabled={submitting}>
                  <Plus size={14} /> Add
                </button>
              </div>
            </div>
          </form>
        </div>
      </div>

      <div className="card">
        <div className="card-header">
          <h2 className="card-title">
            <UserCheck size={16} /> Authorized Directory ({employees.length})
          </h2>
        </div>
        <div className="card-body">
          <table className="data-table">
            <thead>
              <tr>
                <th>Name</th>
                <th>Designation</th>
                <th>Role</th>
                <th>Signature (PNG / JPG / Any Image)</th>
                <th>Action</th>
              </tr>
            </thead>
            <tbody>
              {employees.map((emp) => (
                <tr key={emp.id}>
                  <td style={{ fontWeight: 700 }}>{emp.name}</td>
                  <td>{emp.designation}</td>
                  <td>
                    <span className="badge badge-info">
                      {emp.role_type === 'calibrated_by'
                        ? 'Calibrated By'
                        : emp.role_type === 'signatory'
                        ? 'Authorised Signatory'
                        : 'Both'}
                    </span>
                  </td>
                  <td>
                    <div className="row-wrap">
                      {emp.has_signature && emp.signature_url && (
                        <AuthImage
                          src={`${emp.signature_url}?t=${sigBust}`}
                          alt={`${emp.name} signature`}
                          className="sig-preview"
                        />
                      )}
                      <label className="btn btn-secondary btn-sm file-label">
                        <Upload size={13} /> {emp.has_signature ? 'Replace' : 'Upload'}
                        <input
                          type="file"
                          accept="image/*"
                          onChange={(e) => {
                            handleUploadSig(emp, e.target.files?.[0]);
                            e.target.value = '';
                          }}
                        />
                      </label>
                      {emp.has_signature && (
                        <button
                          className="btn btn-danger btn-sm"
                          onClick={() => handleRemoveSig(emp)}
                          title="Remove signature"
                        >
                          <X size={13} />
                        </button>
                      )}
                    </div>
                  </td>
                  <td>
                    <button
                      className="btn btn-danger btn-sm"
                      onClick={() => handleDelete(emp)}
                    >
                      <Trash2 size={13} /> Delete
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
