import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Calculator,
  CheckCircle2,
  Eye,
  FileSpreadsheet,
  FileText,
  Info,
  Loader2,
  Printer,
  RotateCcw,
  Save,
  ShieldAlert,
  Upload,
  X,
} from 'lucide-react';
import { api } from '../api';
import { AuthImage } from './AuthImage';
import type {
  AppConfig,
  CalculationResult,
  CertificatePayload,
  EmployeeRecord,
  MasterEquipmentRecord,
  TemplateInfo,
} from '../types';

interface CertificateEditorProps {
  certId: number | null;
  status: string;
  config: AppConfig;
  templates: TemplateInfo[];
  activeTemplate: TemplateInfo | null;
  onSelectTemplate: (tid: string) => void;
  masters: MasterEquipmentRecord[];
  employees: EmployeeRecord[];
  payload: CertificatePayload;
  calculation: CalculationResult | null;
  xlsxReady: boolean;
  pdfReady: boolean;
  previewReady: boolean;
  previewBust: number;
  busy: boolean;
  onChange: (next: CertificatePayload) => void;
  onSaveDraft: () => void;
  onCalculate: () => void;
  onReset: () => void;
  onOpenAudit: () => void;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

function estimateAddressLines(name: string, address: string): number {
  const wrap = (text: string, width: number) => {
    let count = 0;
    for (const para of text.split(/\r?\n/)) {
      const p = para.trim();
      if (!p) continue;
      const words = p.split(/\s+/);
      let lineLen = 0;
      let lines = 1;
      for (const w of words) {
        if (lineLen === 0) {
          lineLen = w.length;
        } else if (lineLen + 1 + w.length <= width) {
          lineLen += 1 + w.length;
        } else {
          lines += 1;
          lineLen = w.length;
        }
      }
      count += lines;
    }
    return count;
  };
  return wrap(name || '', 44) + wrap(address || '', 50);
}

function formatDateDots(iso: string): string {
  const m = (iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}.${m[2]}.${m[1]}` : '';
}

function checkMasterValidityWarning(validityIso: string, calIso: string): string | null {
  if (!validityIso) return 'Validity date is blank.';
  const v = new Date(validityIso);
  if (Number.isNaN(v.getTime())) return 'Invalid validity date.';
  if (calIso) {
    const c = new Date(calIso);
    if (!Number.isNaN(c.getTime()) && v < c) {
      return `Does not cover calibration date (${formatDateDots(calIso)}).`;
    }
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  if (v < today) {
    return `Expired on ${formatDateDots(validityIso)}.`;
  }
  return null;
}

export function CertificateEditor({
  certId,
  status,
  config,
  templates,
  activeTemplate,
  onSelectTemplate,
  masters,
  employees,
  payload,
  calculation,
  xlsxReady,
  pdfReady,
  previewReady,
  previewBust,
  busy,
  onChange,
  onSaveDraft,
  onCalculate,
  onReset,
  onOpenAudit,
  notify,
}: CertificateEditorProps) {
  const [previewMode, setPreviewMode] = useState<'image' | 'pdf'>('image');
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [sigBust, setSigBust] = useState(0);
  const [tplCategory, setTplCategory] = useState<string>('All');
  const [tplSearch, setTplSearch] = useState<string>('');

  useEffect(() => {
    let active = true;
    let created: string | null = null;
    setPdfBlobUrl(null);
    if (!certId || !pdfReady || previewMode !== 'pdf') return;
    api
      .fetchBlobUrl(api.pdfDownloadUrl(certId, true))
      .then((url) => {
        if (!active) {
          URL.revokeObjectURL(url);
          return;
        }
        created = url;
        setPdfBlobUrl(url);
      })
      .catch((err: any) => {
        if (active) notify(err.message || 'Failed to load PDF preview.', 'error');
      });
    return () => {
      active = false;
      if (created) URL.revokeObjectURL(created);
    };
  }, [certId, pdfReady, previewMode, previewBust]);

  const categories = useMemo(() => {
    const set = new Set<string>(['All']);
    templates.forEach((t) => set.add(t.category || 'Core'));
    return Array.from(set);
  }, [templates]);

  const filteredTemplates = useMemo(() => {
    const q = tplSearch.trim().toLowerCase();
    return templates.filter((t) => {
      const cat = t.category || 'Core';
      if (tplCategory !== 'All' && cat !== tplCategory) return false;
      if (!q) return true;
      return (
        t.name.toLowerCase().includes(q) ||
        t.short_name.toLowerCase().includes(q) ||
        cat.toLowerCase().includes(q)
      );
    });
  }, [templates, tplCategory, tplSearch]);

  const sampleFmt = (d: number, trim = payload.trim_trailing_zeros) => {
    if (d <= 0) return '0';
    if (!trim) return `0.${'0'.repeat(d)}`;
    return d <= 2 ? `0.${'0'.repeat(d)}` : `0.00${'#'.repeat(d - 2)}`;
  };

  const adjustDecimals = (
    key: 'std_decimals' | 'obs_decimals' | 'err_decimals',
    delta: number
  ) => {
    const next = Math.max(0, Math.min(6, (payload[key] ?? 4) + delta));
    updateField(key, next);
  };

  const handleUploadSig = async (
    role: 'calibrated_by' | 'signatory',
    file: File | undefined
  ) => {
    if (!file) return;
    try {
      const uploaded = await api.uploadCertificateSignature(role, file);
      setSigBust(Date.now());
      if (role === 'calibrated_by') {
        onChange({
          ...payload,
          calibrated_by_signature_file: uploaded.filename,
          calibrated_by_signature_emp_id: null,
        });
      } else {
        onChange({
          ...payload,
          signatory_signature_file: uploaded.filename,
          signatory_signature_emp_id: null,
        });
      }
      notify('Signature uploaded. Click Calculate Results to update preview/PDF.', 'success');
    } catch (err: any) {
      notify(err.message || 'Signature upload failed.', 'error');
    }
  };

  const clearSignature = (role: 'calibrated_by' | 'signatory') => {
    if (role === 'calibrated_by') {
      onChange({
        ...payload,
        calibrated_by_signature_file: null,
        calibrated_by_signature_emp_id: null,
      });
    } else {
      onChange({
        ...payload,
        signatory_signature_file: null,
        signatory_signature_emp_id: null,
      });
    }
  };

  // Resolve displayed signature preview strictly matching current employee name
  const getSignaturePreviewUrl = (role: 'calibrated_by' | 'signatory'): string | null => {
    const direct =
      role === 'calibrated_by'
        ? payload.calibrated_by_signature_file
        : payload.signatory_signature_file;
    if (direct) return api.signatureFileUrl(direct, sigBust);
    const empId =
      role === 'calibrated_by'
        ? payload.calibrated_by_signature_emp_id
        : payload.signatory_signature_emp_id;
    const enteredName = (
      role === 'calibrated_by' ? payload.calibrated_by_name : payload.signatory_name
    )
      .trim()
      .toUpperCase();
    if (empId) {
      const emp = employees.find((e) => e.id === empId);
      if (emp && emp.has_signature && emp.signature_url && emp.name.toUpperCase() === enteredName) {
        return `${emp.signature_url}?t=${sigBust}`;
      }
    }
    return null;
  };

  const isBoreGauge = !activeTemplate || activeTemplate.id === 'bore_gauge';
  const ulrTpl = activeTemplate?.ulr_template || config.ulr_template;
  const prefix = ulrTpl.prefix;
  const suffix = ulrTpl.suffix;
  const fullUlrDisplay = payload.ulr_digits
    ? `${prefix}${payload.ulr_digits}${suffix}`
    : `${prefix}______${suffix}`;
  const ulrValid = /^\d{6}$/.test(payload.ulr_digits);

  const updateExtra = (key: string, val: any) => {
    onChange({
      ...payload,
      extra_values: { ...(payload.extra_values || {}), [key]: val },
    });
  };

  const updateGenericRow = (rowNum: number, colKey: string, val: any) => {
    const next = (payload.generic_rows || []).map((r) =>
      r.row === rowNum ? { ...r, [colKey]: val } : r
    );
    onChange({ ...payload, generic_rows: next });
  };

  const updateZeroVal = (colKey: string, val: any) => {
    onChange({
      ...payload,
      zero_values: { ...(payload.zero_values || {}), [colKey]: val },
    });
  };

  const addrLines = useMemo(
    () => estimateAddressLines(payload.customer_name, payload.customer_address),
    [payload.customer_name, payload.customer_address]
  );

  const updateField = <K extends keyof CertificatePayload>(
    key: K,
    val: CertificatePayload[K]
  ) => {
    onChange({ ...payload, [key]: val });
  };

  const updateMasterField = (
    slot: number,
    field: 'traceability_no' | 'validity_date',
    val: string
  ) => {
    const next = payload.masters.map((m) =>
      m.slot === slot ? { ...m, [field]: val } : m
    );
    updateField('masters', next);
  };

  const updateReading = (
    row: number,
    field: 'standard_indicator' | 'master_equipment',
    rawVal: string
  ) => {
    const parsed = rawVal.trim() === '' ? null : Number(rawVal);
    if (parsed !== null && Number.isNaN(parsed)) return;
    const next = payload.readings.map((r) =>
      r.row === row ? { ...r, [field]: parsed } : r
    );
    updateField('readings', next);
  };

  const handlePrint = async () => {
    if (!certId || !pdfReady) {
      notify('Click "Calculate & Preview" first to generate the A4 PDF.', 'info');
      return;
    }
    try {
      const blobUrl = await api.fetchBlobUrl(api.pdfDownloadUrl(certId, true));
      const win = window.open(blobUrl, '_blank');
      if (win) {
        win.focus();
      } else {
        notify('Popup blocked — please allow popups or click Export PDF.', 'error');
      }
      setTimeout(() => URL.revokeObjectURL(blobUrl), 60000);
    } catch (err: any) {
      notify(err.message || 'Failed to open PDF for printing.', 'error');
    }
  };

  const calibratedByEmployees = employees.filter(
    (e) => e.is_active && (e.role_type === 'calibrated_by' || e.role_type === 'both')
  );
  const signatoryEmployees = employees.filter(
    (e) => e.is_active && (e.role_type === 'signatory' || e.role_type === 'both')
  );

  const calcByRow = useMemo(() => {
    const map: Record<number, CalculationResult['readings'][number]> = {};
    calculation?.readings.forEach((r) => {
      map[r.row] = r;
    });
    return map;
  }, [calculation]);

  const masterBySlot = useMemo(() => {
    const map: Record<number, MasterEquipmentRecord> = {};
    masters.forEach((m) => {
      map[m.slot] = m;
    });
    return map;
  }, [masters]);

  const isCustomCalDesig =
    payload.calibrated_by_designation !== '' &&
    !config.calibrated_by_designations.includes(
      payload.calibrated_by_designation.toUpperCase()
    );
  const isCustomSigDesig =
    payload.signatory_designation !== '' &&
    !config.signatory_designations.includes(
      payload.signatory_designation.toUpperCase()
    );

  return (
    <div>
      {/* Certificate Template Selector Bar (searchable across all 41 templates) */}
      {templates.length > 0 && (
        <div className="template-bar" style={{ flexDirection: 'column', alignItems: 'stretch', gap: 10 }}>
          <div className="row-wrap" style={{ justifyContent: 'space-between' }}>
            <div className="row-wrap" style={{ gap: 6 }}>
              <span style={{ fontSize: 12, fontWeight: 700, color: '#475569', marginRight: 2 }}>
                Category:
              </span>
              {categories.map((cat) => (
                <button
                  key={cat}
                  type="button"
                  className={`template-pill ${tplCategory === cat ? 'active' : ''}`}
                  style={{ padding: '4px 11px', fontSize: 11.5 }}
                  onClick={() => setTplCategory(cat)}
                >
                  {cat}
                </button>
              ))}
            </div>
            <span className="helper">{filteredTemplates.length} / {templates.length} certificates</span>
          </div>

          <div className="row-wrap" style={{ gap: 10 }}>
            <input
              type="text"
              className="input-editable"
              style={{ maxWidth: 260, padding: '7px 10px', fontSize: 13 }}
              placeholder="Search certificate type (e.g. DVC, EXT MIC)..."
              value={tplSearch}
              onChange={(e) => setTplSearch(e.target.value)}
            />
            <select
              className="select-editable"
              style={{ flex: 1, minWidth: 260, fontWeight: 600 }}
              value={activeTemplate?.id || 'bore_gauge'}
              onChange={(e) => onSelectTemplate(e.target.value)}
            >
              {filteredTemplates.map((t) => (
                <option key={t.id} value={t.id}>
                  [{t.category || 'Core'}] {t.name}
                </option>
              ))}
            </select>
          </div>
        </div>
      )}

      {/* Top Action Bar */}
      <div className="action-bar">
        <div className="action-bar-left">
          <strong style={{ fontSize: 14 }}>
            {certId
              ? `${activeTemplate?.short_name || 'Bore Gauge'} #${certId}`
              : `New ${activeTemplate?.short_name || 'Bore Gauge'} Certificate (Unsaved)`}
          </strong>
          <span className={`badge badge-${status}`}>{status}</span>
          <div className="legend">
            <span className="legend-item">
              <span className="legend-swatch editable" /> Editable input
            </span>
            <span className="legend-item">
              <span className="legend-swatch readonly" /> Protected / Excel-calculated
            </span>
          </div>
        </div>

        <div className="action-bar-right">
          <button
            className="btn btn-secondary"
            onClick={onSaveDraft}
            disabled={busy}
          >
            <Save size={15} /> Save Draft
          </button>
          <button
            className="btn btn-primary"
            onClick={onCalculate}
            disabled={busy}
          >
            {busy ? <Loader2 size={15} className="spin" /> : <Calculator size={15} />}
            Calculate Results
          </button>
          <button
            className="btn btn-secondary"
            onClick={onReset}
            disabled={busy}
            title="Clear all editable fields for a new certificate"
          >
            <RotateCcw size={15} /> Reset Form
          </button>
        </div>
      </div>

      {/* Main Split Grid */}
      <div className="editor-layout">
        {/* LEFT COLUMN: Sections 1..7 */}
        <div className="editor-form-col">
          {/* Validation / Formula Warning Banner */}
          {calculation && calculation.warnings.length > 0 && (
            <div className="card" style={{ borderColor: '#f59e0b' }}>
              <div className="card-header" style={{ background: '#fffbeb' }}>
                <h3 className="card-title" style={{ color: '#92400e' }}>
                  <AlertTriangle size={16} /> Validation & Template Notices ({calculation.warnings.length})
                </h3>
                <button className="btn btn-secondary btn-sm" onClick={onOpenAudit}>
                  <ShieldAlert size={13} /> View Formula Audit
                </button>
              </div>
              <div className="card-body stack-sm">
                {calculation.warnings.map((w, i) => (
                  <div
                    key={i}
                    className={`alert ${
                      w.severity === 'error'
                        ? 'alert-error'
                        : w.severity === 'info'
                        ? 'alert-info'
                        : 'alert-warning'
                    }`}
                  >
                    <AlertTriangle size={14} style={{ flexShrink: 0, marginTop: 2 }} />
                    <span>{w.message}</span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Section 1: Certificate Information */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">1</span> Certificate Information
              </h2>
              <span className="card-subtitle">Date format in certificate: DD.MM.YYYY</span>
            </div>
            <div className="card-body grid-2">
              <div className="field col-span-2">
                <label>
                  <span>
                    ULR Number (Last 6 Numerical Digits Only) <span className="req-star">*</span>
                  </span>
                  <span className="opt-tag">Leading zeros preserved</span>
                </label>
                <div className="ulr-group">
                  <span className="ulr-affix">{prefix}</span>
                  <input
                    className="ulr-digits"
                    type="text"
                    inputMode="numeric"
                    maxLength={6}
                    placeholder="e.g. 016031"
                    value={payload.ulr_digits}
                    onChange={(e) => {
                      const digits = e.target.value.replace(/\D/g, '').slice(0, 6);
                      updateField('ulr_digits', digits);
                    }}
                  />
                  <span className="ulr-affix suffix">{suffix}</span>
                </div>
                <div className="row-wrap" style={{ justifyContent: 'space-between' }}>
                  <span className="ulr-preview">Complete ULR: {fullUlrDisplay}</span>
                  {payload.ulr_digits && !ulrValid && (
                    <span className="helper err">Enter exactly 6 digits</span>
                  )}
                  {ulrValid && (
                    <span className="helper" style={{ color: '#065f46', fontWeight: 600 }}>
                      <CheckCircle2 size={12} style={{ verticalAlign: 'middle' }} /> Valid 6-digit ULR
                    </span>
                  )}
                </div>
              </div>

              <div className="field">
                <label>
                  <span>
                    Date of Calibration <span className="req-star">*</span>
                  </span>
                  <span className="opt-tag">{formatDateDots(payload.date_of_calibration)}</span>
                </label>
                <input
                  type="date"
                  className="input-editable"
                  value={payload.date_of_calibration}
                  onChange={(e) => updateField('date_of_calibration', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>
                    Next Calibration Due Date <span className="req-star">*</span>
                  </span>
                  <span className="opt-tag">{formatDateDots(payload.next_calibration_due)}</span>
                </label>
                <input
                  type="date"
                  className="input-editable"
                  value={payload.next_calibration_due}
                  onChange={(e) => updateField('next_calibration_due', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>
                    Issued Date <span className="req-star">*</span>
                  </span>
                  <span className="opt-tag">{formatDateDots(payload.issued_date)}</span>
                </label>
                <input
                  type="date"
                  className="input-editable"
                  value={payload.issued_date}
                  onChange={(e) => updateField('issued_date', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>Uncertainty of Measurement</span>
                  <span className="opt-tag">Excluded in v1</span>
                </label>
                <input
                  className="input-readonly"
                  readOnly
                  value="Left blank in draft output (space preserved)"
                />
              </div>
            </div>
          </section>

          {/* Section 2: Customer Information */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">2</span> Customer Information
              </h2>
              <span className={`badge ${addrLines > 4 ? 'badge-warning' : 'badge-info'}`}>
                {addrLines} / 4 allocated lines
              </span>
            </div>
            <div className="card-body grid-2">
              <div className="field col-span-2">
                <label>
                  Customer Name <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="Enter customer company name"
                  value={payload.customer_name}
                  onChange={(e) => updateField('customer_name', e.target.value)}
                />
              </div>

              <div className="field col-span-2">
                <label>
                  <span>Customer Address</span>
                  <span className="opt-tag">Auto-wrapped into template cells C15:C18</span>
                </label>
                <textarea
                  className="textarea-editable"
                  rows={3}
                  placeholder="Enter customer address (multiple lines supported)"
                  value={payload.customer_address}
                  onChange={(e) => updateField('customer_address', e.target.value)}
                />
                {addrLines > 4 ? (
                  <div className="alert alert-warning">
                    <AlertTriangle size={14} style={{ flexShrink: 0, marginTop: 2 }} />
                    <span>
                      Customer Name &amp; Address uses ~{addrLines} lines, exceeding the 4 fixed rows
                      (C15:C18). Overflow will be consolidated onto row 18 without inserting Excel
                      rows. Please review the PDF preview carefully.
                    </span>
                  </div>
                ) : (
                  <span className="helper">
                    Fits cleanly inside the reserved customer block without overlapping instrument details.
                  </span>
                )}
              </div>

              <div className="field">
                <label>
                  <span>Customer Reference No. (DC Number)</span>
                  <span className="opt-tag">Optional → "-"</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder='Leave blank for "-"'
                  value={payload.dc_number}
                  onChange={(e) => updateField('dc_number', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>DC Date</span>
                  <span className="opt-tag">Optional → "-"</span>
                </label>
                <input
                  type="date"
                  className="input-editable"
                  value={payload.dc_date}
                  onChange={(e) => updateField('dc_date', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>
                    Date of Receipt <span className="req-star">*</span>
                  </span>
                  <span className="opt-tag">{formatDateDots(payload.date_of_receipt)}</span>
                </label>
                <input
                  type="date"
                  className="input-editable"
                  value={payload.date_of_receipt}
                  onChange={(e) => updateField('date_of_receipt', e.target.value)}
                />
              </div>
            </div>
          </section>

          {/* Section 3: Instrument Information */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">3</span> Instrument Information
              </h2>
              <span className="card-subtitle">Blank optional fields automatically export as "-"</span>
            </div>
            <div className="card-body grid-2">
              <div className="field">
                <label>Description of Instrument</label>
                <input
                  type="text"
                  className="input-editable"
                  value={payload.instrument_description}
                  onChange={(e) => updateField('instrument_description', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  Range <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="e.g. 10 - 18.5 mm"
                  value={payload.instrument_range}
                  onChange={(e) => updateField('instrument_range', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>Serial Number (SL NO.)</span>
                  <span className="opt-tag">Optional → "-"</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder='Leave blank for "-"'
                  value={payload.serial_number}
                  onChange={(e) => updateField('serial_number', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>Make</span>
                  <span className="opt-tag">Optional → "-"</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder='Leave blank for "-"'
                  value={payload.make}
                  onChange={(e) => updateField('make', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  <span>Identification Number</span>
                  <span className="opt-tag">Optional → "-"</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder='Leave blank for "-"'
                  value={payload.identification_no}
                  onChange={(e) => updateField('identification_no', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  SRF / Certificate Number <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="e.g. SER/26-27/1200 /1"
                  value={payload.srf_certificate_no}
                  onChange={(e) => updateField('srf_certificate_no', e.target.value)}
                />
              </div>

              <div className="field col-span-2">
                <label>
                  Condition of Item at Time of Receipt <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="e.g. GOOD"
                  value={payload.condition_of_item}
                  onChange={(e) => updateField('condition_of_item', e.target.value)}
                />
              </div>

              {/* Template-specific instrument fields (Resolution, Type, Least Count, Size Line 2, Location) */}
              {!isBoreGauge &&
                activeTemplate?.instrument_fields
                  .filter(
                    (f) =>
                      !['instrument_range', 'serial_number', 'make', 'identification_no'].includes(
                        f.key
                      )
                  )
                  .map((f) => (
                    <div className="field" key={f.key}>
                      <label>
                        <span>{f.label}</span>
                        {f.optional && <span className="opt-tag">Optional &rarr; &quot;-&quot;</span>}
                      </label>
                      <input
                        type={f.kind === 'number' ? 'number' : 'text'}
                        step="any"
                        className="input-editable"
                        placeholder={f.placeholder}
                        value={payload.extra_values?.[f.key] ?? ''}
                        onChange={(e) => updateExtra(f.key, e.target.value)}
                      />
                    </div>
                  ))}

              <div className="field col-span-2">
                <label>
                  <span>Location (Calibration at)</span>
                  <span className="opt-tag">Optional — keeps template default if blank</span>
                </label>
                <input
                  type="text"
                  list="location-presets"
                  className="input-editable"
                  placeholder="e.g. AII- Dimension lab / AT ONSITE / STANDARD ROOM"
                  value={payload.location ?? payload.extra_values?.location ?? ''}
                  onChange={(e) => {
                    onChange({
                      ...payload,
                      location: e.target.value,
                      extra_values: { ...(payload.extra_values || {}), location: e.target.value },
                    });
                  }}
                />
                <datalist id="location-presets">
                  <option value="AII- Dimension lab" />
                  <option value="AT ONSITE" />
                  <option value="STANDARD ROOM" />
                  <option value="CUSTOMER PREMISES" />
                </datalist>
              </div>
            </div>
          </section>

          {/* Section 4: Master Equipment Details */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">4</span> Master Equipment Details
              </h2>
              <span className="card-subtitle">Traceability & Validity editable; Instrument/Make/ID locked</span>
            </div>
            <div className="card-body" style={{ overflowX: 'auto' }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>Instruments Used</th>
                    <th>Make</th>
                    <th>ID No</th>
                    <th style={{ minWidth: 220 }}>Master Traceability No</th>
                    <th style={{ minWidth: 160 }}>Validity Date</th>
                  </tr>
                </thead>
                <tbody>
                  {payload.masters.map((m) => {
                    const ref = isBoreGauge
                      ? masterBySlot[m.slot]
                      : activeTemplate?.masters.find((tm) => tm.slot === m.slot);
                    const warn = checkMasterValidityWarning(
                      m.validity_date,
                      payload.date_of_calibration
                    );
                    return (
                      <tr key={m.slot}>
                        <td>
                          <input
                            className="input-readonly"
                            readOnly
                            value={ref?.instruments_used || m.instruments_used || ''}
                          />
                        </td>
                        <td>
                          <input
                            className="input-readonly"
                            readOnly
                            value={ref?.make || m.make || ''}
                          />
                        </td>
                        <td>
                          <input
                            className="input-readonly mono"
                            readOnly
                            value={ref?.id_no || m.id_no || ''}
                          />
                        </td>
                        <td>
                          <textarea
                            className="textarea-editable mono"
                            rows={2}
                            style={{ minHeight: 54, fontSize: 12 }}
                            value={m.traceability_no}
                            onChange={(e) =>
                              updateMasterField(m.slot, 'traceability_no', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="date"
                            className="input-editable"
                            value={m.validity_date}
                            onChange={(e) =>
                              updateMasterField(m.slot, 'validity_date', e.target.value)
                            }
                          />
                          {warn && (
                            <div className="helper warn" style={{ marginTop: 4 }}>
                              <AlertTriangle size={11} style={{ verticalAlign: 'middle' }} /> {warn}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>

          {/* Section 5: Mechanical Calibration Readings */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">5</span>{' '}
                {isBoreGauge
                  ? 'Mechanical Calibration Readings (Unit: mm)'
                  : activeTemplate?.table?.title || 'Calibration Readings'}
              </h2>
              {isBoreGauge && (
                <button className="btn btn-secondary btn-sm" onClick={onOpenAudit}>
                  <ShieldAlert size={13} /> Formula Audit
                </button>
              )}
            </div>
            <div className="card-body">
              {!isBoreGauge && activeTemplate?.table ? (
                <div>
                  <div className="alert alert-info" style={{ marginBottom: 12 }}>
                    <Info size={15} style={{ flexShrink: 0, marginTop: 2 }} />
                    <span>
                      {activeTemplate.table.unit_label}
                      {activeTemplate.table.extra_note ? ` — ${activeTemplate.table.extra_note}` : ''}
                    </span>
                  </div>

                  {/* Decimal precision controls for numeric templates */}
                  {activeTemplate.supports_decimals && (
                    <div className="decimal-toolbar">
                      {activeTemplate.table.columns.some((c) => c.role === 'std') && (
                        <div className="decimal-control">
                          <span>Ref. Value:</span>
                          <div className="stepper">
                            <button
                              type="button"
                              onClick={() => adjustDecimals('std_decimals', -1)}
                              disabled={payload.std_decimals <= 0}
                            >
                              &minus;
                            </button>
                            <span>{sampleFmt(payload.std_decimals)}</span>
                            <button
                              type="button"
                              onClick={() => adjustDecimals('std_decimals', 1)}
                              disabled={payload.std_decimals >= 6}
                            >
                              +
                            </button>
                          </div>
                        </div>
                      )}
                      {activeTemplate.table.columns.some((c) => c.role === 'obs') && (
                        <div className="decimal-control">
                          <span>Observed:</span>
                          <div className="stepper">
                            <button
                              type="button"
                              onClick={() => adjustDecimals('obs_decimals', -1)}
                              disabled={payload.obs_decimals <= 0}
                            >
                              &minus;
                            </button>
                            <span>{sampleFmt(payload.obs_decimals)}</span>
                            <button
                              type="button"
                              onClick={() => adjustDecimals('obs_decimals', 1)}
                              disabled={payload.obs_decimals >= 6}
                            >
                              +
                            </button>
                          </div>
                        </div>
                      )}
                      {activeTemplate.table.columns.some((c) => c.role === 'err') && (
                        <div className="decimal-control">
                          <span>Error:</span>
                          <div className="stepper">
                            <button
                              type="button"
                              onClick={() => adjustDecimals('err_decimals', -1)}
                              disabled={payload.err_decimals <= 0}
                            >
                              &minus;
                            </button>
                            <span>{sampleFmt(payload.err_decimals)}</span>
                            <button
                              type="button"
                              onClick={() => adjustDecimals('err_decimals', 1)}
                              disabled={payload.err_decimals >= 6}
                            >
                              +
                            </button>
                          </div>
                        </div>
                      )}
                      <label
                        className="decimal-control"
                        style={{ cursor: 'pointer', marginLeft: 'auto' }}
                      >
                        <input
                          type="checkbox"
                          checked={payload.trim_trailing_zeros}
                          onChange={(e) => updateField('trim_trailing_zeros', e.target.checked)}
                        />
                        Trim trailing zeros
                      </label>
                    </div>
                  )}

                  <div style={{ overflowX: 'auto' }}>
                    <table className="data-table readings-table">
                      <thead>
                        <tr>
                          <th className="center">Row / Parameter</th>
                          {activeTemplate.table.columns.map((c) => (
                            <th className="center" key={c.key}>
                              {c.label}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {activeTemplate.table.zero_row !== null && (
                          <tr>
                            <td className="center mono" style={{ color: '#64748b' }}>
                              Row {activeTemplate.table.zero_row} (Zero Set)
                            </td>
                            {activeTemplate.table.columns.map((c) => (
                              <td key={c.key}>
                                {c.kind === 'formula' ? (
                                  <input
                                    className="input-readonly input-calculated"
                                    readOnly
                                    value="0SET"
                                  />
                                ) : (
                                  <input
                                    type={c.kind === 'number' ? 'number' : 'text'}
                                    step="any"
                                    className="input-editable"
                                    value={payload.zero_values?.[c.key] ?? ''}
                                    onChange={(e) => updateZeroVal(c.key, e.target.value)}
                                  />
                                )}
                              </td>
                            ))}
                          </tr>
                        )}

                        {activeTemplate.table.rows.map((rn, idx) => {
                          const rowObj = (payload.generic_rows || []).find((r) => r.row === rn) || {
                            row: rn,
                          };
                          const resObj = (calculation?.generic_results || []).find(
                            (r) => r.row === rn
                          );
                          const lbl =
                            activeTemplate.table!.row_labels[String(rn)] ||
                            `#${idx + 1} (Row ${rn})`;
                          return (
                            <tr key={rn}>
                              <td
                                className="center"
                                style={{ fontWeight: 600, color: '#334155', whiteSpace: 'nowrap' }}
                              >
                                {lbl}
                              </td>
                              {activeTemplate.table!.columns.map((c) => (
                                <td key={c.key}>
                                  {c.kind === 'formula' ? (
                                    <input
                                      className={`input-readonly ${
                                        resObj?.[c.key] ? 'input-calculated' : ''
                                      }`}
                                      readOnly
                                      value={resObj?.[c.key] ?? ''}
                                      placeholder="Click Calculate"
                                    />
                                  ) : (
                                    <input
                                      type={c.kind === 'number' ? 'number' : 'text'}
                                      step="any"
                                      className="input-editable"
                                      placeholder={c.placeholder}
                                      value={rowObj[c.key] ?? ''}
                                      onChange={(e) => updateGenericRow(rn, c.key, e.target.value)}
                                    />
                                  )}
                                </td>
                              ))}
                            </tr>
                          );
                        })}

                        {activeTemplate.table.summary_cells.map((sc) => (
                          <tr className="summary-row" key={sc.cell}>
                            <td
                              colSpan={activeTemplate.table!.columns.length}
                              style={{ textAlign: 'right', paddingRight: 16 }}
                            >
                              {sc.label} ({sc.cell})
                            </td>
                            <td>
                              <input
                                className="input-readonly input-calculated"
                                readOnly
                                value={calculation?.summary_results?.[sc.cell] ?? ''}
                                placeholder="Auto"
                              />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  {/* Extra template-specific measurement fields (e.g. Ext Mic Flatness/Parallelism/SS) */}
                  {activeTemplate.extra_fields.length > 0 && (
                    <div className="grid-2" style={{ marginTop: 16 }}>
                      {activeTemplate.extra_fields.map((f) => (
                        <div className="field" key={f.key}>
                          <label>
                            <span>{f.label}</span>
                            {f.optional && (
                              <span className="opt-tag">Optional &rarr; &quot;-&quot;</span>
                            )}
                          </label>
                          <input
                            type={f.kind === 'number' ? 'number' : 'text'}
                            step="any"
                            className="input-editable"
                            placeholder={f.placeholder}
                            value={payload.extra_values?.[f.key] ?? ''}
                            onChange={(e) => updateExtra(f.key, e.target.value)}
                          />
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              ) : (
                <>
              <div className="alert alert-info" style={{ marginBottom: 12 }}>
                <Info size={15} style={{ flexShrink: 0, marginTop: 2 }} />
                <span>
                  Calculations are executed <strong>exclusively by Microsoft Excel formulas</strong>{' '}
                  in a separate working copy using <code>=H-E</code> (Observed Value &minus; Standard
                  Indicator Value) for all 10 reading rows (including <strong>M41</strong> and{' '}
                  <strong>M57</strong> on working copies; master template remains untouched).
                </span>
              </div>

              <div className="grid-2" style={{ marginBottom: 12 }}>
                <div className="field">
                  <label>Instrument Range (Synced with Section 3)</label>
                  <input
                    className="input-editable"
                    placeholder="e.g. 10 - 18.5 mm"
                    value={payload.instrument_range}
                    onChange={(e) => updateField('instrument_range', e.target.value)}
                  />
                </div>
                <div className="field">
                  <label>Zero-Setting Representation (Row 37)</label>
                  <input className="input-readonly mono" readOnly value="0SET (Template preserved)" />
                </div>
              </div>

              {/* Flexible Decimal Precision Controls (Increase / Decrease Zeros) */}
              <div className="decimal-toolbar">
                <div className="decimal-control">
                  <span>Standard (E):</span>
                  <div className="stepper">
                    <button
                      type="button"
                      onClick={() => adjustDecimals('std_decimals', -1)}
                      disabled={payload.std_decimals <= 0}
                      title="Decrease decimal zeros"
                    >
                      &minus;
                    </button>
                    <span>{sampleFmt(payload.std_decimals)}</span>
                    <button
                      type="button"
                      onClick={() => adjustDecimals('std_decimals', 1)}
                      disabled={payload.std_decimals >= 6}
                      title="Increase decimal zeros"
                    >
                      +
                    </button>
                  </div>
                </div>

                <div className="decimal-control">
                  <span>Observed (H):</span>
                  <div className="stepper">
                    <button
                      type="button"
                      onClick={() => adjustDecimals('obs_decimals', -1)}
                      disabled={payload.obs_decimals <= 0}
                      title="Decrease decimal zeros"
                    >
                      &minus;
                    </button>
                    <span>{sampleFmt(payload.obs_decimals)}</span>
                    <button
                      type="button"
                      onClick={() => adjustDecimals('obs_decimals', 1)}
                      disabled={payload.obs_decimals >= 6}
                      title="Increase decimal zeros"
                    >
                      +
                    </button>
                  </div>
                </div>

                <div className="decimal-control">
                  <span>Error (M):</span>
                  <div className="stepper">
                    <button
                      type="button"
                      onClick={() => adjustDecimals('err_decimals', -1)}
                      disabled={payload.err_decimals <= 0}
                      title="Decrease decimal zeros"
                    >
                      &minus;
                    </button>
                    <span>{sampleFmt(payload.err_decimals)}</span>
                    <button
                      type="button"
                      onClick={() => adjustDecimals('err_decimals', 1)}
                      disabled={payload.err_decimals >= 6}
                      title="Increase decimal zeros"
                    >
                      +
                    </button>
                  </div>
                </div>

                <label className="decimal-control" style={{ cursor: 'pointer', marginLeft: 'auto' }}>
                  <input
                    type="checkbox"
                    checked={payload.trim_trailing_zeros}
                    onChange={(e) => updateField('trim_trailing_zeros', e.target.checked)}
                  />
                  Trim trailing zeros (e.g. 0.100 &rarr; 0.10)
                </label>
              </div>

              <div style={{ overflowX: 'auto' }}>
                <table className="data-table readings-table">
                  <thead>
                    <tr>
                      <th className="center">Excel Row</th>
                      <th className="center">Standard Indicator Value (mm)</th>
                      <th className="center">Master Equipment Value (mm)</th>
                      <th className="center">Bore Gauge Error (mm) — Excel Formula</th>
                    </tr>
                  </thead>
                  <tbody>
                    {/* Zero setting row */}
                    <tr>
                      <td className="center mono" style={{ color: '#64748b' }}>
                        37 (Zero)
                      </td>
                      <td>
                        <input
                          type="number"
                          step="any"
                          className="input-editable"
                          value={payload.zero_standard ?? 0}
                          onChange={(e) => {
                            const v = e.target.value === '' ? null : Number(e.target.value);
                            if (v !== null && Number.isNaN(v)) return;
                            updateField('zero_standard', v);
                          }}
                        />
                      </td>
                      <td>
                        <input
                          className="input-readonly"
                          readOnly
                          style={{ textAlign: 'center' }}
                          value={
                            calculation?.zero_master !== undefined &&
                            calculation?.zero_master !== null
                              ? calculation.zero_master.toFixed(4)
                              : '(=E37)'
                          }
                        />
                      </td>
                      <td>
                        <input
                          className="input-readonly input-calculated"
                          readOnly
                          value={calculation?.zero_error || '0SET'}
                        />
                      </td>
                    </tr>

                    {/* 10 editable rows */}
                    {payload.readings.map((r, idx) => {
                      const res = calcByRow[r.row];
                      return (
                        <tr key={r.row}>
                          <td className="center mono" style={{ color: '#64748b' }}>
                            #{idx + 1} (Row {r.row})
                          </td>
                          <td>
                            <input
                              type="number"
                              step="any"
                              className="input-editable"
                              placeholder="e.g. 0.1"
                              value={r.standard_indicator ?? ''}
                              onChange={(e) =>
                                updateReading(r.row, 'standard_indicator', e.target.value)
                              }
                            />
                          </td>
                          <td>
                            <input
                              type="number"
                              step="any"
                              className="input-editable"
                              placeholder="e.g. 0.1002"
                              value={r.master_equipment ?? ''}
                              onChange={(e) =>
                                updateReading(r.row, 'master_equipment', e.target.value)
                              }
                            />
                          </td>
                          <td>
                            <input
                              className={`input-readonly ${
                                res?.bore_gauge_error ? 'input-calculated' : ''
                              }`}
                              readOnly
                              style={{ textAlign: 'center' }}
                              value={res?.bore_gauge_error ?? ''}
                              title={`Calculated by Excel formula =H${r.row}-E${r.row} (Observed - Standard) in cell M${r.row}`}
                            />
                          </td>
                        </tr>
                      );
                    })}

                    {/* Summary calculated rows */}
                    <tr className="summary-row">
                      <td colSpan={3} style={{ textAlign: 'right', paddingRight: 16 }}>
                        Adjacent Error (Excel cell M62 — <code>=FRONT!M39</code>)
                      </td>
                      <td>
                        <input
                          className="input-readonly input-calculated"
                          readOnly
                          value={calculation?.adjacent_error ?? ''}
                          placeholder="Click Calculate"
                        />
                      </td>
                    </tr>
                    <tr className="summary-row">
                      <td colSpan={3} style={{ textAlign: 'right', paddingRight: 16 }}>
                        Wide Range Accuracy (Excel cell M63 — <code>=FRONT!M57</code>)
                      </td>
                      <td>
                        <input
                          className="input-readonly input-calculated"
                          readOnly
                          value={calculation?.wide_range_accuracy ?? ''}
                          placeholder="Click Calculate"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
                </>
              )}
            </div>
          </section>

          {/* Section 6: Calibrated By */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">6</span> Calibrated By (Left Side)
              </h2>
              <span className="card-subtitle">Positioned clear of QR code</span>
            </div>
            <div className="card-body grid-2">
              <div className="field col-span-2">
                <label>Select Existing Authorized Employee (Optional)</label>
                <select
                  className="select-editable"
                  value=""
                  onChange={(e) => {
                    const emp = employees.find((x) => String(x.id) === e.target.value);
                    if (emp) {
                      onChange({
                        ...payload,
                        calibrated_by_name: emp.name,
                        calibrated_by_designation: emp.designation,
                        calibrated_by_signature_emp_id: emp.has_signature ? emp.id : null,
                        calibrated_by_signature_file: null,
                      });
                    }
                  }}
                >
                  <option value="">— Choose from directory or type manually below —</option>
                  {calibratedByEmployees.map((emp) => (
                    <option key={emp.id} value={emp.id}>
                      {emp.name} ({emp.designation})
                    </option>
                  ))}
                </select>
              </div>

              <div className="field">
                <label>
                  Employee Name <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="Enter employee name"
                  value={payload.calibrated_by_name}
                  onChange={(e) => updateField('calibrated_by_name', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  Employee Designation <span className="req-star">*</span>
                </label>
                <select
                  className="select-editable"
                  value={
                    isCustomCalDesig
                      ? 'OTHER'
                      : payload.calibrated_by_designation.toUpperCase()
                  }
                  onChange={(e) => {
                    const v = e.target.value;
                    updateField('calibrated_by_designation', v === 'OTHER' ? '' : v);
                  }}
                >
                  <option value="">— Select designation —</option>
                  {config.calibrated_by_designations.map((d) => (
                    <option key={d} value={d}>
                      {d === 'OTHER' ? 'Other Designation' : d}
                    </option>
                  ))}
                </select>
                {(isCustomCalDesig || payload.calibrated_by_designation === '') && (
                  <input
                    type="text"
                    className="input-editable"
                    style={{ marginTop: 6 }}
                    placeholder="Or type custom designation"
                    value={payload.calibrated_by_designation}
                    onChange={(e) => updateField('calibrated_by_designation', e.target.value)}
                  />
                )}
              </div>

              <div className="field col-span-2">
                <label>
                  <span>Signature Image (Optional — PNG, JPG, JPEG, WEBP, BMP, GIF)</span>
                  <span className="opt-tag">Placed cleanly above name, clear of QR code</span>
                </label>
                <div className="sig-box">
                  {getSignaturePreviewUrl('calibrated_by') ? (
                    <AuthImage
                      src={getSignaturePreviewUrl('calibrated_by')!}
                      alt="Calibrated By Signature"
                      className="sig-preview"
                    />
                  ) : (
                    <span className="sig-placeholder">No signature attached</span>
                  )}
                  <label className="btn btn-secondary btn-sm file-label" style={{ marginLeft: 'auto' }}>
                    <Upload size={13} />{' '}
                    {getSignaturePreviewUrl('calibrated_by') ? 'Replace Signature' : 'Upload Signature'}
                    <input
                      type="file"
                      accept="image/*"
                      onChange={(e) => {
                        handleUploadSig('calibrated_by', e.target.files?.[0]);
                        e.target.value = '';
                      }}
                    />
                  </label>
                  {getSignaturePreviewUrl('calibrated_by') && (
                    <button
                      type="button"
                      className="btn btn-danger btn-sm"
                      onClick={() => clearSignature('calibrated_by')}
                    >
                      <X size={13} /> Remove
                    </button>
                  )}
                </div>
              </div>
            </div>
          </section>

          {/* Section 7: Authorised Signatory */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">7</span> Authorised Signatory (Right Side)
              </h2>
              <span className="card-subtitle">Right-hand aligned above footer</span>
            </div>
            <div className="card-body grid-2">
              <div className="field col-span-2">
                <label>Select Existing Authorized Signatory (Optional)</label>
                <select
                  className="select-editable"
                  value=""
                  onChange={(e) => {
                    const emp = employees.find((x) => String(x.id) === e.target.value);
                    if (emp) {
                      onChange({
                        ...payload,
                        signatory_name: emp.name,
                        signatory_designation: emp.designation,
                        signatory_signature_emp_id: emp.has_signature ? emp.id : null,
                        signatory_signature_file: null,
                      });
                    }
                  }}
                >
                  <option value="">— Choose from directory or type manually below —</option>
                  {signatoryEmployees.map((emp) => (
                    <option key={emp.id} value={emp.id}>
                      {emp.name} ({emp.designation})
                    </option>
                  ))}
                </select>
              </div>

              <div className="field">
                <label>
                  Authorised Signatory Name <span className="req-star">*</span>
                </label>
                <input
                  type="text"
                  className="input-editable"
                  placeholder="Enter signatory name"
                  value={payload.signatory_name}
                  onChange={(e) => updateField('signatory_name', e.target.value)}
                />
              </div>

              <div className="field">
                <label>
                  Designation <span className="req-star">*</span>
                </label>
                <select
                  className="select-editable"
                  value={
                    isCustomSigDesig ? 'OTHER' : payload.signatory_designation.toUpperCase()
                  }
                  onChange={(e) => {
                    const v = e.target.value;
                    updateField('signatory_designation', v === 'OTHER' ? '' : v);
                  }}
                >
                  <option value="">— Select designation —</option>
                  {config.signatory_designations.map((d) => (
                    <option key={d} value={d}>
                      {d === 'OTHER' ? 'Other Designation' : d}
                    </option>
                  ))}
                </select>
                {(isCustomSigDesig || payload.signatory_designation === '') && (
                  <input
                    type="text"
                    className="input-editable"
                    style={{ marginTop: 6 }}
                    placeholder="Or type custom designation"
                    value={payload.signatory_designation}
                    onChange={(e) => updateField('signatory_designation', e.target.value)}
                  />
                )}
              </div>

              <div className="field col-span-2">
                <label>
                  <span>Signature Image (Optional — PNG, JPG, JPEG, WEBP, BMP, GIF)</span>
                  <span className="opt-tag">Centered cleanly above signatory name</span>
                </label>
                <div className="sig-box">
                  {getSignaturePreviewUrl('signatory') ? (
                    <AuthImage
                      src={getSignaturePreviewUrl('signatory')!}
                      alt="Authorised Signatory Signature"
                      className="sig-preview"
                    />
                  ) : (
                    <span className="sig-placeholder">No signature attached</span>
                  )}
                  <label className="btn btn-secondary btn-sm file-label" style={{ marginLeft: 'auto' }}>
                    <Upload size={13} />{' '}
                    {getSignaturePreviewUrl('signatory') ? 'Replace Signature' : 'Upload Signature'}
                    <input
                      type="file"
                      accept="image/*"
                      onChange={(e) => {
                        handleUploadSig('signatory', e.target.files?.[0]);
                        e.target.value = '';
                      }}
                    />
                  </label>
                  {getSignaturePreviewUrl('signatory') && (
                    <button
                      type="button"
                      className="btn btn-danger btn-sm"
                      onClick={() => clearSignature('signatory')}
                    >
                      <X size={13} /> Remove
                    </button>
                  )}
                </div>
              </div>
            </div>
          </section>
        </div>

        {/* RIGHT COLUMN: Sections 8 & 9 (Preview + Export) */}
        <div className="editor-preview-col">
          {/* Section 9: Export Options */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">9</span> Export Options
              </h2>
              {calculation?.engine_used && (
                <span className="badge badge-calculated">{calculation.engine_used}</span>
              )}
            </div>
            <div className="card-body stack-sm">
              <div className="row-wrap">
                <button
                  className="btn btn-primary"
                  style={{ flex: 1 }}
                  onClick={onCalculate}
                  disabled={busy}
                >
                  {busy ? <Loader2 size={15} className="spin" /> : <Eye size={15} />}
                  Calculate &amp; Preview
                </button>
              </div>
              <div className="grid-2">
                {certId && xlsxReady ? (
                  <button
                    type="button"
                    className="btn btn-accent"
                    onClick={() =>
                      api
                        .downloadFile(
                          api.excelDownloadUrl(certId),
                          `Certificate_${payload.ulr_digits || certId}.xlsx`
                        )
                        .catch((err: any) => notify(err.message || 'Excel export failed.', 'error'))
                    }
                  >
                    <FileSpreadsheet size={15} /> Export Excel
                  </button>
                ) : (
                  <button
                    className="btn btn-accent"
                    disabled
                    title="Calculate results first"
                  >
                    <FileSpreadsheet size={15} /> Export Excel
                  </button>
                )}

                {certId && pdfReady ? (
                  <button
                    type="button"
                    className="btn btn-accent"
                    onClick={() =>
                      api
                        .downloadFile(
                          api.pdfDownloadUrl(certId),
                          `Certificate_${payload.ulr_digits || certId}.pdf`
                        )
                        .catch((err: any) => notify(err.message || 'PDF export failed.', 'error'))
                    }
                  >
                    <FileText size={15} /> Export PDF
                  </button>
                ) : (
                  <button
                    className="btn btn-accent"
                    disabled
                    title="Calculate results first"
                  >
                    <FileText size={15} /> Export PDF
                  </button>
                )}
              </div>
              <div className="grid-2">
                <button
                  className="btn btn-secondary"
                  onClick={handlePrint}
                  disabled={!certId || !pdfReady}
                >
                  <Printer size={15} /> Print Certificate
                </button>
                <button className="btn btn-secondary" onClick={onSaveDraft} disabled={busy}>
                  <Save size={15} /> Save Draft
                </button>
              </div>
            </div>
          </section>

          {/* Section 8: Certificate Preview */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">
                <span className="section-num">8</span> Certificate Preview (A4)
              </h2>
              {certId && pdfReady && (
                <div className="row-wrap">
                  <button
                    className={`btn btn-sm ${
                      previewMode === 'image' ? 'btn-primary' : 'btn-secondary'
                    }`}
                    onClick={() => setPreviewMode('image')}
                  >
                    Image
                  </button>
                  <button
                    className={`btn btn-sm ${
                      previewMode === 'pdf' ? 'btn-primary' : 'btn-secondary'
                    }`}
                    onClick={() => setPreviewMode('pdf')}
                  >
                    PDF
                  </button>
                </div>
              )}
            </div>
            <div className="card-body">
              <div className="preview-frame-box">
                {certId && previewReady && previewMode === 'image' ? (
                  <AuthImage
                    className="preview-img"
                    src={api.previewImageUrl(certId, previewBust)}
                    alt="Excel-generated Bore Gauge Certificate Preview"
                  />
                ) : certId && pdfReady && previewMode === 'pdf' && pdfBlobUrl ? (
                  <iframe
                    className="preview-pdf"
                    src={pdfBlobUrl}
                    title="Bore Gauge Certificate PDF Preview"
                  />
                ) : (
                  <div className="preview-empty">
                    <FileSpreadsheet size={42} style={{ opacity: 0.4, marginBottom: 10 }} />
                    <div style={{ fontWeight: 700, marginBottom: 6 }}>No Preview Generated Yet</div>
                    <div style={{ fontSize: 12.5 }}>
                      Fill in certificate details and readings, then click{' '}
                      <strong>Calculate &amp; Preview</strong>.
                      <br />
                      The preview renders directly from the real Microsoft Excel PDF export.
                    </div>
                  </div>
                )}
              </div>
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
