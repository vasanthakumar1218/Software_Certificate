import type {
  AppConfig,
  CertificatePayload,
  CertificateRecord,
  CertificateSummary,
  EmployeeRecord,
  MasterEquipmentRecord,
  TemplateAudit,
  TemplateInfo,
} from './types';

const API_BASE = (import.meta.env.VITE_API_BASE_URL || '/api').replace(/\/+$/, '');

export { API_BASE };

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, {
    headers: {
      'Content-Type': 'application/json',
      ...(init?.headers || {}),
    },
    ...init,
  });
  const rawText = await res.text();
  if (!res.ok) {
    let msg = `HTTP ${res.status}`;
    if (rawText) {
      try {
        const data = JSON.parse(rawText);
        msg = data.detail || JSON.stringify(data);
      } catch {
        msg = rawText.length > 200 ? `${rawText.slice(0, 200)}...` : rawText;
      }
    } else if (res.status === 500 || res.status === 502 || res.status === 504) {
      msg = `Backend server is not reachable (HTTP ${res.status}). Start start_backend.bat and refresh.`;
    }
    throw new Error(msg);
  }
  if (!rawText) {
    throw new Error(`Empty response from backend server (${API_BASE}). Make sure the Windows FastAPI backend is running.`);
  }
  const contentType = res.headers.get('content-type') || '';
  if (!contentType.includes('application/json') && rawText.trimStart().startsWith('<')) {
    throw new Error(
      `Received HTML instead of JSON from ${API_BASE}. Set VITE_API_BASE_URL in Vercel Environment Variables to your Windows backend URL (ending in /api) and redeploy.`
    );
  }
  return JSON.parse(rawText) as T;
}

export const api = {
  getConfig: () => request<AppConfig>('/config'),
  getTemplateAudit: () => request<TemplateAudit>('/template/audit'),
  listTemplates: () => request<TemplateInfo[]>('/templates'),

  // Master Equipment
  listMasters: () => request<MasterEquipmentRecord[]>('/masters'),
  updateMaster: (slot: number, traceability_no: string, validity_date: string) =>
    request<MasterEquipmentRecord>(`/masters/${slot}`, {
      method: 'PUT',
      body: JSON.stringify({ traceability_no, validity_date }),
    }),

  // Employees & Signatories
  listEmployees: (activeOnly = false) =>
    request<EmployeeRecord[]>(`/employees?active_only=${activeOnly}`),
  createEmployee: (data: {
    name: string;
    designation: string;
    role_type: 'calibrated_by' | 'signatory' | 'both';
    is_active: boolean;
  }) =>
    request<EmployeeRecord>('/employees', {
      method: 'POST',
      body: JSON.stringify(data),
    }),
  updateEmployee: (
    id: number,
    data: {
      name: string;
      designation: string;
      role_type: 'calibrated_by' | 'signatory' | 'both';
      is_active: boolean;
    }
  ) =>
    request<EmployeeRecord>(`/employees/${id}`, {
      method: 'PUT',
      body: JSON.stringify(data),
    }),
  deleteEmployee: (id: number) =>
    request<{ deleted: boolean }>(`/employees/${id}`, { method: 'DELETE' }),
  uploadEmployeeSignature: async (id: number, file: File): Promise<EmployeeRecord> => {
    const fd = new FormData();
    fd.append('file', file);
    const res = await fetch(`${API_BASE}/employees/${id}/signature`, {
      method: 'POST',
      body: fd,
    });
    const raw = await res.text();
    if (!res.ok) {
      let msg = `HTTP ${res.status}`;
      try { msg = JSON.parse(raw).detail || raw; } catch { msg = raw || msg; }
      throw new Error(msg);
    }
    return JSON.parse(raw) as EmployeeRecord;
  },
  deleteEmployeeSignature: (id: number) =>
    request<EmployeeRecord>(`/employees/${id}/signature`, { method: 'DELETE' }),
  uploadCertificateSignature: async (
    role: 'calibrated_by' | 'signatory',
    file: File
  ): Promise<{ filename: string; url: string }> => {
    const fd = new FormData();
    fd.append('file', file);
    const res = await fetch(`${API_BASE}/signatures/upload?role=${role}`, {
      method: 'POST',
      body: fd,
    });
    const raw = await res.text();
    if (!res.ok) {
      let msg = `HTTP ${res.status}`;
      try { msg = JSON.parse(raw).detail || raw; } catch { msg = raw || msg; }
      throw new Error(msg);
    }
    return JSON.parse(raw) as { filename: string; url: string };
  },
  signatureFileUrl: (filename: string, cacheBust?: number) =>
    `${API_BASE}/signatures/${encodeURIComponent(filename)}${cacheBust ? `?t=${cacheBust}` : ''}`,

  // Certificates
  listCertificates: (search = '') =>
    request<CertificateSummary[]>(`/certificates?search=${encodeURIComponent(search)}`),
  getCertificate: (id: number) => request<CertificateRecord>(`/certificates/${id}`),
  createCertificate: (payload: CertificatePayload) =>
    request<CertificateRecord>('/certificates', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  updateCertificate: (id: number, payload: CertificatePayload) =>
    request<CertificateRecord>(`/certificates/${id}`, {
      method: 'PUT',
      body: JSON.stringify(payload),
    }),
  deleteCertificate: (id: number) =>
    request<{ deleted: boolean }>(`/certificates/${id}`, { method: 'DELETE' }),
  calculateCertificate: (id: number, payload: CertificatePayload, generatePdf = true) =>
    request<CertificateRecord>(`/certificates/${id}/calculate?generate_pdf=${generatePdf}`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),

  excelDownloadUrl: (id: number) => `${API_BASE}/certificates/${id}/export/excel`,
  pdfDownloadUrl: (id: number, inline = false) =>
    `${API_BASE}/certificates/${id}/export/pdf?inline=${inline}`,
  previewImageUrl: (id: number, cacheBust?: number) =>
    `${API_BASE}/certificates/${id}/preview${cacheBust ? `?t=${cacheBust}` : ''}`,
};
