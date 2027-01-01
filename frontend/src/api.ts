import type {
  AppConfig,
  AuthLoginResponse,
  AuthRole,
  AuthUser,
  CertificatePayload,
  CertificateRecord,
  CertificateSummary,
  EmployeeRecord,
  MasterEquipmentRecord,
  TemplateAudit,
  TemplateInfo,
} from './types';

const API_BASE = (import.meta.env.VITE_API_BASE_URL || '/api').replace(/\/+$/, '');
const TOKEN_STORAGE_KEY = 'aii_auth_token';

export { API_BASE };

export function getAuthToken(): string | null {
  try {
    return localStorage.getItem(TOKEN_STORAGE_KEY);
  } catch {
    return null;
  }
}

export function setAuthToken(token: string | null): void {
  try {
    if (token) {
      localStorage.setItem(TOKEN_STORAGE_KEY, token);
    } else {
      localStorage.removeItem(TOKEN_STORAGE_KEY);
    }
  } catch {
    // ignore storage errors
  }
}

export function resolveApiUrl(pathOrUrl: string): string {
  if (!pathOrUrl) return '';
  if (/^https?:\/\//i.test(pathOrUrl)) return pathOrUrl;
  if (pathOrUrl.startsWith('/api/')) {
    return `${API_BASE}${pathOrUrl.slice(4)}`;
  }
  if (pathOrUrl.startsWith('/')) {
    return `${API_BASE}${pathOrUrl}`;
  }
  return `${API_BASE}/${pathOrUrl}`;
}

function buildAuthHeaders(extra?: HeadersInit): Record<string, string> {
  const headers: Record<string, string> = {
    'ngrok-skip-browser-warning': '1',
  };
  const token = getAuthToken();
  if (token) {
    headers.Authorization = `Bearer ${token}`;
  }
  if (extra) {
    if (Array.isArray(extra)) {
      for (const [k, v] of extra) headers[k] = v;
    } else if (extra instanceof Headers) {
      extra.forEach((v, k) => {
        headers[k] = v;
      });
    } else {
      Object.assign(headers, extra);
    }
  }
  return headers;
}

function handleUnauthorized(status: number, path: string): void {
  if (status === 401 && !path.startsWith('/auth/login')) {
    setAuthToken(null);
    window.dispatchEvent(new CustomEvent('aii:unauthorized'));
  }
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, {
    ...init,
    headers: buildAuthHeaders({
      'Content-Type': 'application/json',
      ...(init?.headers as Record<string, string> | undefined),
    }),
  });
  const rawText = await res.text();
  if (!res.ok) {
    handleUnauthorized(res.status, path);
    let msg = `HTTP ${res.status}`;
    if (rawText) {
      try {
        const data = JSON.parse(rawText);
        msg = data.detail || JSON.stringify(data);
      } catch {
        msg = rawText.length > 200 ? `${rawText.slice(0, 200)}...` : rawText;
      }
    } else if (res.status === 500 || res.status === 502 || res.status === 504) {
      msg = `Backend server is not reachable (HTTP ${res.status}). Start the Windows FastAPI backend and refresh.`;
    }
    throw new Error(msg);
  }
  if (!rawText) {
    throw new Error(`Empty response from backend server (${API_BASE}). Make sure the Windows FastAPI backend is running.`);
  }
  const contentType = res.headers.get('content-type') || '';
  if (!contentType.includes('application/json') && rawText.trimStart().startsWith('<')) {
    throw new Error(
      `Received HTML instead of JSON from ${API_BASE}. Check VITE_API_BASE_URL in Vercel and ensure the tunnel is online.`
    );
  }
  return JSON.parse(rawText) as T;
}

async function requestMultipart<T>(path: string, fd: FormData): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, {
    method: 'POST',
    headers: buildAuthHeaders(),
    body: fd,
  });
  const raw = await res.text();
  if (!res.ok) {
    handleUnauthorized(res.status, path);
    let msg = `HTTP ${res.status}`;
    try {
      msg = JSON.parse(raw).detail || raw;
    } catch {
      msg = raw || msg;
    }
    throw new Error(msg);
  }
  return JSON.parse(raw) as T;
}

async function fetchAuthenticatedBlob(urlOrPath: string): Promise<{ blob: Blob; filename: string | null }> {
  const url = resolveApiUrl(urlOrPath);
  const res = await fetch(url, {
    headers: buildAuthHeaders(),
  });
  if (!res.ok) {
    handleUnauthorized(res.status, urlOrPath);
    const txt = await res.text();
    let msg = `HTTP ${res.status}`;
    try {
      msg = JSON.parse(txt).detail || msg;
    } catch {
      if (txt) msg = txt.slice(0, 200);
    }
    throw new Error(msg);
  }
  const disp = res.headers.get('content-disposition') || '';
  const m = disp.match(/filename\*?=(?:UTF-8'')?["']?([^"';]+)["']?/i);
  const filename = m ? decodeURIComponent(m[1]) : null;
  const blob = await res.blob();
  return { blob, filename };
}

export const api = {
  // Authentication & Users
  healthCheck: async (): Promise<{ status: string; service: string }> => {
    const res = await fetch(`${API_BASE}/health`, {
      headers: { 'ngrok-skip-browser-warning': '1' },
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },
  login: async (username: string, password: string): Promise<AuthLoginResponse> => {
    const data = await request<AuthLoginResponse>('/auth/login', {
      method: 'POST',
      body: JSON.stringify({ username, password }),
    });
    setAuthToken(data.access_token);
    return data;
  },
  logout: () => {
    setAuthToken(null);
  },
  me: () => request<AuthUser>('/auth/me'),
  changePassword: (current_password: string, new_password: string) =>
    request<{ updated: boolean }>('/auth/change-password', {
      method: 'POST',
      body: JSON.stringify({ current_password, new_password }),
    }),
  listUsers: () => request<AuthUser[]>('/users'),
  createUser: (data: {
    username: string;
    full_name: string;
    role: AuthRole;
    password: string;
    is_active: boolean;
  }) =>
    request<AuthUser>('/users', {
      method: 'POST',
      body: JSON.stringify(data),
    }),
  updateUser: (
    id: number,
    data: {
      full_name: string;
      role: AuthRole;
      is_active: boolean;
      password?: string;
    }
  ) =>
    request<AuthUser>(`/users/${id}`, {
      method: 'PUT',
      body: JSON.stringify(data),
    }),
  deleteUser: (id: number) => request<{ deleted: boolean }>(`/users/${id}`, { method: 'DELETE' }),

  // Config & Templates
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
    return requestMultipart<EmployeeRecord>(`/employees/${id}/signature`, fd);
  },
  deleteEmployeeSignature: (id: number) =>
    request<EmployeeRecord>(`/employees/${id}/signature`, { method: 'DELETE' }),
  uploadCertificateSignature: async (
    role: 'calibrated_by' | 'signatory',
    file: File
  ): Promise<{ filename: string; url: string }> => {
    const fd = new FormData();
    fd.append('file', file);
    return requestMultipart<{ filename: string; url: string }>(`/signatures/upload?role=${role}`, fd);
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

  // Authenticated binary helpers (send Bearer token via fetch instead of URL query)
  fetchBlobUrl: async (urlOrPath: string): Promise<string> => {
    const { blob } = await fetchAuthenticatedBlob(urlOrPath);
    return URL.createObjectURL(blob);
  },
  downloadFile: async (urlOrPath: string, fallbackFilename: string): Promise<void> => {
    const { blob, filename } = await fetchAuthenticatedBlob(urlOrPath);
    const objectUrl = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = objectUrl;
    a.download = filename || fallbackFilename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(objectUrl), 15000);
  },
};
