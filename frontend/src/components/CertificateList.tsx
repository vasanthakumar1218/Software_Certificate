import { useEffect, useState } from 'react';
import { Download, Edit3, FileSpreadsheet, FileText, Plus, Search, Trash2 } from 'lucide-react';
import { api } from '../api';
import type { CertificateSummary } from '../types';

interface CertificateListProps {
  templateNames: Record<string, string>;
  onOpenCertificate: (id: number) => void;
  onNewCertificate: () => void;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

function formatDisplayDate(iso: string) {
  if (!iso) return '—';
  const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}.${m[2]}.${m[1]}` : iso;
}

export function CertificateList({
  templateNames,
  onOpenCertificate,
  onNewCertificate,
  notify,
}: CertificateListProps) {
  const [search, setSearch] = useState('');
  const [items, setItems] = useState<CertificateSummary[]>([]);
  const [loading, setLoading] = useState(false);

  const load = async (q = search) => {
    setLoading(true);
    try {
      const data = await api.listCertificates(q);
      setItems(data);
    } catch (e: any) {
      notify(e.message || 'Failed to load certificates', 'error');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    load('');
  }, []);

  const handleDelete = async (id: number, ulr: string) => {
    if (!window.confirm(`Delete certificate ${ulr || `#${id}`}?`)) return;
    try {
      await api.deleteCertificate(id);
      notify('Certificate deleted', 'info');
      load(search);
    } catch (e: any) {
      notify(e.message, 'error');
    }
  };

  return (
    <div className="card">
      <div className="card-header">
        <div>
          <h2 className="card-title">Existing Calibration Certificates</h2>
          <span className="card-subtitle">
            Search by ULR number, customer name, serial number, SRF number, or range
          </span>
        </div>
        <button className="btn btn-primary" onClick={onNewCertificate}>
          <Plus size={15} /> Create New Certificate
        </button>
      </div>
      <div className="card-body">
        <div className="row-wrap" style={{ marginBottom: 16 }}>
          <div style={{ flex: 1, minWidth: 260, position: 'relative' }}>
            <input
              type="text"
              className="input-editable"
              placeholder="Search ULR, Customer, Serial No, SRF No..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && load(search)}
              style={{ paddingLeft: 34 }}
            />
            <Search
              size={15}
              style={{ position: 'absolute', left: 10, top: 10, color: '#64748b' }}
            />
          </div>
          <button className="btn btn-secondary" onClick={() => load(search)} disabled={loading}>
            Search
          </button>
          <button
            className="btn btn-secondary"
            onClick={() => {
              setSearch('');
              load('');
            }}
          >
            Clear
          </button>
        </div>

        <div style={{ overflowX: 'auto' }}>
          <table className="data-table">
            <thead>
              <tr>
                <th>ID</th>
                <th>Type</th>
                <th>ULR Number</th>
                <th>Customer Name</th>
                <th>Cal. Date</th>
                <th>Range / Size</th>
                <th>Serial No</th>
                <th>SRF No</th>
                <th>Status</th>
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {items.length === 0 ? (
                <tr>
                  <td colSpan={10} className="center" style={{ padding: 36, color: '#64748b' }}>
                    {loading ? 'Loading certificates...' : 'No certificates found yet.'}
                  </td>
                </tr>
              ) : (
                items.map((c) => (
                  <tr key={c.id}>
                    <td className="mono">#{c.id}</td>
                    <td>
                      <span className="badge badge-info">
                        {templateNames[c.template_id] || c.template_id}
                      </span>
                    </td>
                    <td className="mono" style={{ fontWeight: 700 }}>
                      {c.full_ulr_no || '—'}
                    </td>
                    <td>{c.customer_name || '—'}</td>
                    <td className="mono">{formatDisplayDate(c.date_of_calibration)}</td>
                    <td>{c.instrument_range || '—'}</td>
                    <td className="mono">{c.serial_number || '-'}</td>
                    <td className="mono">{c.srf_certificate_no || '—'}</td>
                    <td>
                      <span className={`badge badge-${c.status}`}>{c.status}</span>
                    </td>
                    <td>
                      <div className="row-wrap">
                        <button
                          className="btn btn-secondary btn-sm"
                          onClick={() => onOpenCertificate(c.id)}
                          title="Edit / Open"
                        >
                          <Edit3 size={13} /> Open
                        </button>
                        {c.xlsx_ready && (
                          <button
                            type="button"
                            className="btn btn-secondary btn-sm"
                            onClick={() =>
                              api
                                .downloadFile(
                                  api.excelDownloadUrl(c.id),
                                  `Certificate_${c.full_ulr_no || c.id}.xlsx`
                                )
                                .catch((e) => notify(e.message, 'error'))
                            }
                            title="Download Excel"
                          >
                            <FileSpreadsheet size={13} /> XLSX
                          </button>
                        )}
                        {c.pdf_ready && (
                          <button
                            type="button"
                            className="btn btn-secondary btn-sm"
                            onClick={() =>
                              api
                                .downloadFile(
                                  api.pdfDownloadUrl(c.id),
                                  `Certificate_${c.full_ulr_no || c.id}.pdf`
                                )
                                .catch((e) => notify(e.message, 'error'))
                            }
                            title="Download PDF"
                          >
                            <FileText size={13} /> PDF
                          </button>
                        )}
                        <button
                          className="btn btn-danger btn-sm"
                          onClick={() => handleDelete(c.id, c.full_ulr_no)}
                          title="Delete"
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
