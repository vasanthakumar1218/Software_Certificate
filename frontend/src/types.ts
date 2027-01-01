export type AuthRole = 'admin' | 'engineer' | 'viewer';

export interface AuthUser {
  id: number;
  username: string;
  full_name: string;
  role: AuthRole;
  is_active: boolean;
  created_at: string;
  updated_at: string;
}

export interface AuthLoginResponse {
  access_token: string;
  token_type: string;
  expires_in: number;
  user: AuthUser;
}

export interface UlrTemplate {
  raw: string;
  prefix: string;
  sample_digits: string;
  suffix: string;
}

export interface AppConfig {
  ulr_template: UlrTemplate;
  default_instrument_description: string;
  calibrated_by_designations: string[];
  signatory_designations: string[];
  print_area: string;
  uncertainty_excluded: boolean;
  template_sha256: string;
}

export interface FormulaCheckItem {
  cell: string;
  label: string;
  has_formula: boolean;
  formula: string | null;
  cached_value: string | null;
  status: string;
}

export interface FormulaAnomaly {
  cell: string;
  label: string;
  severity: 'warning' | 'info' | 'error';
  template_value: string;
  description: string;
}

export interface TemplateAudit {
  template_path: string;
  sha256: string;
  sheets: { name: string; sheet_id: string; state: string }[];
  print_area: string;
  ulr_template: UlrTemplate;
  formula_checks: FormulaCheckItem[];
  known_anomalies: FormulaAnomaly[];
}

export interface MasterEquipmentInput {
  slot: number;
  instruments_used?: string;
  make?: string;
  id_no?: string;
  traceability_no: string;
  validity_date: string;
}

export interface MasterEquipmentRecord {
  id: number;
  slot: number;
  instruments_used: string;
  make: string;
  id_no: string;
  traceability_no: string;
  validity_date: string;
  updated_at: string;
}

export interface EmployeeRecord {
  id: number;
  name: string;
  designation: string;
  role_type: 'calibrated_by' | 'signatory' | 'both';
  is_active: boolean;
  has_signature: boolean;
  signature_url: string | null;
  created_at: string;
  updated_at: string;
}

export interface ReadingInput {
  row: number;
  standard_indicator: number | null;
  master_equipment: number | null;
}

export interface ReadingResult {
  row: number;
  standard_indicator: number | null;
  master_equipment: number | null;
  bore_gauge_error: string | null;
  bore_gauge_error_num: number | null;
  has_template_formula: boolean;
  formula_note: string | null;
}

export interface WarningItem {
  field: string;
  severity: 'warning' | 'error' | 'info';
  message: string;
}

export interface TemplateFieldSpec {
  key: string;
  label: string;
  cell: string;
  kind: 'text' | 'number' | 'date';
  optional: boolean;
  default: string;
  placeholder: string;
  section: string;
}

export interface TemplateTableColumnSpec {
  key: string;
  label: string;
  col: string;
  kind: 'number' | 'text' | 'formula';
  role: 'std' | 'obs' | 'err' | 'text' | 'formula';
  placeholder: string;
}

export interface TemplateTableSpec {
  title: string;
  unit_label: string;
  columns: TemplateTableColumnSpec[];
  zero_row: number | null;
  zero_defaults: Record<string, any>;
  rows: number[];
  row_labels: Record<string, string>;
  summary_cells: { cell: string; label: string }[];
  extra_note: string;
}

export interface TemplateInfo {
  id: string;
  name: string;
  short_name: string;
  category?: string;
  filename: string;
  sheet_name: string;
  print_area: string;
  default_description: string;
  sha256: string;
  ulr_template: UlrTemplate;
  has_condition: boolean;
  has_location: boolean;
  supports_decimals: boolean;
  default_std_decimals: number;
  default_obs_decimals: number;
  default_err_decimals: number;
  instrument_fields: TemplateFieldSpec[];
  extra_fields: TemplateFieldSpec[];
  masters: {
    slot: number;
    instruments_used: string;
    make: string;
    id_no: string;
    traceability_no: string;
    validity_date: string;
  }[];
  table: TemplateTableSpec | null;
}

export interface CertificatePayload {
  template_id: string;

  ulr_digits: string;
  date_of_calibration: string;
  next_calibration_due: string;
  issued_date: string;

  customer_name: string;
  customer_address: string;
  dc_number: string;
  dc_date: string;
  date_of_receipt: string;

  instrument_description: string;
  instrument_range: string;
  serial_number: string;
  make: string;
  identification_no: string;
  srf_certificate_no: string;
  condition_of_item: string;
  location: string;

  masters: MasterEquipmentInput[];

  zero_standard: number | null;
  readings: ReadingInput[];

  // Generic template data
  extra_values: Record<string, any>;
  zero_values: Record<string, any>;
  generic_rows: Record<string, any>[];

  // Flexible decimal precision controls (increase / decrease zeros)
  std_decimals: number;
  obs_decimals: number;
  err_decimals: number;
  trim_trailing_zeros: boolean;

  calibrated_by_name: string;
  calibrated_by_designation: string;
  calibrated_by_signature_emp_id: number | null;
  calibrated_by_signature_file: string | null;
  signatory_name: string;
  signatory_designation: string;
  signatory_signature_emp_id: number | null;
  signatory_signature_file: string | null;

  status: 'draft' | 'calculated' | 'exported';
}

export interface CalculationResult {
  full_ulr_no: string;
  zero_standard: number | null;
  zero_master: number | null;
  zero_error: string;
  readings: ReadingResult[];
  adjacent_error: string | null;
  adjacent_error_num: number | null;
  wide_range_accuracy: string | null;
  wide_range_accuracy_num: number | null;
  engine_used: string;
  calculated_at: string;
  warnings: WarningItem[];
  formula_anomalies: FormulaAnomaly[];
  generic_results: Record<string, any>[];
  summary_results: Record<string, string>;
}

export interface CertificateRecord {
  id: number;
  template_id: string;
  full_ulr_no: string;
  status: string;
  payload: CertificatePayload;
  calculation: CalculationResult | null;
  xlsx_ready: boolean;
  pdf_ready: boolean;
  preview_ready: boolean;
  created_at: string;
  updated_at: string;
}

export interface CertificateSummary {
  id: number;
  template_id: string;
  full_ulr_no: string;
  customer_name: string;
  date_of_calibration: string;
  instrument_range: string;
  serial_number: string;
  srf_certificate_no: string;
  status: string;
  updated_at: string;
  pdf_ready: boolean;
  xlsx_ready: boolean;
}

export const READING_ROW_NUMBERS = [39, 41, 43, 45, 47, 49, 51, 53, 55, 57];

export function createEmptyPayload(
  masters: MasterEquipmentRecord[] = [],
  defaultDescription = 'Bore Gauge'
): CertificatePayload {
  return {
    template_id: 'bore_gauge',

    ulr_digits: '',
    date_of_calibration: '',
    next_calibration_due: '',
    issued_date: '',

    customer_name: '',
    customer_address: '',
    dc_number: '',
    dc_date: '',
    date_of_receipt: '',

    instrument_description: defaultDescription,
    instrument_range: '',
    serial_number: '',
    make: '',
    identification_no: '',
    srf_certificate_no: '',
    condition_of_item: '',
    location: '',

    masters: masters.map((m) => ({
      slot: m.slot,
      instruments_used: m.instruments_used,
      make: m.make,
      id_no: m.id_no,
      traceability_no: m.traceability_no,
      validity_date: m.validity_date,
    })),

    zero_standard: 0,
    readings: READING_ROW_NUMBERS.map((row) => ({
      row,
      standard_indicator: null,
      master_equipment: null,
    })),

    extra_values: {},
    zero_values: {},
    generic_rows: [],

    std_decimals: 1,
    obs_decimals: 4,
    err_decimals: 4,
    trim_trailing_zeros: false,

    calibrated_by_name: '',
    calibrated_by_designation: '',
    calibrated_by_signature_emp_id: null,
    calibrated_by_signature_file: null,
    signatory_name: '',
    signatory_designation: '',
    signatory_signature_emp_id: null,
    signatory_signature_file: null,

    status: 'draft',
  };
}

export function createEmptyPayloadForTemplate(
  template: TemplateInfo,
  boreGaugeMasters: MasterEquipmentRecord[] = []
): CertificatePayload {
  if (template.id === 'bore_gauge') {
    return createEmptyPayload(boreGaugeMasters, template.default_description);
  }
  const genericRows = template.table
    ? template.table.rows.map((rn) => {
        const obj: Record<string, any> = { row: rn };
        template.table!.columns.forEach((c) => {
          if (c.kind === 'text' && template.table!.row_labels[String(rn)] && c.key === 'ref_angle') {
            obj[c.key] = template.table!.row_labels[String(rn)];
          } else {
            obj[c.key] = '';
          }
        });
        return obj;
      })
    : [];

  return {
    template_id: template.id,
    ulr_digits: '',
    date_of_calibration: '',
    next_calibration_due: '',
    issued_date: '',

    customer_name: '',
    customer_address: '',
    dc_number: '',
    dc_date: '',
    date_of_receipt: '',

    instrument_description: template.default_description,
    instrument_range: '',
    serial_number: '',
    make: '',
    identification_no: '',
    srf_certificate_no: '',
    condition_of_item: '',
    location: '',

    masters: template.masters.map((m) => ({
      slot: m.slot,
      instruments_used: m.instruments_used,
      make: m.make,
      id_no: m.id_no,
      traceability_no: m.traceability_no,
      validity_date: m.validity_date,
    })),

    zero_standard: 0,
    readings: [],

    extra_values: {},
    zero_values: template.table?.zero_defaults ? { ...template.table.zero_defaults } : {},
    generic_rows: genericRows,

    std_decimals: template.default_std_decimals,
    obs_decimals: template.default_obs_decimals,
    err_decimals: template.default_err_decimals,
    trim_trailing_zeros: false,

    calibrated_by_name: '',
    calibrated_by_designation: '',
    calibrated_by_signature_emp_id: null,
    calibrated_by_signature_file: null,
    signatory_name: '',
    signatory_designation: '',
    signatory_signature_emp_id: null,
    signatory_signature_file: null,

    status: 'draft',
  };
}
