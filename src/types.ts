export interface User {
  id: number;
  username: string;
  role: 'admin' | 'user' | 'manager' | 'accounting' | 'sales' | 'warehouse';
  email: string;
  phone?: string;
  status: 'active' | 'passive';
  last_login?: string;
  permissions: string[]; // List of module names the user can access
}

export interface Cari {
  id: number;
  code: string;
  name: string;
  type: 'customer' | 'supplier' | 'subcontractor';
  credit_limit: number;
  opening_balance: number;
  current_balance: number;
  risk_score: number;
  segment: 'A' | 'B' | 'C';
  phone?: string;
  email?: string;
  address?: string;
  tax_office?: string;
  tax_no?: string;
  iban?: string;
  authorized_person?: string;
  notes?: string;
  payment_habit_score?: number;
}

export interface Definition {
  id: number;
  type: 'category' | 'department' | 'position' | 'payment_type' | 'project_type' | 'vehicle_type' | 'unit' | 'vat_rate' | 'bank_name' | 'expense_category' | 'income_category';
  value: string;
  description?: string;
}

export interface Kasa {
  id: number;
  name: string;
  balance: number;
  currency: string;
  description?: string;
}

export interface Banka {
  id: number;
  bank_name: string;
  branch: string;
  account_no: string;
  iban: string;
  balance: number;
  currency: string;
  authorized_person?: string;
  phone?: string;
}

export interface CekSenet {
  id: number;
  type: 'cek' | 'senet';
  direction: 'alinan' | 'verilen';
  portfolio_no: string;
  amount: number;
  due_date: string;
  issue_date: string;
  status: 'portfoy' | 'tahsilde' | 'odendi' | 'iade' | 'protesto';
  cari_id: number;
  bank_info?: string;
  description?: string;
}

export interface JobTracking {
  id: number;
  stok_no: string;
  kitapcik_no: string;
  tahsil_makbuz_no: string;
  name: string;
  phone: string;
  work_description: string;
  price: number;
  paid: number;
  balance: number;
  payment_type: string;
  status: 'beklemede' | 'devam-ediyor' | 'tamamlandi' | 'iptal';
  date: string;
  notes?: string;
  created_at: string;
}

export interface Project {
  id: number;
  project_no: string;
  name: string;
  tender_amount: number;
  budget: number;
  start_date: string;
  end_date: string;
  manager_id: number;
  type: string;
  status: 'planlama' | 'devam-ediyor' | 'tamamlandi' | 'iptal' | 'kritik';
  progress: number;
  description?: string;
  technical_data?: {
    mechanical_info?: string;
    gas_info?: string;
    specs?: string;
  };
}

export interface ProjectTask {
  id: number;
  project_id: number;
  title: string;
  description?: string;
  assigned_to: number;
  start_date: string;
  end_date: string;
  status: 'todo' | 'in-progress' | 'done';
  priority: 'low' | 'medium' | 'high';
}

export interface ProjectCost {
  id: number;
  project_id: number;
  category: 'material' | 'labor' | 'subcontractor' | 'other';
  amount: number;
  date: string;
  description?: string;
}

export interface Personnel {
  id: number;
  sicil_no: string;
  tc_no: string;
  name: string;
  surname: string;
  phone: string;
  email: string;
  address: string;
  department: string;
  position: string;
  sgk_no: string;
  hire_date: string;
  leave_date?: string;
  salary_gross: number;
  salary_net: number;
  status: 'active' | 'inactive';
}

export interface Advance {
  id: number;
  personnel_id: number;
  amount: number;
  date: string;
  status: 'pending' | 'approved' | 'rejected';
  description?: string;
}

export interface Leave {
  id: number;
  personnel_id: number;
  type: 'annual' | 'excuse' | 'sick' | 'unpaid';
  start_date: string;
  end_date: string;
  days: number;
  status: 'pending' | 'approved' | 'rejected';
  description?: string;
}

export interface Vehicle {
  id: number;
  plate: string;
  brand: string;
  model: string;
  year: number;
  color: string;
  km: number;
  type: string;
  status: 'active' | 'maintenance' | 'sold';
}

export interface FuelRecord {
  id: number;
  vehicle_id: number;
  date: string;
  liters: number;
  amount: number;
  km: number;
}

export interface InspectionRecord {
  id: number;
  vehicle_id: number;
  last_date: string;
  next_date: string;
  cost: number;
}

export interface RepairRecord {
  id: number;
  vehicle_id: number;
  date: string;
  description: string;
  cost: number;
}

export interface StockItem {
  id: number;
  code: string;
  name: string;
  group: string;
  purchase_price: number;
  sale_price: number;
  current_stock: number;
  critical_stock: number;
  unit: string;
  barcode?: string;
}

export interface Proposal {
  id: number;
  proposal_no: string;
  cari_id: number;
  date: string;
  valid_until: string;
  total_amount: number;
  status: 'draft' | 'sent' | 'approved' | 'rejected' | 'cancelled';
  items: any[];
}

export interface Order {
  id: number;
  order_no: string;
  cari_id: number;
  date: string;
  total_amount: number;
  status: 'pending' | 'processing' | 'shipped' | 'delivered' | 'cancelled';
  items: any[];
}

export interface Invoice {
  id: number;
  invoice_no: string;
  cari_id: number;
  date: string;
  total_amount: number;
  vat_amount: number;
  status: 'draft' | 'sent' | 'paid' | 'overdue';
  type: 'sales' | 'purchase';
}

export interface Note {
  id: number;
  title: string;
  content: string;
  category: string;
  priority: 'low' | 'normal' | 'high' | 'urgent';
  is_pinned: boolean;
  color?: string;
  created_at: string;
}

export interface AuditLog {
  id: number;
  user_id: number;
  action: string;
  module: string;
  details: string;
  ip_address: string;
  created_at: string;
}

export interface Document {
  id: number;
  title: string;
  category: string;
  file_url: string;
  file_type: string;
  related_entity_type?: string;
  related_entity_id?: number;
  created_at: string;
}

export interface Contract {
  id: number;
  title: string;
  cari_id: number;
  cari_name?: string;
  start_date: string;
  end_date: string;
  amount: number;
  status: 'active' | 'draft' | 'expired' | 'cancelled';
  description?: string;
  created_at: string;
}
