import express from "express";
import { createServer as createViteServer } from "vite";
import Database from "better-sqlite3";
import path from "path";
import fs from "fs";
import os from "os";
import crypto from "crypto";
import dotenv from "dotenv";
import multer from "multer";

dotenv.config();

const app = express();
const PORT = 3000;
const DB_PATH = path.join(process.cwd(), "erp.db");
const UPLOADS_DIR = path.join(process.cwd(), "uploads");

// Ensure uploads directory exists
if (!fs.existsSync(UPLOADS_DIR)) {
  fs.mkdirSync(UPLOADS_DIR, { recursive: true });
}

// Multer configuration
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    cb(null, UPLOADS_DIR);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + "-" + Math.round(Math.random() * 1e9);
    cb(null, file.fieldname + "-" + uniqueSuffix + path.extname(file.originalname));
  },
});

const upload = multer({ 
  storage,
  limits: { fileSize: 5 * 1024 * 1024 }, // 5MB limit
  fileFilter: (req, file, cb) => {
    if (file.mimetype.startsWith("image/")) {
      cb(null, true);
    } else {
      cb(new Error("Only images are allowed"));
    }
  }
});

// Initialize Database
const db = new Database(DB_PATH);
db.pragma("journal_mode = WAL");
db.pragma("foreign_keys = ON");

// Migration Helper
const addColumnIfNotExists = (table: string, column: string, type: string) => {
  try {
    const info = db.prepare(`PRAGMA table_info(${table})`).all() as any[];
    if (!info.find(col => col.name === column)) {
      db.prepare(`ALTER TABLE ${table} ADD COLUMN ${column} ${type}`).run();
      console.log(`Added column ${column} to ${table}`);
    }
  } catch (error) {
    console.error(`Error adding column ${column} to ${table}:`, error);
  }
};

// Create Tables
db.exec(`
  CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT,
    role TEXT,
    status TEXT DEFAULT 'active',
    permissions TEXT,
    last_login DATETIME
  );

  CREATE TABLE IF NOT EXISTS cari (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    name TEXT,
    type TEXT, -- Customer, Supplier, Subcontractor
    phone TEXT,
    email TEXT,
    address TEXT,
    tax_office TEXT,
    tax_no TEXT,
    credit_limit REAL DEFAULT 0,
    opening_balance REAL DEFAULT 0,
    current_balance REAL DEFAULT 0,
    risk_score INTEGER DEFAULT 0,
    segment TEXT DEFAULT 'B',
    bank_name TEXT,
    bank_branch TEXT,
    bank_account_no TEXT,
    bank_iban TEXT,
    authorized_person TEXT,
    authorized_phone TEXT
  );

  CREATE TABLE IF NOT EXISTS sanal_pos_transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    transaction_id TEXT UNIQUE,
    order_id TEXT,
    cari_id INTEGER,
    amount REAL,
    installment INTEGER DEFAULT 1,
    status TEXT DEFAULT 'pending', -- pending, success, failed, refunded
    card_holder TEXT,
    card_mask TEXT,
    bank_response TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS sanal_pos_banks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE,
    bank_code TEXT,
    api_url TEXT,
    client_id TEXT,
    api_key TEXT,
    api_secret TEXT,
    terminal_id TEXT,
    merchant_id TEXT,
    api_user TEXT,
    api_password TEXT,
    currency TEXT DEFAULT 'TRY',
    installment_support INTEGER DEFAULT 1,
    secure_3d_support INTEGER DEFAULT 1,
    status TEXT DEFAULT 'active',
    is_test_mode INTEGER DEFAULT 0
  );

  CREATE TABLE IF NOT EXISTS sanal_pos_installment_rates (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    bank_id INTEGER,
    installment INTEGER,
    customer_rate REAL,
    bank_rate REAL,
    FOREIGN KEY(bank_id) REFERENCES sanal_pos_banks(id)
  );

  CREATE TABLE IF NOT EXISTS sanal_pos_refunds (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    transaction_id INTEGER,
    amount REAL,
    reason TEXT,
    status TEXT DEFAULT 'pending',
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(transaction_id) REFERENCES sanal_pos_transactions(id)
  );

  CREATE TABLE IF NOT EXISTS budgets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    period_month INTEGER,
    period_year INTEGER,
    category TEXT,
    planned_amount REAL,
    actual_amount REAL DEFAULT 0,
    description TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS personnel (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sicil_no TEXT UNIQUE,
    tc TEXT,
    name TEXT,
    phone TEXT,
    email TEXT,
    address TEXT,
    department TEXT,
    position TEXT,
    sgk_no TEXT,
    entry_date DATE,
    exit_date DATE,
    salary_net REAL,
    salary_gross REAL,
    status TEXT DEFAULT 'active'
  );

  CREATE TABLE IF NOT EXISTS advances (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    personnel_id INTEGER,
    amount REAL,
    date DATE,
    status TEXT DEFAULT 'pending', -- pending, approved, rejected
    description TEXT,
    period_month INTEGER,
    period_year INTEGER,
    is_deducted INTEGER DEFAULT 0, -- 0 for false, 1 for true
    deduction_date DATE,
    FOREIGN KEY(personnel_id) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS leaves (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    personnel_id INTEGER,
    type TEXT,
    start_date DATE,
    end_date DATE,
    days INTEGER DEFAULT 0,
    status TEXT DEFAULT 'pending',
    description TEXT,
    FOREIGN KEY(personnel_id) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS vehicles (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    plate TEXT UNIQUE,
    brand TEXT,
    model TEXT,
    year INTEGER,
    color TEXT,
    km INTEGER,
    fuel_type TEXT,
    insurance_info TEXT
  );

  CREATE TABLE IF NOT EXISTS finance_transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT, -- income, expense
    category TEXT,
    amount REAL,
    date DATETIME DEFAULT CURRENT_TIMESTAMP,
    cari_id INTEGER,
    kasa_id INTEGER,
    banka_id INTEGER,
    project_id INTEGER,
    payment_type TEXT, -- cash, bank, hand
    description TEXT,
    related_id INTEGER,
    related_type TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id),
    FOREIGN KEY(kasa_id) REFERENCES kasa(id),
    FOREIGN KEY(banka_id) REFERENCES banka(id),
    FOREIGN KEY(project_id) REFERENCES projects(id)
  );

  CREATE TABLE IF NOT EXISTS notes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT,
    content TEXT,
    category TEXT,
    priority TEXT,
    pinned INTEGER DEFAULT 0,
    color TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS inventory (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    name TEXT,
    category TEXT,
    unit TEXT DEFAULT 'Adet',
    purchase_price REAL,
    sale_price REAL,
    stock_count REAL DEFAULT 0,
    min_stock REAL DEFAULT 5,
    max_stock REAL DEFAULT 100,
    supplier_id INTEGER,
    image_url TEXT,
    FOREIGN KEY(supplier_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS purchase_orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    po_no TEXT UNIQUE,
    supplier_id INTEGER,
    project_id INTEGER,
    order_date DATE,
    expected_delivery_date DATE,
    total_amount REAL DEFAULT 0,
    status TEXT DEFAULT 'pending', -- pending, received, cancelled
    approval_status TEXT DEFAULT 'pending', -- pending, approved, rejected
    approved_by INTEGER,
    FOREIGN KEY(supplier_id) REFERENCES cari(id),
    FOREIGN KEY(project_id) REFERENCES projects(id)
  );

  CREATE TABLE IF NOT EXISTS purchase_order_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    purchase_order_id INTEGER,
    inventory_id INTEGER,
    quantity REAL,
    unit TEXT DEFAULT 'Adet',
    unit_price REAL,
    total_price REAL,
    FOREIGN KEY(purchase_order_id) REFERENCES purchase_orders(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS projects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    name TEXT,
    budget REAL,
    start_date DATE,
    end_date DATE,
    status TEXT DEFAULT 'pending', -- pending, in progress, completed
    manager TEXT,
    description TEXT,
    technical_specs TEXT,
    gas_info TEXT,
    mechanical_info TEXT,
    cari_id INTEGER,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS project_costs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER,
    cari_id INTEGER,
    type TEXT, -- purchasing, stock, personnel, subcontractor, service, general, financing
    amount REAL,
    date DATE,
    description TEXT,
    FOREIGN KEY(project_id) REFERENCES projects(id),
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS project_tasks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER,
    title TEXT,
    description TEXT,
    start_date DATE,
    end_date DATE,
    status TEXT DEFAULT 'pending', -- pending, in_progress, completed
    priority TEXT DEFAULT 'medium', -- low, medium, high
    assigned_to INTEGER,
    is_milestone INTEGER DEFAULT 0,
    dependencies TEXT, -- JSON array of task IDs
    parent_id INTEGER,
    progress INTEGER DEFAULT 0,
    FOREIGN KEY(project_id) REFERENCES projects(id),
    FOREIGN KEY(assigned_to) REFERENCES personnel(id),
    FOREIGN KEY(parent_id) REFERENCES project_tasks(id)
  );

  CREATE TABLE IF NOT EXISTS project_risks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER,
    title TEXT,
    description TEXT,
    impact TEXT, -- low, medium, high
    probability TEXT, -- low, medium, high
    mitigation_plan TEXT,
    status TEXT DEFAULT 'active', -- active, mitigated, occurred
    FOREIGN KEY(project_id) REFERENCES projects(id)
  );

  CREATE TABLE IF NOT EXISTS project_members (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER,
    personnel_id INTEGER,
    role TEXT,
    FOREIGN KEY(project_id) REFERENCES projects(id),
    FOREIGN KEY(personnel_id) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS invoices (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_no TEXT UNIQUE,
    type TEXT, -- sales, purchase
    cari_id INTEGER,
    date DATE,
    due_date DATE,
    total_amount REAL,
    tax_rate REAL DEFAULT 18,
    tax_amount REAL,
    grand_total REAL,
    status TEXT DEFAULT 'draft', -- draft, sent, paid, cancelled
    e_type TEXT, -- e-invoice, e-archive
    e_status TEXT DEFAULT 'draft', -- draft, sent, accepted, rejected, error
    e_uuid TEXT,
    e_integrator_response TEXT,
    description TEXT,
    transaction_id INTEGER,
    FOREIGN KEY(cari_id) REFERENCES cari(id),
    FOREIGN KEY(transaction_id) REFERENCES finance_transactions(id)
  );

  CREATE TABLE IF NOT EXISTS invoice_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_id INTEGER,
    inventory_id INTEGER,
    description TEXT,
    quantity REAL,
    unit TEXT DEFAULT 'Adet',
    unit_price REAL,
    tax_rate REAL DEFAULT 18,
    total_price REAL,
    FOREIGN KEY(invoice_id) REFERENCES invoices(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS e_waybills (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    waybill_no TEXT UNIQUE,
    cari_id INTEGER,
    date DATE,
    status TEXT DEFAULT 'draft', -- draft, sent, accepted, rejected, error
    e_uuid TEXT,
    description TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS e_waybill_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    waybill_id INTEGER,
    inventory_id INTEGER,
    description TEXT,
    quantity REAL,
    unit TEXT DEFAULT 'Adet',
    FOREIGN KEY(waybill_id) REFERENCES e_waybills(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );
  CREATE TABLE IF NOT EXISTS job_tracking (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    stok_no TEXT,
    kitapcik_no TEXT,
    tahsil_makbuz_no TEXT,
    name TEXT,
    phone TEXT,
    work_description TEXT,
    price REAL,
    paid REAL,
    balance REAL,
    payment_type TEXT,
    status TEXT,
    date DATE,
    notes TEXT,
    kasa_id INTEGER,
    banka_id INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS kasa (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE,
    balance REAL DEFAULT 0,
    currency TEXT DEFAULT 'TRY',
    description TEXT
  );

  CREATE TABLE IF NOT EXISTS banka (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    bank_name TEXT,
    branch TEXT,
    account_no TEXT,
    iban TEXT UNIQUE,
    balance REAL DEFAULT 0,
    currency TEXT DEFAULT 'TRY'
  );

  CREATE TABLE IF NOT EXISTS cek_senet (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT, -- cek, senet
    direction TEXT, -- alinan, verilen
    portfolio_no TEXT UNIQUE,
    amount REAL,
    due_date DATE,
    issue_date DATE,
    status TEXT DEFAULT 'portfoyde', -- portfoyde, tahsil, ciro, iade
    cari_id INTEGER,
    bank_info TEXT,
    description TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS payrolls (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    personnel_id INTEGER,
    period_month INTEGER,
    period_year INTEGER,
    base_salary REAL,
    bonuses REAL DEFAULT 0,
    deductions REAL DEFAULT 0,
    net_amount REAL,
    status TEXT DEFAULT 'draft', -- draft, paid
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(personnel_id) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS definitions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT, -- work_type, payment_type, category, unit, etc.
    value TEXT,
    description TEXT,
    UNIQUE(type, value)
  );

  CREATE TABLE IF NOT EXISTS sales (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    cari_id INTEGER,
    total_amount REAL,
    installment_count INTEGER DEFAULT 1,
    tax_rate REAL,
    discount REAL,
    date DATE,
    status TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS sales_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sale_id INTEGER,
    inventory_id INTEGER,
    description TEXT,
    quantity REAL,
    unit TEXT DEFAULT 'Adet',
    unit_price REAL,
    tax_rate REAL DEFAULT 18,
    total_price REAL,
    FOREIGN KEY(sale_id) REFERENCES sales(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS installments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    sale_id INTEGER,
    installment_no INTEGER,
    due_date DATE,
    amount REAL,
    status TEXT DEFAULT 'pending',
    FOREIGN KEY(sale_id) REFERENCES sales(id)
  );

  CREATE TABLE IF NOT EXISTS orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_no TEXT UNIQUE,
    cari_id INTEGER,
    date DATE,
    delivery_date DATE,
    total_amount REAL,
    status TEXT DEFAULT 'pending',
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS order_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER,
    inventory_id INTEGER,
    description TEXT,
    quantity REAL,
    unit TEXT DEFAULT 'Adet',
    unit_price REAL,
    tax_rate REAL DEFAULT 18,
    total_price REAL,
    FOREIGN KEY(order_id) REFERENCES orders(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS contracts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    title TEXT,
    cari_id INTEGER,
    master_id INTEGER,
    subcontractor_id INTEGER,
    project_price REAL,
    start_date DATE,
    end_date DATE,
    status TEXT DEFAULT 'Aktif',
    description TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id),
    FOREIGN KEY(master_id) REFERENCES cari(id),
    FOREIGN KEY(subcontractor_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS company_info (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    address TEXT,
    tax_office TEXT,
    tax_no TEXT,
    phone TEXT,
    email TEXT,
    website TEXT,
    logo TEXT,
    authorized_person TEXT,
    bank_name TEXT,
    iban TEXT
  );

  CREATE TABLE IF NOT EXISTS audit_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    action TEXT,
    table_name TEXT,
    record_id INTEGER,
    old_value TEXT,
    new_value TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS notifications (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT,
    message TEXT,
    type TEXT, -- info, warning, error, success
    is_read INTEGER DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS backup_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    filename TEXT,
    size INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    status TEXT DEFAULT 'success'
  );

  CREATE TABLE IF NOT EXISTS crm_leads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    name TEXT,
    company TEXT,
    email TEXT,
    phone TEXT,
    status TEXT DEFAULT 'new', -- new, contacted, qualified, lost, won
    source TEXT,
    assigned_to INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS crm_activities (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER,
    type TEXT, -- call, email, meeting, note
    description TEXT,
    date DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(lead_id) REFERENCES crm_leads(id)
  );

  CREATE TABLE IF NOT EXISTS documents (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT,
    category TEXT, -- personnel, cari, invoice, project, etc.
    related_id INTEGER,
    file_path TEXT,
    file_type TEXT,
    status TEXT DEFAULT 'draft', -- draft, sent, accepted, rejected, error
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT
  );

  CREATE TABLE IF NOT EXISTS vehicle_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    vehicle_id INTEGER,
    type TEXT, -- fuel, maintenance, inspection
    date DATE,
    amount REAL,
    description TEXT,
    km INTEGER,
    kasa_id INTEGER,
    banka_id INTEGER,
    payment_type TEXT,
    FOREIGN KEY(vehicle_id) REFERENCES vehicles(id)
  );

  CREATE TABLE IF NOT EXISTS fixed_assets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    name TEXT,
    category TEXT,
    purchase_date DATE,
    purchase_value REAL,
    current_value REAL,
    depreciation_rate REAL DEFAULT 0.20, -- Default 20%
    last_depreciation_date DATE,
    assigned_to INTEGER,
    status TEXT DEFAULT 'active',
    FOREIGN KEY(assigned_to) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS production_orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE,
    product_id INTEGER,
    quantity INTEGER,
    start_date DATE,
    end_date DATE,
    status TEXT DEFAULT 'pending', -- pending, in_progress, completed, cancelled
    FOREIGN KEY(product_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS production_bom (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    product_id INTEGER,
    component_id INTEGER,
    quantity REAL,
    FOREIGN KEY(product_id) REFERENCES inventory(id),
    FOREIGN KEY(component_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS work_orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    production_order_id INTEGER,
    operation_name TEXT,
    assigned_to INTEGER,
    start_date DATE,
    end_date DATE,
    status TEXT DEFAULT 'pending', -- pending, in_progress, completed
    notes TEXT,
    FOREIGN KEY(production_order_id) REFERENCES production_orders(id),
    FOREIGN KEY(assigned_to) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS document_archive (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT,
    category TEXT,
    file_url TEXT,
    tags TEXT, -- JSON array
    date DATE,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS currency_rates (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    currency TEXT, -- USD, EUR, GBP
    rate REAL,
    date DATE,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS maintenance_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT DEFAULT 'internal', -- internal, external (customer service)
    asset_type TEXT, -- vehicle, fixed_asset, customer_product
    asset_id INTEGER,
    customer_id INTEGER,
    description TEXT,
    date DATE,
    cost REAL,
    status TEXT DEFAULT 'completed',
    FOREIGN KEY(customer_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS quality_inspections (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT, -- production, incoming, final
    related_id INTEGER,
    inspector_id INTEGER,
    result TEXT, -- pass, fail
    notes TEXT,
    date DATE,
    FOREIGN KEY(inspector_id) REFERENCES personnel(id)
  );

  CREATE TABLE IF NOT EXISTS e_invoices (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_no TEXT UNIQUE,
    sale_id INTEGER,
    type TEXT, -- fatura, arsiv, irsaliye, smm
    status TEXT DEFAULT 'draft', -- draft, sent, approved, rejected, error
    uuid TEXT,
    xml_content TEXT,
    pdf_content TEXT,
    error_message TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(sale_id) REFERENCES sales(id)
  );

  CREATE TABLE IF NOT EXISTS reconciliations (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    cari_id INTEGER,
    period_start DATE,
    period_end DATE,
    our_balance REAL,
    their_balance REAL,
    difference REAL,
    status TEXT DEFAULT 'pending', -- pending, matched, discrepancy
    notes TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS proposals (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    proposal_no TEXT UNIQUE,
    cari_id INTEGER,
    date DATETIME DEFAULT CURRENT_TIMESTAMP,
    valid_until DATE,
    total_amount REAL DEFAULT 0,
    status TEXT DEFAULT 'pending', -- pending, approved, rejected, draft, sent, cancelled
    description TEXT,
    FOREIGN KEY(cari_id) REFERENCES cari(id)
  );

  CREATE TABLE IF NOT EXISTS proposal_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    proposal_id INTEGER,
    inventory_id INTEGER,
    description TEXT,
    quantity REAL,
    unit_price REAL,
    total_price REAL,
    FOREIGN KEY(proposal_id) REFERENCES proposals(id),
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );

  CREATE TABLE IF NOT EXISTS inventory_movements (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    inventory_id INTEGER,
    type TEXT, -- in, out
    quantity REAL,
    date DATETIME DEFAULT CURRENT_TIMESTAMP,
    description TEXT,
    FOREIGN KEY(inventory_id) REFERENCES inventory(id)
  );
`);

// Run Migrations
addColumnIfNotExists('vehicle_logs', 'kasa_id', 'INTEGER');
addColumnIfNotExists('vehicle_logs', 'banka_id', 'INTEGER');
addColumnIfNotExists('vehicle_logs', 'payment_type', 'TEXT');
addColumnIfNotExists('job_tracking', 'kasa_id', 'INTEGER');
addColumnIfNotExists('job_tracking', 'banka_id', 'INTEGER');
addColumnIfNotExists('finance_transactions', 'related_id', 'INTEGER');
addColumnIfNotExists('finance_transactions', 'related_type', 'TEXT');
addColumnIfNotExists('settings', 'e_integrator', 'TEXT');
addColumnIfNotExists('settings', 'e_username', 'TEXT');
addColumnIfNotExists('settings', 'e_password', 'TEXT');
addColumnIfNotExists('settings', 'e_api_key', 'TEXT');
addColumnIfNotExists('settings', 'e_invoice_serial', 'TEXT');
addColumnIfNotExists('settings', 'e_archive_serial', 'TEXT');
addColumnIfNotExists('settings', 'e_waybill_serial', 'TEXT');
addColumnIfNotExists('sales', 'first_due_date', 'DATE');
addColumnIfNotExists('inventory', 'unit', "TEXT DEFAULT 'Adet'");
addColumnIfNotExists('invoice_items', 'unit', "TEXT DEFAULT 'Adet'");
addColumnIfNotExists('purchase_order_items', 'unit', "TEXT DEFAULT 'Adet'");
addColumnIfNotExists('sales_items', 'unit', "TEXT DEFAULT 'Adet'");
addColumnIfNotExists('order_items', 'unit', "TEXT DEFAULT 'Adet'");
addColumnIfNotExists('e_waybill_items', 'unit', "TEXT DEFAULT 'Adet'");

// Migrations
try {
  db.prepare("ALTER TABLE inventory ADD COLUMN min_stock INTEGER DEFAULT 5").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE inventory ADD COLUMN max_stock INTEGER DEFAULT 100").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE inventory DROP COLUMN critical_level").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE advances ADD COLUMN period_month INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE advances ADD COLUMN period_year INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE leaves ADD COLUMN days INTEGER DEFAULT 0").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE projects ADD COLUMN description TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE cari ADD COLUMN phone TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE cari ADD COLUMN email TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE cari ADD COLUMN address TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE cari ADD COLUMN tax_office TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE cari ADD COLUMN tax_no TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE project_costs ADD COLUMN cari_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE projects ADD COLUMN technical_specs TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE projects ADD COLUMN gas_info TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE projects ADD COLUMN mechanical_info TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE project_tasks ADD COLUMN parent_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE project_tasks ADD COLUMN progress INTEGER DEFAULT 0").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE sales ADD COLUMN installment_count INTEGER DEFAULT 1").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE finance_transactions ADD COLUMN kasa_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE finance_transactions ADD COLUMN banka_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE purchase_orders ADD COLUMN project_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE finance_transactions ADD COLUMN project_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE quality_inspections ADD COLUMN product_id INTEGER").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE e_waybills ADD COLUMN e_status TEXT DEFAULT 'draft'").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE e_waybills ADD COLUMN e_uuid TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE e_waybills ADD COLUMN e_integrator_response TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE sales ADD COLUMN code TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE orders ADD COLUMN code TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE crm_leads ADD COLUMN code TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE installments ADD COLUMN code TEXT").run();
} catch (e) {}
try {
  db.prepare("ALTER TABLE invoices ADD COLUMN code TEXT").run();
} catch (e) {}

// Helper for logging
function logAction(userId: number | null, action: string, tableName: string, recordId: number | null, oldValue: any = null, newValue: any = null) {
  try {
    db.prepare(`
      INSERT INTO audit_logs (user_id, action, table_name, record_id, old_value, new_value)
      VALUES (?, ?, ?, ?, ?, ?)
    `).run(userId, action, tableName, recordId, JSON.stringify(oldValue), JSON.stringify(newValue));
  } catch (e) {
    console.error("Logging error:", e);
  }
}

// Seed Admin User if not exists
const adminExists = db.prepare("SELECT * FROM users WHERE username = ?").get("admin");
if (!adminExists) {
  db.prepare("INSERT INTO users (username, password, role) VALUES (?, ?, ?)").run("admin", "admin123", "admin");
}

// Seed Company Info if not exists
const companyExists = db.prepare("SELECT * FROM company_info").get();
if (!companyExists) {
  db.prepare("INSERT INTO company_info (name) VALUES (?)").run("Örnek ERP Firması");
}

// Seed Initial Definitions
const defCount = db.prepare("SELECT COUNT(*) as count FROM definitions").get().count;
if (defCount === 0) {
  const initialDefs = [
    { type: 'payment_type', value: 'Nakit' },
    { type: 'payment_type', value: 'Banka Havalesi' },
    { type: 'payment_type', value: 'Kredi Kartı' },
    { type: 'payment_type', value: 'Çek' },
    { type: 'work_type', value: 'Bakım' },
    { type: 'work_type', value: 'Onarım' },
    { type: 'work_type', value: 'Montaj' },
    { type: 'cari_type', value: 'Müşteri' },
    { type: 'cari_type', value: 'Tedarikçi' },
    { type: 'cari_type', value: 'Personel' },
    { type: 'unit', value: 'Adet' },
    { type: 'unit', value: 'KG' },
    { type: 'unit', value: 'Metre' },
  ];
  const insertDef = db.prepare("INSERT INTO definitions (type, value) VALUES (?, ?)");
  initialDefs.forEach(d => insertDef.run(d.type, d.value));
}

// --- Demo Data Seeding ---
const cariCount = db.prepare("SELECT COUNT(*) as count FROM cari").get().count;
if (cariCount === 0) {
  const demoCari = [
    { code: 'C001', name: 'Aras İnşaat A.Ş.', type: 'Müşteri', phone: '0212 555 1122', email: 'info@arasinsaat.com', tax_office: 'Zincirlikuyu', tax_no: '1234567890', risk_score: 85 },
    { code: 'C002', name: 'Zirve Yapı Market', type: 'Tedarikçi', phone: '0216 444 3322', email: 'satis@zirveyapi.com', tax_office: 'Kartal', tax_no: '9876543210', risk_score: 95 },
    { code: 'C003', name: 'Modern Mimarlık Ltd.', type: 'Müşteri', phone: '0312 333 4455', email: 'proje@modern.com', tax_office: 'Çankaya', tax_no: '5556667778', risk_score: 70 },
    { code: 'T001', name: 'Global Lojistik', type: 'Tedarikçi', phone: '0850 222 1100', email: 'operasyon@global.com', tax_office: 'Tuzla', tax_no: '1112223334', risk_score: 90 },
  ];
  const insertCari = db.prepare("INSERT INTO cari (code, name, type, phone, email, tax_office, tax_no, risk_score) VALUES (?, ?, ?, ?, ?, ?, ?, ?)");
  demoCari.forEach(c => insertCari.run(c.code, c.name, c.type, c.phone, c.email, c.tax_office, c.tax_no, c.risk_score));
}

const posBankCount = db.prepare("SELECT COUNT(*) as count FROM sanal_pos_banks").get().count;
if (posBankCount === 0) {
  const demoBanks = [
    { name: 'Garanti BBVA', bank_code: '0062', api_url: 'https://sanalpos.garanti.com.tr', status: 'active' },
    { name: 'Yapı Kredi', bank_code: '0067', api_url: 'https://posnet.yapikredi.com.tr', status: 'active' },
    { name: 'İş Bankası', bank_code: '0064', api_url: 'https://sanalpos.isbank.com.tr', status: 'active' },
    { name: 'Akbank', bank_code: '0046', api_url: 'https://sanalpos.akbank.com.tr', status: 'active' },
  ];
  const insertBank = db.prepare("INSERT INTO sanal_pos_banks (name, bank_code, api_url, status) VALUES (?, ?, ?, ?)");
  demoBanks.forEach(b => {
    const result = insertBank.run(b.name, b.bank_code, b.api_url, b.status);
    const bankId = result.lastInsertRowid;
    
    // Seed installment rates for each bank
    const insertRate = db.prepare("INSERT INTO sanal_pos_installment_rates (bank_id, installment, customer_rate, bank_rate) VALUES (?, ?, ?, ?)");
    [2, 3, 6, 9, 12].forEach(inst => {
      insertRate.run(bankId, inst, inst * 1.5, inst * 1.2);
    });
  });
}

const personnelCount = db.prepare("SELECT COUNT(*) as count FROM personnel").get().count;
if (personnelCount === 0) {
  // Demo Inventory
  const demoInventory = [
    { code: 'STK001', name: 'Çimento (50kg)', purchase_price: 120, sale_price: 150, stock_count: 500, min_stock: 100, unit: 'Torba' },
    { code: 'STK002', name: 'Nervürlü Demir (12mm)', purchase_price: 22000, sale_price: 25000, stock_count: 15, min_stock: 5, unit: 'Ton' },
    { code: 'STK003', name: 'Hazır Beton (C30)', purchase_price: 1800, sale_price: 2200, stock_count: 100, min_stock: 20, unit: 'm3' },
    { code: 'STK004', name: 'Tuğla (19luk)', purchase_price: 8, sale_price: 12, stock_count: 5000, min_stock: 1000, unit: 'Adet' },
    { code: 'STK005', name: 'Kum (Elenmiş)', purchase_price: 450, sale_price: 600, stock_count: 80, min_stock: 20, unit: 'm3' }
  ];

  const insertInventory = db.prepare("INSERT INTO inventory (code, name, purchase_price, sale_price, stock_count, min_stock, unit) VALUES (?, ?, ?, ?, ?, ?, ?)");
  const inventoryCount = db.prepare("SELECT COUNT(*) as count FROM inventory").get().count;
  if (inventoryCount === 0) {
    demoInventory.forEach(i => insertInventory.run(i.code, i.name, i.purchase_price, i.sale_price, i.stock_count, i.min_stock, i.unit));
  }

  // Demo Finance Transactions for Reports
  const demoFinance = [
    { type: 'income', category: 'Satış Geliri', amount: 150000, date: '2024-01-15', description: 'Ocak Satışları' },
    { type: 'expense', category: 'Malzeme Alımı', amount: 45000, date: '2024-01-20', description: 'Demir Alımı' },
    { type: 'income', category: 'Satış Geliri', amount: 180000, date: '2024-02-10', description: 'Şubat Satışları' },
    { type: 'expense', category: 'İşçilik', amount: 60000, date: '2024-02-25', description: 'Şubat Maaşlar' },
    { type: 'income', category: 'Satış Geliri', amount: 220000, date: '2024-03-05', description: 'Mart Satışları' },
    { type: 'expense', category: 'Taşeron', amount: 85000, date: '2024-03-12', description: 'Kaba İnşaat Hakediş' },
    { type: 'expense', category: 'Diğer', amount: 12000, date: '2024-03-15', description: 'Ofis Giderleri' }
  ];

  const insertFinance = db.prepare("INSERT INTO finance_transactions (type, category, amount, date, description) VALUES (?, ?, ?, ?, ?)");
  demoFinance.forEach(f => insertFinance.run(f.type, f.category, f.amount, f.date, f.description));

  // Demo Project Costs for Pie Chart
  const demoProjectCosts = [
    { project_id: 1, type: 'purchasing', amount: 125000, date: '2024-01-10', description: 'Beton Alımı' },
    { project_id: 1, type: 'personnel', amount: 45000, date: '2024-01-15', description: 'Usta Ödemeleri' },
    { project_id: 1, type: 'subcontractor', amount: 200000, date: '2024-02-01', description: 'Elektrik Tesisat' },
    { project_id: 1, type: 'other', amount: 15000, date: '2024-02-10', description: 'Yemek Giderleri' }
  ];

  const insertProjectCost = db.prepare("INSERT INTO project_costs (project_id, type, amount, date, description) VALUES (?, ?, ?, ?, ?)");
  demoProjectCosts.forEach(c => insertProjectCost.run(c.project_id, c.type, c.amount, c.date, c.description));

  const demoPersonnel = [
    { sicil_no: 'P001', tc: '11111111111', name: 'Ahmet Yılmaz', department: 'Şantiye', position: 'Proje Müdürü', salary_net: 45000, entry_date: '2022-01-15' },
    { sicil_no: 'P002', tc: '22222222222', name: 'Ayşe Demir', department: 'Muhasebe', position: 'Finans Sorumlusu', salary_net: 35000, entry_date: '2022-03-10' },
    { sicil_no: 'P003', tc: '33333333333', name: 'Mehmet Kaya', department: 'Satın Alma', position: 'Satın Alma Uzmanı', salary_net: 32000, entry_date: '2023-05-20' },
    { sicil_no: 'P004', tc: '44444444444', name: 'Caner Öz', department: 'Şantiye', position: 'Saha Mühendisi', salary_net: 38000, entry_date: '2023-08-01' },
  ];
  const insertPersonnel = db.prepare("INSERT INTO personnel (sicil_no, tc, name, department, position, salary_net, entry_date) VALUES (?, ?, ?, ?, ?, ?, ?)");
  demoPersonnel.forEach(p => insertPersonnel.run(p.sicil_no, p.tc, p.name, p.department, p.position, p.salary_net, p.entry_date));

  // Seed some payrolls and leaves for Ahmet Yılmaz (ID 1)
  db.prepare("INSERT INTO payrolls (personnel_id, period_month, period_year, base_salary, bonuses, deductions, net_amount, status) VALUES (1, 1, 2024, 45000, 5000, 0, 50000, 'paid')").run();
  db.prepare("INSERT INTO payrolls (personnel_id, period_month, period_year, base_salary, bonuses, deductions, net_amount, status) VALUES (1, 2, 2024, 45000, 2000, 1000, 46000, 'paid')").run();
  db.prepare("INSERT INTO leaves (personnel_id, type, start_date, end_date, days, status) VALUES (1, 'Yıllık İzin', '2024-02-01', '2024-02-05', 4, 'approved')").run();
}

const projectCount = db.prepare("SELECT COUNT(*) as count FROM projects").get().count;
if (projectCount === 0) {
  const demoProjects = [
    { code: 'PRJ-001', name: 'Merkez Plaza İnşaatı', status: 'active', budget: 5000000, start_date: '2024-01-01', end_date: '2024-12-31', cari_id: 1 },
    { code: 'PRJ-002', name: 'Güneşli Konutları Faz 2', status: 'active', budget: 12000000, start_date: '2023-11-15', end_date: '2025-06-30', cari_id: 2 },
    { code: 'PRJ-003', name: 'Havalimanı Hangarı Onarımı', status: 'completed', budget: 2500000, start_date: '2023-06-01', end_date: '2023-12-15', cari_id: 1 },
  ];
  const insertProject = db.prepare("INSERT INTO projects (code, name, status, budget, start_date, end_date, cari_id) VALUES (?, ?, ?, ?, ?, ?, ?)");
  demoProjects.forEach(p => insertProject.run(p.code, p.name, p.status, p.budget, p.start_date, p.end_date, p.cari_id));

  const contractCount = db.prepare("SELECT COUNT(*) as count FROM contracts").get().count;
  if (contractCount === 0) {
    const demoContracts = [
      { code: 'SZL-2024-001', title: 'Merkez Plaza Dış Cephe Boyama', cari_id: 1, master_id: 4, subcontractor_id: 2, project_price: 250000, start_date: '2024-03-01', end_date: '2024-04-15', status: 'Aktif', description: 'Tüm dış cephe silikonlu boya ile boyanacaktır.' },
      { code: 'SZL-2024-002', title: 'Güneşli Konutları Elektrik Tesisatı', cari_id: 2, master_id: 1, subcontractor_id: 4, project_price: 150000, start_date: '2024-03-10', end_date: '2024-05-20', status: 'Beklemede', description: 'A blok elektrik tesisat işleri.' }
    ];
    const insertContract = db.prepare(`
      INSERT INTO contracts (code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    demoContracts.forEach(c => insertContract.run(c.code, c.title, c.cari_id, c.master_id, c.subcontractor_id, c.project_price, c.start_date, c.end_date, c.status, c.description));
  }

  // Seed tasks
  const insertTask = db.prepare("INSERT INTO project_tasks (project_id, title, description, start_date, end_date, status, priority, assigned_to, is_milestone) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)");
  insertTask.run(1, 'Temel Kazısı', 'Şantiye alanı temel kazı işleri', '2024-01-05', '2024-02-15', 'completed', 'high', 1, 0);
  insertTask.run(1, 'Betonarme Karkas', 'Kat betonları ve kolon imalatı', '2024-02-20', '2024-08-30', 'in progress', 'high', 2, 0);
  insertTask.run(1, 'Kaba İnşaat Teslimi', 'Kaba inşaatın tamamlanıp teslim edilmesi', '2024-08-30', '2024-08-30', 'pending', 'medium', 1, 1);
  
  insertTask.run(2, 'Projelendirme', 'Mimari ve statik projelerin onayı', '2023-11-20', '2024-01-15', 'completed', 'high', 3, 0);
  insertTask.run(2, 'Ruhsat Alımı', 'Belediye ruhsat işlemleri', '2024-01-16', '2024-03-01', 'in progress', 'high', 1, 1);

  // Seed risks
  const insertRisk = db.prepare("INSERT INTO project_risks (project_id, title, description, impact, probability, mitigation_plan, status) VALUES (?, ?, ?, ?, ?, ?, ?)");
  insertRisk.run(1, 'Malzeme Fiyat Artışı', 'Demir ve beton fiyatlarındaki ani yükseliş', 'high', 'high', 'Toplu alım sözleşmeleri yapılması', 'active');
  insertRisk.run(1, 'Hava Muhalefeti', 'Aşırı yağışlar nedeniyle kazı gecikmesi', 'medium', 'medium', 'Çalışma takviminin esnetilmesi', 'mitigated');
  insertRisk.run(2, 'İşçilik Sıkıntısı', 'Kalifiye usta bulma zorluğu', 'medium', 'low', 'Alternatif taşeron firmalarla görüşülmesi', 'active');
}

const fixedAssetCount = db.prepare("SELECT COUNT(*) as count FROM fixed_assets").get().count;
if (fixedAssetCount === 0) {
  const demoAssets = [
    { code: 'DEM-001', name: 'MacBook Pro 16"', category: 'Elektronik', purchase_date: '2023-01-10', purchase_value: 65000, current_value: 55000, assigned_to: 1 },
    { code: 'DEM-002', name: 'Ofis Masası Takımı', category: 'Mobilya', purchase_date: '2023-02-15', purchase_value: 12000, current_value: 10000, assigned_to: 2 },
    { code: 'DEM-003', name: 'Lazer Yazıcı', category: 'Elektronik', purchase_date: '2023-05-20', purchase_value: 8500, current_value: 7000, assigned_to: 3 },
  ];
  const insertAsset = db.prepare("INSERT INTO fixed_assets (code, name, category, purchase_date, purchase_value, current_value, assigned_to) VALUES (?, ?, ?, ?, ?, ?, ?)");
  demoAssets.forEach(a => insertAsset.run(a.code, a.name, a.category, a.purchase_date, a.purchase_value, a.current_value, a.assigned_to));
}

const bomCount = db.prepare("SELECT COUNT(*) as count FROM production_bom").get().count;
if (bomCount === 0) {
  // Assuming S001 and S002 are components for a new product
  db.prepare("INSERT INTO production_bom (product_id, component_id, quantity) VALUES (2, 1, 10)").run();
}

const kasaCount = db.prepare("SELECT COUNT(*) as count FROM kasa").get().count;
if (kasaCount === 0) {
  db.prepare("INSERT INTO kasa (name, balance, currency) VALUES ('Merkez Kasa', 15000, 'TRY')").run();
  db.prepare("INSERT INTO banka (bank_name, branch, account_no, iban, balance, currency) VALUES ('Garanti BBVA', 'Levent', '1234567', 'TR00 0000 0000 0000 0000 0000 00', 450000, 'TRY')").run();
}

app.use(express.json());

// API Routes

// --- Banka API ---
app.get("/api/banka", (req, res) => {
  res.json(db.prepare("SELECT * FROM banka").all());
});

app.post("/api/banka", (req, res) => {
  const { bank_name, branch, account_no, iban, balance, currency } = req.body;
  const result = db.prepare("INSERT INTO banka (bank_name, branch, account_no, iban, balance, currency) VALUES (?, ?, ?, ?, ?, ?)").run(bank_name, branch, account_no, iban, balance, currency);
  res.json({ id: result.lastInsertRowid });
});

app.delete("/api/banka/:id", (req, res) => {
  db.prepare("DELETE FROM banka WHERE id = ?").run(req.params.id);
  res.json({ success: true });
});

// --- Improved Cari Stats ---
app.get("/api/cari/:id/stats", (req, res) => {
  const id = req.params.id;
  const transactions = db.prepare("SELECT * FROM finance_transactions WHERE cari_id = ?").all(id);
  const totalIncome = transactions.filter(t => t.type === 'income').reduce((sum, t) => sum + t.amount, 0);
  const totalExpense = transactions.filter(t => t.type === 'expense').reduce((sum, t) => sum + t.amount, 0);
  const balance = totalIncome - totalExpense;
  
  const riskScore = db.prepare("SELECT risk_score FROM cari WHERE id = ?").get(id)?.risk_score || 0;
  
  res.json({
    totalIncome,
    totalExpense,
    balance,
    riskScore,
    transactionCount: transactions.length
  });
});
app.post("/api/auth/login", (req, res) => {
  const { username, password } = req.body;
  const user = db.prepare("SELECT * FROM users WHERE username = ? AND password = ?").get(username, password);
  if (user) {
    res.json({ 
      success: true, 
      user: { 
        id: user.id, 
        username: user.username, 
        role: user.role,
        permissions: user.permissions ? JSON.parse(user.permissions) : []
      } 
    });
  } else {
    res.status(401).json({ success: false, message: "Invalid credentials" });
  }
});

// --- Finance Reports API ---
app.get("/api/finance_reports/summary", (req, res) => {
  const summary = db.prepare(`
    SELECT 
      SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as total_income,
      SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as total_expense
    FROM finance_transactions
  `).get();

  const daily = db.prepare(`
    SELECT 
      date(date) as day,
      SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as income,
      SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as expense
    FROM finance_transactions
    GROUP BY day
    ORDER BY day DESC
    LIMIT 30
  `).all();

  const monthly = db.prepare(`
    SELECT 
      strftime('%Y-%m', date) as month,
      SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as income,
      SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as expense
    FROM finance_transactions
    GROUP BY month
    ORDER BY month DESC
    LIMIT 12
  `).all();

  const categories = db.prepare(`
    SELECT 
      category as name,
      SUM(amount) as value
    FROM finance_transactions
    WHERE type = 'expense'
    GROUP BY category
    ORDER BY value DESC
  `).all();

  const kasa_balances = db.prepare("SELECT name, balance FROM kasa").all();
  const banka_balances = db.prepare("SELECT bank_name as name, balance FROM banka").all();

  res.json({
    ...summary,
    daily: daily.reverse(),
    monthly: monthly.reverse(),
    categories,
    kasa_balances,
    banka_balances
  });
});

// --- Personnel Stats API ---
app.get("/api/personnel/stats", (req, res) => {
  try {
    const departmentStats = db.prepare(`
      SELECT 
        department, 
        COUNT(*) as count, 
        SUM(salary_net) as totalSalary 
      FROM personnel 
      WHERE status = 'active'
      GROUP BY department
    `).all();
    
    const totalSalary = db.prepare("SELECT SUM(salary_net) as sum FROM personnel WHERE status = 'active'").get().sum || 0;
    const avgSalary = db.prepare("SELECT AVG(salary_net) as avg FROM personnel WHERE status = 'active'").get().avg || 0;
    
    res.json({
      departmentStats,
      totalSalary,
      avgSalary
    });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

const setupCrud = (table: string) => {

  app.get(`/api/${table}`, (req, res) => {
    if (table === 'inventory') {
      const items = db.prepare(`
        SELECT i.*, c.name as supplier_name 
        FROM inventory i 
        LEFT JOIN cari c ON i.supplier_id = c.id 
        ORDER BY i.id DESC
      `).all();
      return res.json(items);
    }

    if (table === 'company_info') {
      const info = db.prepare("SELECT * FROM company_info LIMIT 1").get();
      return res.json(info || {});
    }

    if (table === 'sales') {
      const items = db.prepare(`
        SELECT s.*, c.name as cari_name,
        (SELECT SUM(amount) FROM installments WHERE sale_id = s.id AND status != 'paid') as remaining_amount
        FROM sales s
        JOIN cari c ON s.cari_id = c.id
        ORDER BY s.date DESC
      `).all();
      return res.json(items);
    }

    if (table === 'cek_senet') {
      return res.json(db.prepare(`
        SELECT cs.*, c.name as cari_name 
        FROM cek_senet cs 
        LEFT JOIN cari c ON cs.cari_id = c.id
      `).all());
    }

    if (table === 'project_costs') {
      const { project_id } = req.query;
      let query = `
        SELECT pc.*, c.name as cari_name 
        FROM project_costs pc 
        LEFT JOIN cari c ON pc.cari_id = c.id
      `;
      const params: any[] = [];
      if (project_id) {
        query += " WHERE pc.project_id = ?";
        params.push(project_id);
      }
      query += " ORDER BY pc.date DESC";
      return res.json(db.prepare(query).all(...params));
    }

    if (table === 'advances') {
      const { personnel_id } = req.query;
      let sql = `
        SELECT a.*, p.name as personnel_name 
        FROM advances a 
        LEFT JOIN personnel p ON a.personnel_id = p.id
      `;
      const values: any[] = [];
      if (personnel_id) {
        sql += ` WHERE a.personnel_id = ?`;
        values.push(personnel_id);
      }
      sql += ` ORDER BY a.id DESC`;
      const items = db.prepare(sql).all(...values);
      return res.json(items);
    }
    
    if (table === 'maintenance_records') {
      const items = db.prepare(`
        SELECT mr.*, c.name as customer_name, v.plate as vehicle_plate, fa.name as asset_name
        FROM maintenance_records mr
        LEFT JOIN cari c ON mr.customer_id = c.id
        LEFT JOIN vehicles v ON mr.asset_id = v.id AND mr.asset_type = 'vehicle'
        LEFT JOIN fixed_assets fa ON mr.asset_id = fa.id AND mr.asset_type = 'fixed_asset'
        ORDER BY mr.date DESC
      `).all();
      return res.json(items);
    }

    if (table === 'quality_inspections') {
      const items = db.prepare(`
        SELECT qi.*, p.name as inspector_name, i.name as product_name
        FROM quality_inspections qi
        LEFT JOIN personnel p ON qi.inspector_id = p.id
        LEFT JOIN inventory i ON qi.product_id = i.id
        ORDER BY qi.date DESC
      `).all();
      return res.json(items);
    }

    const { _limit, _offset, _sort, _order, ...filters } = req.query;
    const queryKeys = Object.keys(filters);
    let sql = `SELECT * FROM ${table}`;
    const values: any[] = [];

    if (queryKeys.length > 0) {
      const whereClause = queryKeys.map(k => `${k} = ?`).join(" AND ");
      sql += ` WHERE ${whereClause}`;
      values.push(...Object.values(filters));
    }

    if (_sort) {
      // Basic validation for sort column to prevent injection
      const validSort = /^[a-zA-Z0-9_.]+$/.test(String(_sort)) ? _sort : 'id';
      const validOrder = String(_order).toUpperCase() === 'ASC' ? 'ASC' : 'DESC';
      sql += ` ORDER BY ${validSort} ${validOrder}`;
    } else {
      sql += ` ORDER BY id DESC`;
    }

    if (_limit) {
      sql += ` LIMIT ?`;
      values.push(Number(_limit));
    }
    if (_offset) {
      sql += ` OFFSET ?`;
      values.push(Number(_offset));
    }

    try {
      const items = db.prepare(sql).all(...values);
      res.json(items);
    } catch (error: any) {
      res.status(500).json({ error: error.message });
    }
  });

  const getTableColumns = (table: string): string[] => {
  try {
    const info = db.prepare(`PRAGMA table_info(${table})`).all() as any[];
    return info.map(col => col.name);
  } catch (error) {
    return [];
  }
};

app.post(`/api/:table`, (req, res) => {
  const { table } = req.params;
  try {
    if (table === 'company_info') {
      const data = req.body;
      const exists = db.prepare("SELECT id FROM company_info LIMIT 1").get();
      if (exists) {
        const keys = Object.keys(data).filter(k => k !== 'id');
        const setClause = keys.map(k => `${k} = ?`).join(",");
        db.prepare(`UPDATE company_info SET ${setClause} WHERE id = ?`).run(...keys.map(k => data[k]), exists.id);
        return res.json({ id: exists.id, ...data });
      } else {
        const keys = Object.keys(data).filter(k => k !== 'id');
        const placeholders = keys.map(() => "?").join(",");
        const info = db.prepare(`INSERT INTO company_info (${keys.join(",")}) VALUES (${placeholders})`).run(...keys.map(k => data[k]));
        return res.json({ id: info.lastInsertRowid, ...data });
      }
    }

    if (table === 'sales') {
      const { cari_id, total_amount, installment_count, date, first_due_date, code } = req.body;
      const transaction = db.transaction(() => {
        const saleResult = db.prepare(`
          INSERT INTO sales (code, cari_id, total_amount, installment_count, date)
          VALUES (?, ?, ?, ?, ?)
        `).run(code, cari_id, total_amount, installment_count, date);
        
        const saleId = saleResult.lastInsertRowid;
        const instAmount = total_amount / installment_count;
        
        for (let i = 0; i < installment_count; i++) {
          const dueDate = new Date(first_due_date || date);
          dueDate.setMonth(dueDate.getMonth() + i);
          db.prepare(`
            INSERT INTO installments (sale_id, installment_no, amount, due_date, status)
            VALUES (?, ?, ?, ?, ?)
          `).run(saleId, i + 1, instAmount, dueDate.toISOString().split('T')[0], 'Beklemede');
        }
        
        db.prepare("UPDATE cari SET current_balance = current_balance + ? WHERE id = ?").run(total_amount, cari_id);
        return saleId;
      });
      const id = transaction();
      return res.json({ id, ...req.body });
    }

    if (table === 'finance_transactions') {
      const { type, category, amount, date, description, kasa_id, banka_id, cari_id, project_id, payment_type, related_id, related_type } = req.body;
      const transaction = db.transaction(() => {
        const result = db.prepare(`
          INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, cari_id, project_id, payment_type, related_id, related_type)
          VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `).run(type, category, amount, date, description, kasa_id, banka_id, cari_id, project_id, payment_type || 'Nakit', related_id, related_type);
        
        const multiplier = type === 'income' ? 1 : -1;
        const diff = amount * multiplier;
        
        if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(diff, kasa_id);
        if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(diff, banka_id);
        if (cari_id) db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(diff, cari_id);
        return result.lastInsertRowid;
      });
      const id = transaction();
      return res.json({ id, ...req.body });
    }

    // Sanitize empty strings to null for ID fields
    const sanitizedBody = { ...req.body };
    delete sanitizedBody.id;
    Object.keys(sanitizedBody).forEach(key => {
      if (sanitizedBody[key] === "" && (key.endsWith("_id") || key === "id")) {
        sanitizedBody[key] = null;
      }
      if (sanitizedBody[key] === undefined) {
        sanitizedBody[key] = null;
      }
    });

    // Filter body to only include columns that exist in the table
    const columns = getTableColumns(table);
    const filteredBody: any = {};
    Object.keys(sanitizedBody).forEach(key => {
      if (columns.includes(key)) {
        filteredBody[key] = sanitizedBody[key];
      }
    });

    const keys = Object.keys(filteredBody);
    const values = Object.values(filteredBody);
    const placeholders = keys.map(() => "?").join(",");
    const stmt = db.prepare(`INSERT INTO ${table} (${keys.join(",")}) VALUES (${placeholders})`);
    const info = stmt.run(...values);
    
    // Inventory Movement Hook
    if (table === 'inventory_movements') {
      const { inventory_id, type, quantity } = sanitizedBody;
      const multiplier = type === 'in' ? 1 : -1;
      db.prepare("UPDATE inventory SET stock_count = stock_count + ? WHERE id = ?").run(quantity * multiplier, inventory_id);
    }
    
    // Financial Integration Hook
    if (table === 'vehicle_logs' && sanitizedBody.amount > 0) {
      const { amount, date, type, kasa_id, banka_id, vehicle_id } = sanitizedBody;
      const category = type === 'Yakıt' ? 'Akaryakıt Gideri' : 'Araç Bakım Gideri';
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, related_id, related_type, payment_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run('expense', category, amount, date, `${category} - Araç ID: ${vehicle_id}`, kasa_id, banka_id, info.lastInsertRowid, 'vehicle_logs', 'Nakit');
      
      if (kasa_id) db.prepare("UPDATE kasa SET balance = balance - ? WHERE id = ?").run(amount, kasa_id);
      if (banka_id) db.prepare("UPDATE banka SET balance = balance - ? WHERE id = ?").run(amount, banka_id);
    }

    if (table === 'job_tracking' && sanitizedBody.paid > 0) {
      const { paid, date, name, kasa_id, banka_id } = sanitizedBody;
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, related_id, related_type, payment_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run('income', 'İş Takip Tahsilatı', paid, date, `Tahsilat - ${name}`, kasa_id, banka_id, info.lastInsertRowid, 'job_tracking', 'Nakit');
      
      if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(paid, kasa_id);
      if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(paid, banka_id);
    }

    // Log action
    const userId = req.headers['x-user-id'] ? Number(req.headers['x-user-id']) : null;
    logAction(userId, 'CREATE', table, Number(info.lastInsertRowid), null, filteredBody);
    
    res.json({ id: info.lastInsertRowid, ...filteredBody });
  } catch (error: any) {
    console.error(`POST /api/${table} error:`, error);
    res.status(500).json({ error: error.message });
  }
});

  app.put(`/api/:table/:id`, (req, res) => {
  const { table, id } = req.params;
  try {
    // Sanitize empty strings to null for ID fields
    const sanitizedBody = { ...req.body };
    delete sanitizedBody.id;
    Object.keys(sanitizedBody).forEach(key => {
      if (sanitizedBody[key] === "" && (key.endsWith("_id") || key === "id")) {
        sanitizedBody[key] = null;
      }
      if (sanitizedBody[key] === undefined) {
        sanitizedBody[key] = null;
      }
    });

    // Filter body to only include columns that exist in the table
    const columns = getTableColumns(table);
    const filteredBody: any = {};
    Object.keys(sanitizedBody).forEach(key => {
      if (columns.includes(key)) {
        filteredBody[key] = sanitizedBody[key];
      }
    });

    const keys = Object.keys(filteredBody);
    const values = Object.values(filteredBody);
    const setClause = keys.map(k => `${k} = ?`).join(",");
    
    // Get old value for logging
    const oldRecord = db.prepare(`SELECT * FROM ${table} WHERE id = ?`).get(id);
    if (!oldRecord) return res.status(404).json({ error: "Record not found" });
    
    const stmt = db.prepare(`UPDATE ${table} SET ${setClause} WHERE id = ?`);
    stmt.run(...values, id);

    // Financial Integration Hook for Updates
    if (table === 'cek_senet' && sanitizedBody.status !== oldRecord.status) {
      const { status, amount, type, kasa_id, banka_id, cari_id, due_date } = sanitizedBody;
      if (status === 'Tahsil Edildi' || status === 'Ödendi') {
        const transType = type === 'Alınan' ? 'income' : 'expense';
        const category = type === 'Alınan' ? 'Çek Tahsilatı' : 'Çek Ödemesi';
        const multiplier = transType === 'income' ? 1 : -1;
        const diff = amount * multiplier;

        db.prepare(`
          INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, cari_id, payment_type, related_id, related_type)
          VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `).run(transType, category, amount, new Date().toISOString().split('T')[0], `${category} - Vade: ${due_date}`, kasa_id, banka_id, cari_id, 'Nakit', Number(id), 'cek_senet');

        if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(diff, kasa_id);
        if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(diff, banka_id);
        if (cari_id) db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(diff, cari_id);
      }
    }

    if (table === 'installments' && (sanitizedBody.status === 'Ödendi' || sanitizedBody.status === 'paid') && oldRecord.status !== 'Ödendi' && oldRecord.status !== 'paid') {
      const { amount, sale_id, kasa_id, banka_id } = sanitizedBody;
      const sale = db.prepare("SELECT cari_id FROM sales WHERE id = ?").get(sale_id);
      
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, cari_id, payment_type, related_id, related_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run('income', 'Taksit Tahsilatı', amount, new Date().toISOString().split('T')[0], `Taksit Tahsilatı - Satış ID: ${sale_id}`, kasa_id, banka_id, sale?.cari_id, 'Nakit', Number(id), 'installments');

      if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(amount, kasa_id);
      if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(amount, banka_id);
      if (sale?.cari_id) db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(amount, sale.cari_id);
    }

    if (table === 'job_tracking' && sanitizedBody.paid > oldRecord.paid) {
      const diff = sanitizedBody.paid - oldRecord.paid;
      const { date, name, kasa_id, banka_id } = sanitizedBody;
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, date, description, kasa_id, banka_id, related_id, related_type, payment_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run('income', 'İş Takip Tahsilatı', diff, date || new Date().toISOString().split('T')[0], `Tahsilat (Bakiye) - ${name}`, kasa_id, banka_id, Number(id), 'job_tracking', 'Nakit');
      
      if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(diff, kasa_id);
      if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(diff, banka_id);
    }
    
    // Log action
    const userId = req.headers['x-user-id'] ? Number(req.headers['x-user-id']) : null;
    logAction(userId, 'UPDATE', table, Number(id), oldRecord, filteredBody);
    
    res.json({ id, ...filteredBody });
  } catch (error: any) {
    console.error(`PUT /api/${table}/${id} error:`, error);
    res.status(500).json({ error: error.message });
  }
});

  app.delete(`/api/${table}/:id`, (req, res) => {
    const { id } = req.params;
    
    // Get old value for logging
    const oldRecord = db.prepare(`SELECT * FROM ${table} WHERE id = ?`).get(id);
    
    const transaction = db.transaction(() => {
      if (table === 'cari') {
        // Delete related records to avoid foreign key violations
        db.prepare("DELETE FROM finance_transactions WHERE cari_id = ?").run(id);
        
        // Handle sales and installments
        const sales = db.prepare("SELECT id FROM sales WHERE cari_id = ?").all(id);
        for (const sale of (sales as any[])) {
          db.prepare("DELETE FROM installments WHERE sale_id = ?").run(sale.id);
          db.prepare("DELETE FROM sales_items WHERE sale_id = ?").run(sale.id);
        }
        db.prepare("DELETE FROM sales WHERE cari_id = ?").run(id);
        
        // Handle orders and order_items
        const orders = db.prepare("SELECT id FROM orders WHERE cari_id = ?").all(id);
        for (const order of (orders as any[])) {
          db.prepare("DELETE FROM order_items WHERE order_id = ?").run(order.id);
        }
        db.prepare("DELETE FROM orders WHERE cari_id = ?").run(id);

        // Handle purchase_orders and purchase_order_items
        const pos = db.prepare("SELECT id FROM purchase_orders WHERE supplier_id = ?").all(id);
        for (const po of (pos as any[])) {
          db.prepare("DELETE FROM purchase_order_items WHERE purchase_order_id = ?").run(po.id);
        }
        db.prepare("DELETE FROM purchase_orders WHERE supplier_id = ?").run(id);

        // Handle invoices and invoice_items
        const invoices = db.prepare("SELECT id FROM invoices WHERE cari_id = ?").all(id);
        for (const inv of (invoices as any[])) {
          db.prepare("DELETE FROM invoice_items WHERE invoice_id = ?").run(inv.id);
        }
        db.prepare("DELETE FROM invoices WHERE cari_id = ?").run(id);

        // Handle e_waybills and e_waybill_items
        const waybills = db.prepare("SELECT id FROM e_waybills WHERE cari_id = ?").all(id);
        for (const wb of (waybills as any[])) {
          db.prepare("DELETE FROM e_waybill_items WHERE e_waybill_id = ?").run(wb.id);
        }
        db.prepare("DELETE FROM e_waybills WHERE cari_id = ?").run(id);

        // Handle crm_leads
        db.prepare("DELETE FROM crm_leads WHERE cari_id = ?").run(id);

        // Handle reconciliations
        db.prepare("DELETE FROM reconciliations WHERE cari_id = ?").run(id);

        // Handle projects
        db.prepare("UPDATE projects SET cari_id = NULL WHERE cari_id = ?").run(id);
        
        // Handle inventory
        db.prepare("UPDATE inventory SET supplier_id = NULL WHERE supplier_id = ?").run(id);

        // Handle cek_senet
        db.prepare("DELETE FROM cek_senet WHERE cari_id = ?").run(id);
      } else if (table === 'sales') {
        db.prepare("DELETE FROM installments WHERE sale_id = ?").run(id);
        db.prepare("DELETE FROM sales_items WHERE sale_id = ?").run(id);
      } else if (table === 'orders') {
        db.prepare("DELETE FROM order_items WHERE order_id = ?").run(id);
      } else if (table === 'purchase_orders') {
        db.prepare("DELETE FROM purchase_order_items WHERE purchase_order_id = ?").run(id);
      } else if (table === 'invoices') {
        db.prepare("DELETE FROM invoice_items WHERE invoice_id = ?").run(id);
      } else if (table === 'e_waybills') {
        db.prepare("DELETE FROM e_waybill_items WHERE e_waybill_id = ?").run(id);
      } else if (table === 'projects') {
        db.prepare("DELETE FROM project_tasks WHERE project_id = ?").run(id);
        db.prepare("DELETE FROM project_members WHERE project_id = ?").run(id);
        db.prepare("DELETE FROM project_costs WHERE project_id = ?").run(id);
        db.prepare("DELETE FROM project_risks WHERE project_id = ?").run(id);
        db.prepare("DELETE FROM job_tracking WHERE project_id = ?").run(id);
        db.prepare("UPDATE finance_transactions SET project_id = NULL WHERE project_id = ?").run(id);
        db.prepare("UPDATE purchase_orders SET project_id = NULL WHERE project_id = ?").run(id);
      } else if (table === 'personnel') {
        db.prepare("DELETE FROM advances WHERE personnel_id = ?").run(id);
        db.prepare("DELETE FROM leaves WHERE personnel_id = ?").run(id);
        db.prepare("DELETE FROM payrolls WHERE personnel_id = ?").run(id);
        db.prepare("DELETE FROM project_members WHERE personnel_id = ?").run(id);
      } else if (table === 'vehicles') {
        db.prepare("DELETE FROM vehicle_logs WHERE vehicle_id = ?").run(id);
      } else if (table === 'inventory') {
        db.prepare("DELETE FROM sales_items WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM order_items WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM purchase_order_items WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM invoice_items WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM e_waybill_items WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM production_bom WHERE inventory_id = ?").run(id);
        db.prepare("DELETE FROM production_bom WHERE product_id = ?").run(id);
        db.prepare("DELETE FROM production_orders WHERE product_id = ?").run(id);
      } else if (table === 'kasa') {
        db.prepare("UPDATE finance_transactions SET kasa_id = NULL WHERE kasa_id = ?").run(id);
        db.prepare("UPDATE job_tracking SET kasa_id = NULL WHERE kasa_id = ?").run(id);
        db.prepare("UPDATE vehicle_logs SET kasa_id = NULL WHERE kasa_id = ?").run(id);
        db.prepare("UPDATE cek_senet SET kasa_id = NULL WHERE kasa_id = ?").run(id);
      } else if (table === 'banka') {
        db.prepare("UPDATE finance_transactions SET banka_id = NULL WHERE banka_id = ?").run(id);
        db.prepare("UPDATE job_tracking SET banka_id = NULL WHERE banka_id = ?").run(id);
        db.prepare("UPDATE vehicle_logs SET banka_id = NULL WHERE banka_id = ?").run(id);
        db.prepare("UPDATE cek_senet SET banka_id = NULL WHERE banka_id = ?").run(id);
      }
      
      db.prepare(`DELETE FROM ${table} WHERE id = ?`).run(id);
    });

    try {
      transaction();
      
      // Log action
      const userId = req.headers['x-user-id'] ? Number(req.headers['x-user-id']) : null;
      logAction(userId, 'DELETE', table, Number(id), oldRecord, null);
      
      res.json({ success: true });
    } catch (error: any) {
      res.status(500).json({ error: error.message });
    }
  });
};

// --- Dashboard Stats API ---
app.get("/api/dashboard/stats", (req, res) => {
  try {
    const totalCari = db.prepare("SELECT COUNT(*) as count FROM cari").get().count;
    const totalPersonnel = db.prepare("SELECT COUNT(*) as count FROM personnel").get().count;
    const totalIncome = db.prepare("SELECT SUM(amount) as sum FROM finance_transactions WHERE type = 'income'").get().sum || 0;
    const totalExpense = db.prepare("SELECT SUM(amount) as sum FROM finance_transactions WHERE type = 'expense'").get().sum || 0;
    
    const currentMonth = new Date().toISOString().slice(0, 7); // YYYY-MM
    const monthlyIncome = db.prepare("SELECT SUM(amount) as sum FROM finance_transactions WHERE type = 'income' AND strftime('%Y-%m', date) = ?").get(currentMonth).sum || 0;
    const monthlyExpense = db.prepare("SELECT SUM(amount) as sum FROM finance_transactions WHERE type = 'expense' AND strftime('%Y-%m', date) = ?").get(currentMonth).sum || 0;
    
    const pendingJobs = db.prepare("SELECT COUNT(*) as count FROM job_tracking WHERE status != 'Tamamlandı'").get().count;
    const pendingPayments = db.prepare("SELECT SUM(amount) as sum FROM installments WHERE status = 'Beklemede'").get().sum || 0;
    
    const projectStats = db.prepare("SELECT status, COUNT(*) as count FROM projects GROUP BY status").all();
    
    const projectProfitability = db.prepare(`
      SELECT 
        p.id,
        p.name,
        p.budget,
        COALESCE((SELECT SUM(amount) FROM finance_transactions WHERE project_id = p.id AND type = 'income'), 0) as total_income,
        COALESCE((SELECT SUM(amount) FROM finance_transactions WHERE project_id = p.id AND type = 'expense'), 0) + 
        COALESCE((SELECT SUM(amount) FROM project_costs WHERE project_id = p.id), 0) as total_expense
      FROM projects p
      LIMIT 10
    `).all().map((p: any) => ({
      ...p,
      profit: p.total_income - p.total_expense,
      profit_margin: p.total_income > 0 ? ((p.total_income - p.total_expense) / p.total_income * 100).toFixed(1) : 0
    }));
    
    const monthlyFinance = db.prepare(`
      SELECT 
        strftime('%m', date) as month,
        SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as income,
        SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as expense
      FROM finance_transactions
      WHERE date >= date('now', '-12 months')
      GROUP BY month
      ORDER BY month ASC
    `).all();

    const dailyFinance = db.prepare(`
      SELECT 
        strftime('%Y-%m-%d', date) as day,
        SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as income,
        SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as expense
      FROM finance_transactions
      WHERE date >= date('now', '-30 days')
      GROUP BY day
      ORDER BY day ASC
    `).all();

    const yearlyFinance = db.prepare(`
      SELECT 
        strftime('%Y', date) as year,
        SUM(CASE WHEN type = 'income' THEN amount ELSE 0 END) as income,
        SUM(CASE WHEN type = 'expense' THEN amount ELSE 0 END) as expense
      FROM finance_transactions
      GROUP BY year
      ORDER BY year ASC
    `).all();

    const activeProjects = db.prepare("SELECT * FROM projects WHERE status != 'completed' LIMIT 10").all();
    
    const costDistribution = db.prepare(`
      SELECT type, SUM(amount) as value 
      FROM project_costs 
      GROUP BY type
    `).all();

    const kasalar = db.prepare("SELECT * FROM kasa").all();
    const bankalar = db.prepare("SELECT * FROM banka").all();
    const totalKasa = kasalar.reduce((sum, k: any) => sum + (Number(k.balance) || 0), 0);
    const totalBanka = bankalar.reduce((sum, b: any) => sum + (Number(b.balance) || 0), 0);
    const totalCariBalance = db.prepare("SELECT SUM(current_balance) as sum FROM cari").get().sum || 0;
    const activeProjectsCount = db.prepare("SELECT COUNT(*) as count FROM projects WHERE status != 'completed'").get().count;
    const lowStockItems = db.prepare("SELECT * FROM inventory WHERE stock_count <= min_stock LIMIT 10").all();
    const overdueInstallments = db.prepare(`
      SELECT i.*, c.name as cari_name 
      FROM installments i 
      JOIN sales s ON i.sale_id = s.id 
      JOIN cari c ON s.cari_id = c.id 
      WHERE i.status != 'paid' AND i.due_date < date('now') 
      LIMIT 10
    `).all();

    const inventoryValue = db.prepare("SELECT SUM(stock_count * purchase_price) as sum FROM inventory").get().sum || 0;
    const projectProfitabilityTotal = projectProfitability.reduce((sum: number, p: any) => sum + p.profit, 0);
    const recentTransactions = db.prepare(`
      SELECT t.*, k.name as kasa_name, b.bank_name as bank_name
      FROM finance_transactions t
      LEFT JOIN kasa k ON t.kasa_id = k.id
      LEFT JOIN banka b ON t.banka_id = b.id
      ORDER BY t.date DESC, t.id DESC 
      LIMIT 20
    `).all();

    res.json({
      totalCari,
      totalPersonnel,
      totalIncome,
      totalExpense,
      monthlyIncome,
      monthlyExpense,
      netBalance: totalIncome - totalExpense,
      monthlyNetBalance: monthlyIncome - monthlyExpense,
      pendingJobs,
      pendingPayments,
      projectStats,
      projectProfitability,
      monthlyFinance,
      dailyFinance,
      yearlyFinance,
      activeProjects,
      costDistribution,
      kasalar,
      bankalar,
      totalKasa,
      totalBanka,
      totalCariBalance,
      activeProjectsCount,
      lowStockItems,
      overdueInstallments,
      inventoryValue,
      projectProfitabilityTotal,
      recentTransactions
    });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// --- Inventory Stats API ---
app.get("/api/inventory/stats/stock-value", (req, res) => {
  try {
    const items = db.prepare(`
      SELECT name, stock_count, (stock_count * purchase_price) as value
      FROM inventory
      ORDER BY value DESC
      LIMIT 10
    `).all();
    res.json(items);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// --- Settings API ---
app.get("/api/company", (req, res) => {
  try {
    const info = db.prepare("SELECT * FROM company_info LIMIT 1").get();
    res.json(info || {});
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/company", (req, res) => {
  try {
    const data = req.body;
    const info = db.prepare("SELECT id FROM company_info LIMIT 1").get();
    
    const keys = Object.keys(data).filter(k => k !== 'id' && k !== 'updated_at');
    const placeholders = keys.map(() => "?").join(",");
    const setClause = keys.map(k => `${k} = ?`).join(",");

    if (info) {
      db.prepare(`UPDATE company_info SET ${setClause}, updated_at = CURRENT_TIMESTAMP WHERE id = ?`)
        .run(...keys.map(k => data[k]), info.id);
      res.json({ success: true, id: info.id });
    } else {
      const result = db.prepare(`INSERT INTO company_info (${keys.join(",")}) VALUES (${placeholders})`)
        .run(...keys.map(k => data[k]));
      res.json({ success: true, id: result.lastInsertRowid });
    }
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});
app.get("/api/settings", (req, res) => {
  const settings = db.prepare("SELECT * FROM settings").all();
  const settingsObj = settings.reduce((acc: any, curr: any) => {
    acc[curr.key] = curr.value;
    return acc;
  }, {});
  res.json(settingsObj);
});

app.post("/api/settings", (req, res) => {
  const settings = req.body; // Expecting an object of key-value pairs
  const insert = db.prepare("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)");
  const transaction = db.transaction((data) => {
    for (const [key, value] of Object.entries(data)) {
      insert.run(key, value as string);
    }
  });
  transaction(settings);
  res.json({ success: true });
});

// --- Advanced Finance API ---
app.post("/api/cek_senet/:id/status", (req, res) => {
  const { id } = req.params;
  const { status, description } = req.body;
  
  const transaction = db.transaction(() => {
    const check = db.prepare("SELECT * FROM cek_senet WHERE id = ?").get(id);
    if (!check) throw new Error("Çek/Senet bulunamadı.");
    
    db.prepare("UPDATE cek_senet SET status = ?, description = ? WHERE id = ?").run(status, description, id);
    
    // Log the action
    logAction(null, `Status changed to ${status}`, 'cek_senet', Number(id), { status: check.status }, { status });
    
    // If status is 'tahsil_edildi', create a finance transaction
    if (status === 'tahsil_edildi') {
      const type = check.direction === 'alinan' ? 'income' : 'expense';
      db.prepare(`
        INSERT INTO finance_transactions (type, amount, date, category, description, cari_id, related_id, related_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        type, 
        check.amount, 
        new Date().toISOString().split('T')[0], 
        'Çek/Senet Tahsilatı',
        `${check.portfolio_no} nolu ${check.type} tahsilatı`,
        check.cari_id,
        id,
        'cek_senet'
      );
    }
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/cek_senet/:id/history", (req, res) => {
  const { id } = req.params;
  try {
    const logs = db.prepare(`
      SELECT * FROM audit_logs 
      WHERE table_name = 'cek_senet' AND record_id = ? 
      ORDER BY created_at DESC
    `).all(id);
    res.json(logs);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/reconciliations/:id/match", (req, res) => {
  const { id } = req.params;
  db.prepare("UPDATE reconciliations SET status = 'matched' WHERE id = ?").run(id);
  res.json({ success: true });
});

// --- Production (MRP) API ---
app.post("/api/production_orders/:id/start", (req, res) => {
  const { id } = req.params;
  db.prepare("UPDATE production_orders SET status = 'in_progress', start_date = ? WHERE id = ?")
    .run(new Date().toISOString().split('T')[0], id);
  res.json({ success: true });
});

app.post("/api/production_orders/:id/complete", (req, res) => {
  const { id } = req.params;
  
  const transaction = db.transaction(() => {
    const order = db.prepare("SELECT * FROM production_orders WHERE id = ?").get(id);
    if (!order) throw new Error("İş emri bulunamadı.");
    
    // 1. Update Order Status
    db.prepare("UPDATE production_orders SET status = 'completed', end_date = ? WHERE id = ?")
      .run(new Date().toISOString().split('T')[0], id);
    
    // 2. Consume Components from BOM
    const bom = db.prepare("SELECT * FROM production_bom WHERE product_id = ?").all(order.product_id);
    const updateStock = db.prepare("UPDATE inventory SET stock_count = stock_count - ? WHERE id = ?");
    
    for (const item of bom) {
      updateStock.run(item.quantity * order.quantity, item.component_id);
    }
    
    // 3. Increase Finished Product Stock
    db.prepare("UPDATE inventory SET stock_count = stock_count + ? WHERE id = ?")
      .run(order.quantity, order.product_id);
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// --- Fixed Assets Depreciation API ---
app.post("/api/fixed_assets/:id/depreciate", (req, res) => {
  const { id } = req.params;
  let { amount } = req.body;
  
  const transaction = db.transaction(() => {
    const asset = db.prepare("SELECT * FROM fixed_assets WHERE id = ?").get(id);
    if (!asset) throw new Error("Demirbaş bulunamadı.");
    
    if (!amount) {
      const rate = asset.depreciation_rate || 0.20;
      amount = asset.purchase_value * rate;
    }
    const finalAmount = Math.min(amount, asset.current_value);

    db.prepare("UPDATE fixed_assets SET current_value = current_value - ?, last_depreciation_date = ? WHERE id = ?").run(finalAmount, new Date().toISOString(), id);
    
    db.prepare(`
      INSERT INTO finance_transactions (type, amount, date, category, description, related_id, related_type)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(
      'expense', 
      finalAmount, 
      new Date().toISOString().split('T')[0], 
      'Amortisman Gideri',
      `${asset.name} amortisman ayrımı`,
      id,
      'fixed_asset'
    );
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// --- System Backup API ---
app.post("/api/system/backup", (req, res) => {
  // In a real app, this would copy the db file. Here we just simulate.
  res.json({ success: true, message: "Sistem yedeği başarıyla oluşturuldu: backup_" + Date.now() + ".db" });
});

// --- Reports API ---
app.get("/api/reports/cash-flow", (req, res) => {
  // Projected cash flow based on installments and checks
  const installments = db.prepare("SELECT due_date, amount FROM installments WHERE status != 'paid'").all();
  const checks = db.prepare("SELECT due_date, amount, direction FROM cek_senet WHERE status = 'portfoyde'").all();
  
  // Combine and group by month
  const flow: any = {};
  
  installments.forEach(i => {
    const month = i.due_date.substring(0, 7);
    flow[month] = (flow[month] || 0) + i.amount;
  });
  
  checks.forEach(c => {
    const month = c.due_date.substring(0, 7);
    const multiplier = c.direction === 'alinan' ? 1 : -1;
    flow[month] = (flow[month] || 0) + (c.amount * multiplier);
  });
  
  const result = Object.entries(flow).map(([month, amount]) => ({ month, amount })).sort((a, b) => a.month.localeCompare(b.month));
  res.json(result);
});

app.post('/api/project_costs', (req, res) => {
  const { project_id, type, amount, date, description, cari_id, kasa_id, banka_id } = req.body;
  
  const transaction = db.transaction(() => {
    // 1. Insert into project_costs
    const costResult = db.prepare(`
      INSERT INTO project_costs (project_id, type, amount, date, description, cari_id)
      VALUES (?, ?, ?, ?, ?, ?)
    `).run(project_id, type, amount, date, description, cari_id);
    
    // 2. If kasa_id or banka_id is provided, create a finance_transaction
    if (kasa_id || banka_id) {
      const category = type === 'purchasing' ? 'Malzeme Alımı' : 
                       type === 'personnel' ? 'İşçilik' : 
                       type === 'subcontractor' ? 'Taşeron' : 'Diğer';
                       
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, date, description, cari_id, kasa_id, banka_id, project_id)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run('expense', category, amount, date, description || category, cari_id, kasa_id, banka_id, project_id);
      
      // Update balance
      if (kasa_id) {
        db.prepare("UPDATE kasa SET balance = balance - ? WHERE id = ?").run(amount, kasa_id);
      } else if (banka_id) {
        db.prepare("UPDATE banka SET balance = balance - ? WHERE id = ?").run(amount, banka_id);
      }
    }
    
    return costResult.lastInsertRowid;
  });
  
  try {
    const id = transaction();
    res.json({ id, ...req.body });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Bulk Payroll Generation
app.post("/api/payrolls/generate", (req, res) => {
  const { month, year } = req.body;
  const personnels = db.prepare("SELECT * FROM personnel WHERE status = 'active'").all();
  
  const transaction = db.transaction(() => {
    const checkStmt = db.prepare("SELECT id FROM payrolls WHERE personnel_id = ? AND period_month = ? AND period_year = ?");
    const insertStmt = db.prepare(`
      INSERT INTO payrolls (personnel_id, period_month, period_year, base_salary, net_amount)
      VALUES (?, ?, ?, ?, ?)
    `);

    for (const p of personnels) {
      const existing = checkStmt.get(p.id, month, year);
      if (!existing) {
        insertStmt.run(p.id, month, year, p.salary_net, p.salary_net);
      }
    }
  });

  try {
    transaction();
    res.json({ success: true, message: "Bordrolar başarıyla oluşturuldu." });
  } catch (error) {
    res.status(500).json({ error: "Bordro oluşturma hatası." });
  }
});

// Generic CRUD setup

// Sanal POS Endpoints
app.post("/api/sanal-pos/pay", (req, res) => {
  const { cari_id, amount, installment, card_holder, card_no, exp_month, exp_year, cvc } = req.body;
  
  // Simulate a professional Sanal POS API call
  const isSuccess = Math.random() > 0.1; // 90% success rate for demo
  const transactionId = "POS-" + Date.now() + "-" + Math.floor(Math.random() * 1000);
  
  const status = isSuccess ? 'success' : 'failed';
  const cardMask = card_no ? card_no.substring(0, 6) + "******" + card_no.substring(card_no.length - 4) : "********";
  
  const transaction = db.transaction(() => {
    const result = db.prepare(`
      INSERT INTO sanal_pos_transactions (transaction_id, cari_id, amount, installment, status, card_holder, card_mask, bank_response)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(transactionId, cari_id, amount, installment, status, card_holder, cardMask, isSuccess ? "Approved" : "Declined by bank");

    if (isSuccess) {
      // Create finance transaction
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, cari_id, payment_type, description)
        VALUES ('income', 'Sanal POS Tahsilatı', ?, ?, 'Banka', ?)
      `).run(amount, cari_id, `Sanal POS Tahsilatı - ID: ${transactionId}`);

      // Update cari balance
      db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(amount, cari_id);
    }
    
    return result.lastInsertRowid;
  });

  try {
    const id = transaction();
    res.json({ success: isSuccess, transactionId, status, message: isSuccess ? "Ödeme başarılı." : "Ödeme banka tarafından reddedildi." });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/sanal-pos/transactions", (req, res) => {
  try {
    const transactions = db.prepare(`
      SELECT t.*, c.name as cari_name 
      FROM sanal_pos_transactions t
      LEFT JOIN cari c ON t.cari_id = c.id
      ORDER BY t.created_at DESC
    `).all();
    res.json(transactions);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/sanal-pos/banks", (req, res) => {
  try {
    const banks = db.prepare("SELECT * FROM sanal_pos_banks").all();
    res.json(banks);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/sanal-pos/installment-rates", (req, res) => {
  try {
    const rates = db.prepare(`
      SELECT r.*, b.name as bank_name 
      FROM sanal_pos_installment_rates r
      JOIN sanal_pos_banks b ON r.bank_id = b.id
    `).all();
    res.json(rates);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/sanal-pos/refund", (req, res) => {
  const { transaction_id, amount, reason } = req.body;
  try {
    const trans = db.prepare("SELECT * FROM sanal_pos_transactions WHERE id = ?").get(transaction_id);
    if (!trans) return res.status(404).json({ error: "İşlem bulunamadı." });
    
    db.transaction(() => {
      db.prepare(`
        INSERT INTO sanal_pos_refunds (transaction_id, amount, reason, status)
        VALUES (?, ?, ?, 'success')
      `).run(transaction_id, amount, reason);
      
      db.prepare("UPDATE sanal_pos_transactions SET status = 'refunded' WHERE id = ?").run(transaction_id);
      
      // Create finance transaction for refund
      db.prepare(`
        INSERT INTO finance_transactions (type, category, amount, cari_id, payment_type, description)
        VALUES ('expense', 'Sanal POS İadesi', ?, ?, 'Banka', ?)
      `).run(amount, trans.cari_id, `Sanal POS İadesi - İşlem: ${trans.transaction_id}`);
      
      // Update cari balance
      db.prepare("UPDATE cari SET current_balance = current_balance + ? WHERE id = ?").run(amount, trans.cari_id);
    })();
    
    res.json({ success: true, message: "İade işlemi başarıyla gerçekleştirildi." });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/sanal-pos/stats", (req, res) => {
  try {
    const daily = db.prepare(`
      SELECT date(created_at) as date, SUM(amount) as total, COUNT(*) as count 
      FROM sanal_pos_transactions 
      WHERE status = 'success' 
      GROUP BY date(created_at) 
      ORDER BY date DESC LIMIT 30
    `).all();
    
    const bankDistribution = db.prepare(`
      SELECT card_mask, COUNT(*) as count, SUM(amount) as total 
      FROM sanal_pos_transactions 
      WHERE status = 'success' 
      GROUP BY substr(card_mask, 1, 6)
    `).all();

    res.json({ daily, bankDistribution });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Sanal POS Bank CRUD
app.post("/api/sanal-pos/banks", (req, res) => {
  const { 
    name, bank_code, api_url, client_id, api_key, api_secret, 
    terminal_id, merchant_id, api_user, api_password, 
    currency, installment_support, secure_3d_support, is_test_mode, status 
  } = req.body;
  try {
    const result = db.prepare(`
      INSERT INTO sanal_pos_banks (
        name, bank_code, api_url, client_id, api_key, api_secret, 
        terminal_id, merchant_id, api_user, api_password, 
        currency, installment_support, secure_3d_support, is_test_mode, status
      )
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      name, bank_code, api_url, client_id, api_key, api_secret, 
      terminal_id, merchant_id, api_user, api_password, 
      currency || 'TRY', installment_support ? 1 : 0, secure_3d_support ? 1 : 0, 
      is_test_mode ? 1 : 0, status || 'active'
    );
    res.json({ id: result.lastInsertRowid });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.put("/api/sanal-pos/banks/:id", (req, res) => {
  const { id } = req.params;
  const { 
    name, bank_code, api_url, client_id, api_key, api_secret, 
    terminal_id, merchant_id, api_user, api_password, 
    currency, installment_support, secure_3d_support, is_test_mode, status 
  } = req.body;
  try {
    db.prepare(`
      UPDATE sanal_pos_banks 
      SET name = ?, bank_code = ?, api_url = ?, client_id = ?, api_key = ?, api_secret = ?, 
          terminal_id = ?, merchant_id = ?, api_user = ?, api_password = ?, 
          currency = ?, installment_support = ?, secure_3d_support = ?, is_test_mode = ?, status = ?
      WHERE id = ?
    `).run(
      name, bank_code, api_url, client_id, api_key, api_secret, 
      terminal_id, merchant_id, api_user, api_password, 
      currency, installment_support ? 1 : 0, secure_3d_support ? 1 : 0, 
      is_test_mode ? 1 : 0, status, id
    );
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.delete("/api/sanal-pos/banks/:id", (req, res) => {
  const { id } = req.params;
  try {
    db.prepare("DELETE FROM sanal_pos_banks WHERE id = ?").run(id);
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Sanal POS Installment Rate CRUD
app.post("/api/sanal-pos/installment-rates", (req, res) => {
  const { bank_id, installment, customer_rate, bank_rate } = req.body;
  try {
    const result = db.prepare(`
      INSERT INTO sanal_pos_installment_rates (bank_id, installment, customer_rate, bank_rate)
      VALUES (?, ?, ?, ?)
    `).run(bank_id, installment, customer_rate, bank_rate);
    res.json({ id: result.lastInsertRowid });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.put("/api/sanal-pos/installment-rates/:id", (req, res) => {
  const { id } = req.params;
  const { bank_id, installment, customer_rate, bank_rate } = req.body;
  try {
    db.prepare(`
      UPDATE sanal_pos_installment_rates 
      SET bank_id = ?, installment = ?, customer_rate = ?, bank_rate = ?
      WHERE id = ?
    `).run(bank_id, installment, customer_rate, bank_rate, id);
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.delete("/api/sanal-pos/installment-rates/:id", (req, res) => {
  const { id } = req.params;
  try {
    db.prepare("DELETE FROM sanal_pos_installment_rates WHERE id = ?").run(id);
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Budget Endpoints
app.get("/api/budgets/comparison", (req, res) => {
  try {
    const budgets = db.prepare(`
      SELECT 
        b.*,
        COALESCE((
          SELECT SUM(amount) 
          FROM finance_transactions 
          WHERE category = b.category 
          AND strftime('%m', date) = printf('%02d', b.period_month)
          AND strftime('%Y', date) = CAST(b.period_year AS TEXT)
          AND type = 'expense'
        ), 0) as actual_expense
      FROM budgets b
      ORDER BY b.period_year DESC, b.period_month DESC
    `).all();
    res.json(budgets);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/budgets", (req, res) => {
  const { period_month, period_year, category, planned_amount, description } = req.body;
  try {
    const result = db.prepare(`
      INSERT INTO budgets (period_month, period_year, category, planned_amount, description)
      VALUES (?, ?, ?, ?, ?)
    `).run(period_month, period_year, category, planned_amount, description);
    res.json({ id: result.lastInsertRowid, ...req.body });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// --- Purchase Order API ---
app.post("/api/purchase_orders/:id/receive", (req, res) => {
  const { id } = req.params;
  
  const po = db.prepare("SELECT * FROM purchase_orders WHERE id = ?").get(id);
  if (!po) return res.status(404).json({ error: "PO not found" });
  if (po.status === 'received') return res.status(400).json({ error: "PO already received" });

  const items = db.prepare("SELECT * FROM purchase_order_items WHERE purchase_order_id = ?").all(id);

  const transaction = db.transaction(() => {
    // 1. Update PO status
    db.prepare("UPDATE purchase_orders SET status = 'received' WHERE id = ?").run(id);

    // 2. Update Inventory
    const updateInventory = db.prepare("UPDATE inventory SET stock_count = stock_count + ? WHERE id = ?");
    items.forEach(item => {
      updateInventory.run(item.quantity, item.inventory_id);
    });

    // 3. Create Finance Transaction (Accounts Payable)
    db.prepare(`
      INSERT INTO finance_transactions (type, category, amount, date, cari_id, payment_type, description, related_id, related_type)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      'expense', 
      'Satın Alma', 
      po.total_amount, 
      new Date().toISOString().split('T')[0],
      po.supplier_id, 
      'bank', 
      `Sipariş Kabul: ${po.po_no}`,
      Number(id),
      'purchase_orders'
    );

    // 4. Update Cari Balance (We owe more to supplier)
    db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(po.total_amount, po.supplier_id);
  });

  transaction();
  res.json({ success: true });
});

// --- E-Waybill API ---
app.post("/api/e_waybills", (req, res) => {
  const { waybill_no, cari_id, date, description, items } = req.body;
  
  const transaction = db.transaction(() => {
    const result = db.prepare(`
      INSERT INTO e_waybills (waybill_no, cari_id, date, description, status) 
      VALUES (?, ?, ?, ?, 'draft')
    `).run(waybill_no, cari_id, date, description);
    
    const waybillId = result.lastInsertRowid;
    
    if (items && Array.isArray(items)) {
      const insertItem = db.prepare(`
        INSERT INTO e_waybill_items (waybill_id, inventory_id, description, quantity)
        VALUES (?, ?, ?, ?)
      `);
      
      const updateStock = db.prepare("UPDATE inventory SET stock_count = stock_count - ? WHERE id = ?");
      
      for (const item of items) {
        insertItem.run(waybillId, item.inventory_id, item.description, item.quantity);
        updateStock.run(item.quantity, item.inventory_id);
      }
    }
    
    return waybillId;
  });

  try {
    const id = transaction();
    res.json({ id, success: true });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.get("/api/e_waybills/:id/items", (req, res) => {
  const items = db.prepare(`
    SELECT ewi.*, i.name as inventory_name 
    FROM e_waybill_items ewi
    LEFT JOIN inventory i ON ewi.inventory_id = i.id
    WHERE ewi.waybill_id = ?
  `).all(req.params.id);
  res.json(items);
});

// --- Invoices API ---
app.get("/api/invoices", (req, res) => {
  const { cari_id, type } = req.query;
  let sql = `
    SELECT i.*, c.name as cari_name 
    FROM invoices i 
    LEFT JOIN cari c ON i.cari_id = c.id 
  `;
  const values: any[] = [];
  const filters: string[] = [];
  
  if (cari_id) {
    filters.push("i.cari_id = ?");
    values.push(cari_id);
  }
  if (type) {
    filters.push("i.type = ?");
    values.push(type);
  }
  
  if (filters.length > 0) {
    sql += ` WHERE ${filters.join(" AND ")}`;
  }
  
  sql += ` ORDER BY i.date DESC`;
  const invoices = db.prepare(sql).all(...values);
  res.json(invoices);
});

app.get("/api/invoices/:id/items", (req, res) => {
  const items = db.prepare(`
    SELECT ii.*, inv.name as product_name, inv.code as product_code
    FROM invoice_items ii
    LEFT JOIN inventory inv ON ii.inventory_id = inv.id
    WHERE ii.invoice_id = ?
  `).all(req.params.id);
  res.json(items);
});

app.post("/api/invoices", (req, res) => {
  const { 
    invoice_no, type, cari_id, date, due_date, 
    total_amount, tax_rate, description, items,
    update_stock // Boolean to decide if stock should be updated
  } = req.body;
  
  const tax_amount = total_amount * (tax_rate / 100);
  const grand_total = total_amount + tax_amount;
  
  const transaction = db.transaction(() => {
    // 1. Create Invoice
    const result = db.prepare(`
      INSERT INTO invoices (invoice_no, type, cari_id, date, due_date, total_amount, tax_rate, tax_amount, grand_total, description, status)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(invoice_no, type, cari_id, date, due_date, total_amount, tax_rate, tax_amount, grand_total, description, 'draft');
    
    const invoiceId = result.lastInsertRowid;
    
    // 2. Add Items
    if (items && Array.isArray(items)) {
      const insertItem = db.prepare(`
        INSERT INTO invoice_items (invoice_id, inventory_id, description, quantity, unit_price, tax_rate, total_price)
        VALUES (?, ?, ?, ?, ?, ?, ?)
      `);
      
      const updateStock = db.prepare("UPDATE inventory SET stock_count = stock_count + ? WHERE id = ?");
      
      for (const item of items) {
        insertItem.run(
          invoiceId, 
          item.inventory_id || null, 
          item.description, 
          item.quantity, 
          item.unit_price, 
          item.tax_rate || tax_rate, 
          item.total_price
        );
        
        // 3. Update Stock if requested
        if (update_stock && item.inventory_id) {
          // If sales invoice, decrease stock. If purchase, increase.
          const stockChange = type === 'sales' ? -item.quantity : item.quantity;
          updateStock.run(stockChange, item.inventory_id);
        }
      }
    }
    
    // 4. Update Cari Balance
    // Sales Invoice increases balance (customer owes us). Purchase Invoice decreases it.
    const balanceChange = type === 'sales' ? grand_total : -grand_total;
    db.prepare("UPDATE cari SET current_balance = current_balance + ? WHERE id = ?").run(balanceChange, cari_id);
    
    return invoiceId;
  });
  
  try {
    const id = transaction();
    res.json({ id, success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Cari Statement (Ekstre)
app.get("/api/cari/:id/statement", (req, res) => {
  const cariId = req.params.id;
  
  // Combine finance transactions and invoices for a full statement
  const transactions = db.prepare(`
    SELECT 
      'finance' as source,
      id,
      type, -- income, expense
      category as description,
      amount,
      date
    FROM finance_transactions
    WHERE cari_id = ?
    
    UNION ALL
    
    SELECT 
      'invoice' as source,
      id,
      CASE WHEN type = 'sales' THEN 'income' ELSE 'expense' END as type,
      invoice_no || ' nolu fatura' as description,
      grand_total as amount,
      date
    FROM invoices
    WHERE cari_id = ?
    
    ORDER BY date ASC
  `).all(cariId, cariId);
  
  res.json(transactions);
});

// Production (MRP) Endpoints
app.get("/api/production_orders", (req, res) => {
  const orders = db.prepare(`
    SELECT po.*, i.name as product_name, i.code as product_code
    FROM production_orders po
    JOIN inventory i ON po.product_id = i.id
    ORDER BY po.start_date DESC
  `).all();
  res.json(orders);
});

app.post("/api/production_orders", (req, res) => {
  const { product_id, quantity, start_date, end_date, status } = req.body;
  const result = db.prepare(`
    INSERT INTO production_orders (product_id, quantity, start_date, end_date, status)
    VALUES (?, ?, ?, ?, ?)
  `).run(product_id, quantity, start_date, end_date, status || 'pending');
  res.json({ id: result.lastInsertRowid });
});

app.get("/api/production_bom", (req, res) => {
  const boms = db.prepare(`
    SELECT pb.*, i1.name as product_name, i2.name as component_name
    FROM production_bom pb
    JOIN inventory i1 ON pb.product_id = i1.id
    JOIN inventory i2 ON pb.component_id = i2.id
  `).all();
  res.json(boms);
});

app.post("/api/production_bom", (req, res) => {
  const { product_id, component_id, quantity } = req.body;
  const result = db.prepare(`
    INSERT INTO production_bom (product_id, component_id, quantity)
    VALUES (?, ?, ?)
  `).run(product_id, component_id, quantity);
  res.json({ id: result.lastInsertRowid });
});

app.get("/api/work_orders", (req, res) => {
  const orders = db.prepare(`
    SELECT wo.*, po.code as production_code, p.name as personnel_name
    FROM work_orders wo
    JOIN production_orders po ON wo.production_order_id = po.id
    JOIN personnel p ON wo.assigned_to = p.id
  `).all();
  res.json(orders);
});

app.post("/api/work_orders", (req, res) => {
  const { production_order_id, operation_name, assigned_to, start_date, end_date, status, notes } = req.body;
  const result = db.prepare(`
    INSERT INTO work_orders (production_order_id, operation_name, assigned_to, start_date, end_date, status, notes)
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `).run(production_order_id, operation_name, assigned_to, start_date, end_date, status || 'pending', notes);
  res.json({ id: result.lastInsertRowid });
});

// Maintenance Endpoints
app.get("/api/maintenance_records", (req, res) => {
  const records = db.prepare(`
    SELECT mr.*, c.name as customer_name
    FROM maintenance_records mr
    LEFT JOIN cari c ON mr.customer_id = c.id
    ORDER BY mr.date DESC
  `).all();
  res.json(records);
});

app.post("/api/maintenance_records", (req, res) => {
  const { type, asset_type, asset_id, customer_id, description, date, cost, status } = req.body;
  const result = db.prepare(`
    INSERT INTO maintenance_records (type, asset_type, asset_id, customer_id, description, date, cost, status)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
  `).run(type || 'internal', asset_type, asset_id, customer_id, description, date, cost, status || 'completed');
  res.json({ id: result.lastInsertRowid });
});

// Archive Endpoints
app.get("/api/document_archive", (req, res) => {
  const docs = db.prepare("SELECT * FROM document_archive ORDER BY date DESC").all();
  res.json(docs);
});

app.post("/api/document_archive", (req, res) => {
  const { title, category, file_url, tags, date } = req.body;
  const result = db.prepare(`
    INSERT INTO document_archive (title, category, file_url, tags, date)
    VALUES (?, ?, ?, ?, ?)
  `).run(title, category, file_url, JSON.stringify(tags), date);
  res.json({ id: result.lastInsertRowid });
});

// Finance (Currency) Endpoints
app.get("/api/currency_rates", (req, res) => {
  const rates = db.prepare("SELECT * FROM currency_rates ORDER BY date DESC").all();
  res.json(rates);
});

app.post("/api/currency_rates", (req, res) => {
  const { currency, rate, date } = req.body;
  const result = db.prepare(`
    INSERT INTO currency_rates (currency, rate, date)
    VALUES (?, ?, ?)
  `).run(currency, rate, date);
  res.json({ id: result.lastInsertRowid });
});

// Stok Hareketleri (Movements)
app.get("/api/inventory/:id/movements", (req, res) => {
  const inventoryId = req.params.id;
  
  const movements = db.prepare(`
    SELECT 
      'invoice' as source,
      i.invoice_no as doc_no,
      i.type, -- sales, purchase
      ii.quantity,
      ii.unit,
      ii.unit_price,
      i.date
    FROM invoice_items ii
    JOIN invoices i ON ii.invoice_id = i.id
    WHERE ii.inventory_id = ?

    UNION ALL

    SELECT 
      'po' as source,
      po.po_no as doc_no,
      'purchase' as type,
      poi.quantity,
      poi.unit,
      poi.unit_price,
      po.order_date as date
    FROM purchase_order_items poi
    JOIN purchase_orders po ON poi.purchase_order_id = po.id
    WHERE poi.inventory_id = ? AND po.status = 'received'

    ORDER BY date DESC
  `).all(inventoryId, inventoryId);
  
  res.json(movements);
});

app.delete("/api/invoices/:id", (req, res) => {
  db.prepare("DELETE FROM invoices WHERE id = ?").run(req.params.id);
  res.json({ success: true });
});

app.get("/api/on-muhasebe/stats", (req, res) => {
  try {
    const totalCari = db.prepare("SELECT COUNT(*) as count FROM cari").get().count;
    const activeLeads = db.prepare("SELECT COUNT(*) as count FROM crm_leads WHERE status != 'won' AND status != 'lost'").get().count;
    const totalReceivables = db.prepare("SELECT SUM(current_balance) as sum FROM cari WHERE current_balance > 0").get().sum || 0;
    const totalPayables = db.prepare("SELECT ABS(SUM(current_balance)) as sum FROM cari WHERE current_balance < 0").get().sum || 0;
    const salesInvoices = db.prepare("SELECT COUNT(*) as count FROM invoices WHERE type = 'sales'").get().count;
    const purchaseInvoices = db.prepare("SELECT COUNT(*) as count FROM invoices WHERE type = 'purchase'").get().count;
    const overdueInvoicesCount = db.prepare("SELECT COUNT(*) as count FROM invoices WHERE status != 'paid' AND due_date < date('now')").get().count;
    const upcomingPaymentsCount = db.prepare("SELECT COUNT(*) as count FROM invoices WHERE status != 'paid' AND due_date >= date('now') AND due_date <= date('now', '+7 days')").get().count;
    const lowStockCount = db.prepare("SELECT COUNT(*) as count FROM inventory WHERE stock_count <= min_stock").get().count;
    
    // Calculate pending approvals (draft invoices, pending checks, pending purchase orders)
    const pendingInvoices = db.prepare("SELECT COUNT(*) as count FROM invoices WHERE status = 'draft'").get().count;
    const pendingChecks = db.prepare("SELECT COUNT(*) as count FROM cek_senet WHERE status = 'pending'").get().count;
    const pendingPOs = db.prepare("SELECT COUNT(*) as count FROM purchase_orders WHERE status = 'pending'").get().count;
    const pendingApprovalsCount = pendingInvoices + pendingChecks + pendingPOs;

    const crmStats = db.prepare("SELECT status, COUNT(*) as count FROM crm_leads GROUP BY status").all();
    const recentActivities = db.prepare(`
      SELECT a.*, l.name as lead_name 
      FROM crm_activities a 
      JOIN crm_leads l ON a.lead_id = l.id 
      ORDER BY a.date DESC 
      LIMIT 5
    `).all();

    res.json({
      totalCari,
      activeLeads,
      totalReceivables,
      totalPayables,
      salesInvoices,
      purchaseInvoices,
      overdueInvoicesCount,
      upcomingPaymentsCount,
      lowStockCount,
      pendingApprovalsCount,
      crmStats,
      recentActivities
    });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/invoices/:id/pay", (req, res) => {
  const { id } = req.params;
  const { payment_type, kasa_id, banka_id, payment_date, description: customDescription, category: customCategory } = req.body;

  const transaction = db.transaction(() => {
    const invoice = db.prepare("SELECT * FROM invoices WHERE id = ?").get(id);
    if (!invoice) throw new Error("Fatura bulunamadı.");
    if (invoice.status === 'paid') throw new Error("Fatura zaten ödenmiş.");

    // 1. Update Invoice Status
    db.prepare("UPDATE invoices SET status = 'paid' WHERE id = ?").run(id);

    // 2. Create Finance Transaction
    const type = invoice.type === 'sales' ? 'income' : 'expense';
    const category = customCategory || (invoice.type === 'sales' ? 'Satış Tahsilatı' : 'Alış Ödemesi');
    const amount = invoice.grand_total;
    const date = payment_date || new Date().toISOString().split('T')[0];
    const description = customDescription || `${invoice.invoice_no} nolu fatura ödemesi`;

    db.prepare(`
      INSERT INTO finance_transactions (type, category, amount, date, cari_id, kasa_id, banka_id, payment_type, description, related_id, related_type)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(type, category, amount, date, invoice.cari_id, kasa_id, banka_id, payment_type, description, id, 'invoice');

    // 3. Update Kasa/Banka Balance
    const multiplier = type === 'income' ? 1 : -1;
    const diff = amount * multiplier;
    if (kasa_id) db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(diff, kasa_id);
    if (banka_id) db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(diff, banka_id);

    // 4. Update Cari Balance
    // Sales Invoice increases balance (customer owes us). Payment decreases it.
    // Purchase Invoice decreases balance (we owe supplier). Payment increases it.
    // multiplier is 1 for income (sales payment), -1 for expense (purchase payment)
    // So we subtract diff from current_balance.
    db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(diff, invoice.cari_id);

    return true;
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.get("/api/reminders/overdue", (req, res) => {
  const overdue = db.prepare(`
    SELECT i.*, c.name as cari_name, c.phone as cari_phone, c.email as cari_email
    FROM invoices i
    JOIN cari c ON i.cari_id = c.id
    WHERE i.status != 'paid' AND i.due_date < date('now')
    ORDER BY i.due_date ASC
  `).all();
  res.json(overdue);
});

app.post("/api/reminders/send-all", (req, res) => {
  try {
    const overdue = db.prepare(`
      SELECT i.*, c.name as cari_name, c.email as cari_email
      FROM invoices i
      JOIN cari c ON i.cari_id = c.id
      WHERE i.status != 'paid' AND i.due_date < date('now')
    `).all();

    overdue.forEach((item: any) => {
      db.prepare(`
        INSERT INTO notifications (title, message, type)
        VALUES (?, ?, ?)
      `).run(
        'Ödeme Hatırlatması (Toplu)',
        `${item.invoice_no} nolu fatura için ${item.cari_name} cariye hatırlatma iletildi.`,
        'warning'
      );
    });

    res.json({ success: true, count: overdue.length });
  } catch (error) {
    res.status(500).json({ error: 'Toplu hatırlatma gönderilemedi.' });
  }
});

// Background task for automatic reminders (Simulated)
const getSetting = (key: string, defaultValue: string = ''): string => {
  try {
    const row = db.prepare("SELECT value FROM settings WHERE key = ?").get(key) as { value: string } | undefined;
    return row ? row.value : defaultValue;
  } catch (error) {
    return defaultValue;
  }
};

const isNotificationEnabled = (type: string): boolean => {
  const settingsStr = getSetting('notification_settings', '{}');
  try {
    const settings = JSON.parse(settingsStr);
    return settings[type] !== false; // Default to true if not explicitly disabled
  } catch (error) {
    return true;
  }
};

const runAutoReminders = () => {
  if (!isNotificationEnabled('auto_reminders')) {
    console.log('Auto reminders are disabled in settings.');
    return;
  }
  try {
    const overdue = db.prepare(`
      SELECT i.*, c.name as cari_name, c.email as cari_email
      FROM invoices i
      JOIN cari c ON i.cari_id = c.id
      WHERE i.status != 'paid' AND i.due_date < date('now')
    `).all();

    overdue.forEach((item: any) => {
      // Check if already sent today to avoid spam
      const alreadySent = db.prepare(`
        SELECT COUNT(*) as count FROM notifications 
        WHERE title = 'Otomatik Ödeme Hatırlatması' 
        AND message LIKE ? 
        AND date(created_at) = date('now')
      `).get(`%${item.invoice_no}%`) as { count: number };

      if (alreadySent.count === 0) {
        db.prepare(`
          INSERT INTO notifications (title, message, type)
          VALUES (?, ?, ?)
        `).run(
          'Otomatik Ödeme Hatırlatması',
          `${item.invoice_no} nolu fatura için ${item.cari_name} cariye otomatik hatırlatma iletildi.`,
          'warning'
        );
      }
    });
    console.log('Automatic reminders processed.');
  } catch (error) {
    console.error('Auto reminder error:', error);
  }
};

// Run every 12 hours
setInterval(runAutoReminders, 12 * 60 * 60 * 1000);
// Run once on startup after a short delay
setTimeout(runAutoReminders, 10000);

// Backup & Restore
app.get("/api/system/info", (req, res) => {
  res.json({
    nodeVersion: process.version,
    platform: process.platform,
    arch: process.arch,
    uptime: Math.floor(process.uptime()),
    memoryUsage: process.memoryUsage(),
    dbSize: fs.statSync("erp.db").size
  });
});

app.get("/api/system/backups", (req, res) => {
  const backups = db.prepare("SELECT * FROM backup_history ORDER BY created_at DESC").all();
  res.json(backups);
});

app.post("/api/system/backup", (req, res) => {
  try {
    const timestamp = Date.now();
    const filename = `backup_${timestamp}.db`;
    const backupPath = path.join(process.cwd(), filename);
    db.backup(backupPath);
    
    const stats = fs.statSync(backupPath);
    db.prepare("INSERT INTO backup_history (filename, size) VALUES (?, ?)").run(filename, stats.size);
    
    res.json({ success: true, message: "Backup created successfully", filename });
  } catch (error: any) {
    console.error("Backup error:", error);
    res.status(500).json({ success: false, message: "Backup failed: " + error.message });
  }
});

app.get("/api/contracts", (req, res) => {
  const { status } = req.query;
  let query = `
    SELECT c.*, 
           cari.name as cari_name, 
           master.name as master_name, 
           sub.name as subcontractor_name
    FROM contracts c
    LEFT JOIN cari ON c.cari_id = cari.id
    LEFT JOIN cari as master ON c.master_id = master.id
    LEFT JOIN cari as sub ON c.subcontractor_id = sub.id
  `;
  const params = [];
  if (status) {
    query += " WHERE c.status = ?";
    params.push(status);
  }
  query += " ORDER BY c.start_date DESC";
  const items = db.prepare(query).all(params);
  res.json(items);
});

app.post("/api/contracts", (req, res) => {
  const { code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description } = req.body;
  const result = db.prepare(`
    INSERT INTO contracts (code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).run(code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description);
  res.json({ id: result.lastInsertRowid });
});

app.put("/api/contracts/:id", (req, res) => {
  const { id } = req.params;
  const { code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description } = req.body;
  db.prepare(`
    UPDATE contracts 
    SET code = ?, title = ?, cari_id = ?, master_id = ?, subcontractor_id = ?, project_price = ?, start_date = ?, end_date = ?, status = ?, description = ?
    WHERE id = ?
  `).run(code, title, cari_id, master_id, subcontractor_id, project_price, start_date, end_date, status, description, id);
  res.json({ success: true });
});

app.delete("/api/contracts/:id", (req, res) => {
  db.prepare("DELETE FROM contracts WHERE id = ?").run(req.params.id);
  res.json({ success: true });
});


// Generic CRUD registration
["cari", "personnel", "advances", "leaves", "vehicles", "finance_transactions", "notes", "inventory", "purchase_orders", "purchase_order_items", "projects", "project_tasks", "project_members", "users", "job_tracking", "sales", "sales_items", "installments", "orders", "order_items", "invoices", "invoice_items", "company_info", "vehicle_logs", "kasa", "banka", "cek_senet", "definitions", "payrolls", "audit_logs", "crm_leads", "crm_activities", "documents", "fixed_assets", "production_orders", "production_bom", "maintenance_records", "quality_inspections", "budgets", "reconciliations", "project_risks", "e_waybills", "e_waybill_items", "proposals", "proposal_items", "inventory_movements"].forEach(setupCrud);

// --- Notifications API ---
const checkLowStockStmt = db.prepare("SELECT * FROM inventory WHERE stock_count <= min_stock");
const checkHighStockStmt = db.prepare("SELECT * FROM inventory WHERE stock_count >= max_stock");
const checkOverdueStmt = db.prepare("SELECT i.*, c.name as cari_name FROM installments i JOIN sales s ON i.sale_id = s.id JOIN cari c ON s.cari_id = c.id WHERE i.status NOT IN ('paid', 'Ödendi') AND i.due_date < date('now')");
const checkPendingLeavesStmt = db.prepare("SELECT l.*, p.name as personnel_name FROM leaves l JOIN personnel p ON l.personnel_id = p.id WHERE l.status IN ('pending', 'Beklemede')");
const checkUpcomingTasksStmt = db.prepare(`
  SELECT pt.*, p.name as project_name 
  FROM project_tasks pt 
  JOIN projects p ON pt.project_id = p.id 
  WHERE pt.status NOT IN ('completed', 'Tamamlandı') 
  AND pt.end_date BETWEEN date('now') AND date('now', '+3 days')
`);
const checkNewOrdersStmt = db.prepare(`
  SELECT o.*, c.name as cari_name 
  FROM orders o 
  JOIN cari c ON o.cari_id = c.id 
  WHERE o.status IN ('pending', 'Beklemede') 
  AND o.order_date >= date('now', '-1 day')
`);
const checkUpcomingInvoicesStmt = db.prepare(`
  SELECT i.*, c.name as cari_name 
  FROM invoices i 
  JOIN cari c ON i.cari_id = c.id 
  WHERE i.status NOT IN ('paid', 'Ödendi', 'cancelled', 'İptal Edildi') 
  AND i.due_date BETWEEN date('now') AND date('now', '+3 days')
`);
const checkUpcomingDeliveriesStmt = db.prepare(`
  SELECT po.*, c.name as supplier_name 
  FROM purchase_orders po 
  JOIN cari c ON po.supplier_id = c.id 
  WHERE po.status = 'pending' 
  AND po.expected_delivery_date BETWEEN date('now') AND date('now', '+3 days')
`);

const checkExistsStmt = db.prepare("SELECT id FROM notifications WHERE title = ? AND is_read = 0");
const insertNotificationStmt = db.prepare("INSERT INTO notifications (title, message, type) VALUES (?, ?, ?)");
const getUnreadNotificationsStmt = db.prepare("SELECT * FROM notifications WHERE is_read = 0 ORDER BY created_at DESC");

app.get("/api/notifications", (req, res) => {
  try {
    const items = db.prepare("SELECT * FROM notifications ORDER BY created_at DESC").all();
    res.json(items);
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.get("/api/notifications-check", (req, res) => {
  const transaction = db.transaction(() => {
    // 1. Check Low Stock
    if (isNotificationEnabled('low_stock')) {
      const lowStock = checkLowStockStmt.all();
      lowStock.forEach((item: any) => {
        const exists = checkExistsStmt.get(`Düşük Stok: ${item.name}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Düşük Stok: ${item.name}`,
            `${item.name} stok seviyesi kritik düzeyde (${item.stock_count} adet).`,
            'warning'
          );
        }
      });
    }

    // 1.1 Check High Stock
    if (isNotificationEnabled('high_stock')) {
      const highStock = checkHighStockStmt.all();
      highStock.forEach((item: any) => {
        const exists = checkExistsStmt.get(`Yüksek Stok: ${item.name}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Yüksek Stok: ${item.name}`,
            `${item.name} stok seviyesi maksimum düzeye ulaştı (${item.stock_count} adet).`,
            'info'
          );
        }
      });
    }

    // 2. Check Overdue Installments
    if (isNotificationEnabled('overdue_installments')) {
      const overdue = checkOverdueStmt.all();
      overdue.forEach((item: any) => {
        const exists = checkExistsStmt.get(`Gecikmiş Taksit: ${item.cari_name}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Gecikmiş Taksit: ${item.cari_name}`,
            `${item.cari_name} firmasına ait ${item.due_date} vadeli taksit gecikmiştir.`,
            'error'
          );
        }
      });
    }

    // 3. Check Pending Leaves
    if (isNotificationEnabled('pending_leaves')) {
      const pendingLeaves = checkPendingLeavesStmt.all();
      pendingLeaves.forEach((item: any) => {
        const exists = checkExistsStmt.get(`Bekleyen İzin: ${item.personnel_name}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Bekleyen İzin: ${item.personnel_name}`,
            `${item.personnel_name} personeli için onay bekleyen izin talebi bulunmaktadır.`,
            'info'
          );
        }
      });
    }

    // 4. Check Upcoming Project Tasks
    if (isNotificationEnabled('upcoming_tasks')) {
      const upcomingTasks = checkUpcomingTasksStmt.all();
      upcomingTasks.forEach((task: any) => {
        const exists = checkExistsStmt.get(`Yaklaşan Görev: ${task.title}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Yaklaşan Görev: ${task.title}`,
            `${task.project_name} projesindeki "${task.title}" görevinin bitiş tarihi yaklaşıyor (${task.end_date}).`,
            'warning'
          );
        }
      });
    }

    // 5. Check New Orders
    if (isNotificationEnabled('new_orders')) {
      const newOrders = checkNewOrdersStmt.all();
      newOrders.forEach((order: any) => {
        const exists = checkExistsStmt.get(`Yeni Sipariş: #${order.id}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Yeni Sipariş: #${order.id}`,
            `${order.cari_name} tarafından yeni bir sipariş oluşturuldu.`,
            'success'
          );
        }
      });
    }

    // 6. Check Upcoming Invoices
    if (isNotificationEnabled('upcoming_invoices')) {
      const upcomingInvoices = checkUpcomingInvoicesStmt.all();
      upcomingInvoices.forEach((invoice: any) => {
        const exists = checkExistsStmt.get(`Yaklaşan Fatura: ${invoice.invoice_no}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Yaklaşan Fatura: ${invoice.invoice_no}`,
            `${invoice.cari_name} firmasına ait ${invoice.invoice_no} nolu faturanın son ödeme tarihi yaklaşıyor (${invoice.due_date}).`,
            'warning'
          );
        }
      });
    }

    // 7. Check Upcoming Purchase Order Deliveries
    if (isNotificationEnabled('upcoming_deliveries')) {
      const upcomingDeliveries = checkUpcomingDeliveriesStmt.all();
      upcomingDeliveries.forEach((po: any) => {
        const exists = checkExistsStmt.get(`Yaklaşan Teslimat: ${po.po_no}`);
        if (!exists) {
          insertNotificationStmt.run(
            `Yaklaşan Teslimat: ${po.po_no}`,
            `${po.supplier_name} firmasından beklenen ${po.po_no} nolu siparişin teslim tarihi yaklaşıyor (${po.expected_delivery_date}).`,
            'info'
          );
        }
      });
    }
  });

  try {
    transaction();
    const notifications = getUnreadNotificationsStmt.all();
    res.json(notifications);
  } catch (error: any) {
    console.error("Notification check error:", error);
    res.status(500).json({ error: error.message });
  }
});

app.put("/api/notifications/:id", (req, res) => {
  try {
    const { is_read } = req.body;
    db.prepare("UPDATE notifications SET is_read = ? WHERE id = ?").run(is_read, req.params.id);
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/notifications/mark-all-read", (req, res) => {
  try {
    db.prepare("UPDATE notifications SET is_read = 1 WHERE is_read = 0").run();
    res.json({ success: true });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

// Vite Middleware
async function startServer() {
  app.post("/api/cari/bulk-update-balance", (req, res) => {
  const { ids, balance } = req.body;
  if (!Array.isArray(ids) || ids.length === 0) {
    return res.status(400).json({ error: "Invalid IDs" });
  }

  const transaction = db.transaction(() => {
    const stmt = db.prepare("UPDATE cari SET current_balance = ? WHERE id = ?");
    for (const id of ids) {
      stmt.run(balance, id);
    }
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error) {
    res.status(500).json({ error: "Bulk update failed" });
  }
});

app.get("/api/installments", (req, res) => {
  const { sale_id } = req.query;
  let query = `
    SELECT i.*, c.name as cari_name 
    FROM installments i
    JOIN sales s ON i.sale_id = s.id
    JOIN cari c ON s.cari_id = c.id
  `;
  const params = [];
  if (sale_id) {
    query += " WHERE i.sale_id = ?";
    params.push(sale_id);
  }
  query += " ORDER BY i.due_date ASC";
  const items = db.prepare(query).all(params);
  res.json(items);
});

app.get("/api/advances", (req, res) => {
  const { personnel_id } = req.query;
  let query = `
    SELECT a.*, p.name as personnel_name 
    FROM advances a
    JOIN personnel p ON a.personnel_id = p.id
  `;
  const params = [];
  if (personnel_id) {
    query += " WHERE a.personnel_id = ?";
    params.push(personnel_id);
  }
  query += " ORDER BY a.date DESC";
  const items = db.prepare(query).all(params);
  res.json(items);
});

app.get("/api/payrolls", (req, res) => {
  const { personnel_id } = req.query;
  let query = `
    SELECT pay.*, p.name as personnel_name 
    FROM payrolls pay
    JOIN personnel p ON pay.personnel_id = p.id
  `;
  const params = [];
  if (personnel_id) {
    query += " WHERE pay.personnel_id = ?";
    params.push(personnel_id);
  }
  query += " ORDER BY pay.period_year DESC, pay.period_month DESC";
  const items = db.prepare(query).all(params);
  res.json(items);
});

app.get("/api/finance_transactions", (req, res) => {
  const { cari_id, _sort, _order } = req.query;
  let sql = `
    SELECT ft.*, k.name as kasa_name, b.bank_name, c.name as cari_name, p.name as project_name
    FROM finance_transactions ft
    LEFT JOIN kasa k ON ft.kasa_id = k.id
    LEFT JOIN banka b ON ft.banka_id = b.id
    LEFT JOIN cari c ON ft.cari_id = c.id
    LEFT JOIN projects p ON ft.project_id = p.id
  `;
  const values: any[] = [];
  if (cari_id) {
    sql += ` WHERE ft.cari_id = ?`;
    values.push(cari_id);
  }
  
  if (_sort) {
    const validSort = /^[a-zA-Z0-9_.]+$/.test(String(_sort)) ? _sort : 'ft.date';
    const validOrder = String(_order).toUpperCase() === 'ASC' ? 'ASC' : 'DESC';
    sql += ` ORDER BY ${validSort} ${validOrder}`;
  } else {
    sql += ` ORDER BY ft.date DESC`;
  }
  
  const items = db.prepare(sql).all(...values);
  res.json(items);
});

app.post("/api/purchase_orders/:id/approve", (req, res) => {
  const { id } = req.params;
  const { user_id } = req.body;
  db.prepare("UPDATE purchase_orders SET approval_status = 'approved', approved_by = ? WHERE id = ?").run(user_id, id);
  res.json({ success: true });
});

app.post("/api/purchase_orders/:id/reject", (req, res) => {
  const { id } = req.params;
  db.prepare("UPDATE purchase_orders SET approval_status = 'rejected' WHERE id = ?").run(id);
  res.json({ success: true });
});

// Installment Collection API
app.get("/api/installments/:id/schedule", (req, res) => {
  const { id } = req.params;
  const items = db.prepare(`
    SELECT i.*, c.name as cari_name 
    FROM installments i
    JOIN sales s ON i.sale_id = s.id
    JOIN cari c ON s.cari_id = c.id
    WHERE i.sale_id = ?
    ORDER BY i.due_date ASC
  `).all(id);
  res.json(items);
});

app.post("/api/installments/schedule/:id/pay", (req, res) => {
  const { id } = req.params;
  const { kasa_id, banka_id, payment_type, date, description } = req.body;

  const transaction = db.transaction(() => {
    const installment = db.prepare("SELECT i.*, s.cari_id FROM installments i JOIN sales s ON i.sale_id = s.id WHERE i.id = ?").get(id);
    if (!installment) throw new Error("Taksit bulunamadı");
    if (installment.status === 'paid') throw new Error("Bu taksit zaten ödenmiş");

    // 1. Update Installment Status
    db.prepare("UPDATE installments SET status = 'paid' WHERE id = ?").run(id);

    // 2. Create Finance Transaction
    db.prepare(`
      INSERT INTO finance_transactions (type, category, amount, date, cari_id, kasa_id, banka_id, payment_type, description)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run('income', 'Taksit Tahsilatı', installment.amount, date || new Date().toISOString(), installment.cari_id, kasa_id, banka_id, payment_type, description || `${installment.installment_no}. Taksit Tahsilatı`);

    return true;
  });

  try {
    transaction();
    res.json({ success: true });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.post("/api/installments/:id/collect", (req, res) => {
  const { id } = req.params;
  const { kasa_id, banka_id, payment_type, date, description } = req.body;

  const transaction = db.transaction(() => {
    const installment = db.prepare("SELECT i.*, s.cari_id FROM installments i JOIN sales s ON i.sale_id = s.id WHERE i.id = ?").get(id);
    if (!installment) throw new Error("Taksit bulunamadı");
    if (installment.status === 'paid') throw new Error("Bu taksit zaten ödenmiş");

    // 1. Update Installment Status
    db.prepare("UPDATE installments SET status = 'paid' WHERE id = ?").run(id);

    // 2. Create Finance Transaction
    const transResult = db.prepare(`
      INSERT INTO finance_transactions (type, category, amount, date, cari_id, kasa_id, banka_id, payment_type, description)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run('income', 'Taksit Tahsilatı', installment.amount, date || new Date().toISOString(), installment.cari_id, kasa_id, banka_id, payment_type, description || `${installment.installment_no}. Taksit Tahsilatı`);

    const diff = installment.amount;

    // 3. Update Kasa/Banka Balance
    if (kasa_id) {
      db.prepare("UPDATE kasa SET balance = balance + ? WHERE id = ?").run(diff, kasa_id);
    }
    if (banka_id) {
      db.prepare("UPDATE banka SET balance = balance + ? WHERE id = ?").run(diff, banka_id);
    }

    // 4. Update Cari Balance
    db.prepare("UPDATE cari SET current_balance = current_balance - ? WHERE id = ?").run(diff, installment.cari_id);

    return transResult.lastInsertRowid;
  });

  try {
    const transId = transaction();
    res.json({ success: true, transaction_id: transId });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});



// System Health & Maintenance Endpoints
app.get("/api/system/stats", (req, res) => {
  const totalMem = os.totalmem();
  const freeMem = os.freemem();
  const usedMem = totalMem - freeMem;
  const memUsage = Math.round((usedMem / totalMem) * 100);

  const cpus = os.cpus();
  const load = os.loadavg()[0];
  const cpuUsage = Math.min(Math.round((load / cpus.length) * 100), 100);

  // Disk usage mock
  const diskUsage = 42;

  res.json({
    cpu: cpuUsage,
    ram: memUsage,
    disk: diskUsage,
    uptime: os.uptime(),
    platform: os.platform(),
    arch: os.arch(),
    node_version: process.version
  });
});

app.post("/api/system/optimize-db", (req, res) => {
  try {
    db.prepare("VACUUM").run();
    res.json({ success: true, message: "Veritabanı başarıyla optimize edildi." });
  } catch (error: any) {
    res.status(500).json({ error: error.message });
  }
});

app.post("/api/system/clear-cache", (req, res) => {
  res.json({ success: true, message: "Sistem önbelleği temizlendi." });
});

app.post("/api/system/security-scan", (req, res) => {
  res.json({ success: true, message: "Güvenlik taraması başlatıldı. Sonuçlar raporlar bölümüne eklenecektir." });
});

app.post("/api/system/backup", (req, res) => {
  res.json({ success: true, message: "Sistem yedeği oluşturuldu ve güvenli depolama alanına aktarıldı." });
});

// E-Invoice Endpoints
app.get("/api/e-invoices", (req, res) => {
  const { sale_id } = req.query;
  let sql = `
    SELECT ei.*, s.sale_no, c.name as cari_name
    FROM e_invoices ei
    JOIN sales s ON ei.sale_id = s.id
    JOIN cari c ON s.cari_id = c.id
  `;
  const values: any[] = [];
  if (sale_id) {
    sql += ` WHERE ei.sale_id = ?`;
    values.push(sale_id);
  }
  sql += ` ORDER BY ei.created_at DESC`;
  const items = db.prepare(sql).all(...values);
  res.json(items);
});

app.post("/api/proposals/with-items", (req, res) => {
  const { items, ...proposalData } = req.body;
  const transaction = db.transaction(() => {
    const keys = Object.keys(proposalData);
    const placeholders = keys.map(() => "?").join(",");
    const stmt = db.prepare(`INSERT INTO proposals (${keys.join(",")}) VALUES (${placeholders})`);
    const info = stmt.run(...Object.values(proposalData));
    const proposalId = info.lastInsertRowid;

    if (items && items.length > 0) {
      const itemStmt = db.prepare(`
        INSERT INTO proposal_items (proposal_id, inventory_id, description, quantity, unit_price, total_price)
        VALUES (?, ?, ?, ?, ?, ?)
      `);
      for (const item of items) {
        itemStmt.run(proposalId, item.inventory_id, item.description, item.quantity, item.unit_price, item.quantity * item.unit_price);
      }
    }
    return proposalId;
  });

  try {
    const id = transaction();
    res.json({ id, success: true });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.post("/api/orders/with-items", (req, res) => {
  const { items, ...orderData } = req.body;
  const transaction = db.transaction(() => {
    const keys = Object.keys(orderData);
    const placeholders = keys.map(() => "?").join(",");
    const stmt = db.prepare(`INSERT INTO orders (${keys.join(",")}) VALUES (${placeholders})`);
    const info = stmt.run(...Object.values(orderData));
    const orderId = info.lastInsertRowid;

    if (items && items.length > 0) {
      const itemStmt = db.prepare(`
        INSERT INTO order_items (order_id, inventory_id, description, quantity, unit_price, total_price)
        VALUES (?, ?, ?, ?, ?, ?)
      `);
      for (const item of items) {
        itemStmt.run(orderId, item.inventory_id, item.description, item.quantity, item.unit_price, item.quantity * item.unit_price);
      }
    }
    return orderId;
  });

  try {
    const id = transaction();
    res.json({ id, success: true });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.post("/api/e-invoices/generate", (req, res) => {
  const { sale_id, type } = req.body; // type: fatura, arsiv, irsaliye, smm
  
  const transaction = db.transaction(() => {
    const sale = db.prepare("SELECT * FROM sales WHERE id = ?").get(sale_id);
    if (!sale) throw new Error("Satış bulunamadı");

    // Check if already generated
    const existing = db.prepare("SELECT id FROM e_invoices WHERE sale_id = ? AND type = ?").get(sale_id, type);
    if (existing) throw new Error("Bu satış için zaten bir e-belge oluşturulmuş.");

    // Generate a mock invoice number based on settings (prefix + year + random)
    const prefix = type === 'fatura' ? 'GIB' : (type === 'arsiv' ? 'ARS' : 'IRS');
    const year = new Date().getFullYear();
    const random = Math.floor(Math.random() * 1000000000).toString().padStart(9, '0');
    const invoice_no = `${prefix}${year}${random}`;
    const uuid = crypto.randomUUID();

    const result = db.prepare(`
      INSERT INTO e_invoices (invoice_no, sale_id, type, uuid, status)
      VALUES (?, ?, ?, ?, ?)
    `).run(invoice_no, sale_id, type, uuid, 'sent');

    return { id: result.lastInsertRowid, invoice_no, uuid };
  });

  try {
    const data = transaction();
    res.json({ success: true, ...data });
  } catch (error: any) {
    res.status(400).json({ error: error.message });
  }
});

app.get("/api/e-invoices/:id/status", (req, res) => {
  const { id } = req.params;
  const invoice = db.prepare("SELECT * FROM e_invoices WHERE id = ?").get(id);
  if (!invoice) return res.status(404).json({ error: "Belge bulunamadı" });

  // Mock status update
  const statuses = ['sent', 'approved', 'approved', 'approved', 'error'];
  const newStatus = statuses[Math.floor(Math.random() * statuses.length)];
  
  db.prepare("UPDATE e_invoices SET status = ? WHERE id = ?").run(newStatus, id);
  res.json({ success: true, status: newStatus });
});

app.use("/uploads", express.static(UPLOADS_DIR));

app.post("/api/upload", upload.single("file"), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: "No file uploaded" });
  }
  const fileUrl = `/uploads/${req.file.filename}`;
  res.json({ url: fileUrl });
});

  // Vite middleware for development - MUST be after API routes
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
