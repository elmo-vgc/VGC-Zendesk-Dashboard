/**
 * One-off importer: merges Maintenance Minutes rows from an Excel workbook
 * into data/maintenance-minutes.json. Every sheet is scanned; expected
 * columns: Customer | Date | Update | Logged By | Logged At.
 *
 * Idempotent: rows whose customer+date already have an update are skipped.
 *
 * Usage: node scripts/import-minutes.mjs [workbook.xlsx]
 */
import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import crypto from 'node:crypto';
import XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const DATA_DIR = process.env.DATA_DIR || path.join(ROOT, 'data');
const DATA_FILE = path.join(DATA_DIR, 'maintenance-minutes.json');
const workbookPath = process.argv[2] || path.join(ROOT, 'existing_data.xlsx');

const MONTH_NUM = {
  jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
  jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11,
};

/** Excel serial day -> "YYYY-MM-DD" (Excel epoch 1899-12-30). */
function serialToDay(serial) {
  const ms = Math.round((Number(serial) - 25569) * 86400000); // days since Unix epoch
  const d = new Date(ms);
  return d.toISOString().slice(0, 10);
}

/** Parses "22 Jul, 03:11 pm" + a year into an ISO timestamp (falls back to noon). */
function parseLoggedAt(text, day) {
  const year = Number(day.slice(0, 4));
  const m = String(text).trim().match(/^(\d{1,2})\s+([A-Za-z]{3})\w*,?\s+(\d{1,2}):(\d{2})\s*(am|pm)$/i);
  if (m) {
    let hour = Number(m[3]) % 12;
    if (m[5].toLowerCase() === 'pm') hour += 12;
    const month = MONTH_NUM[m[2].toLowerCase()];
    if (month !== undefined) {
      return new Date(year, month, Number(m[1]), hour, Number(m[4])).toISOString();
    }
  }
  return new Date(`${day}T12:00:00`).toISOString();
}

function clean(text) {
  return String(text ?? '').replace(/\u00a0/g, ' ').replace(/\r\n/g, '\n').trim();
}

// ---- Load store ----
let store;
try {
  store = JSON.parse(await fs.readFile(DATA_FILE, 'utf8'));
} catch (err) {
  if (err.code !== 'ENOENT') throw err;
  store = { customers: [], updates: [] };
}
store.customers ??= [];
store.updates ??= [];

// ---- Parse workbook ----
const wb = XLSX.readFile(workbookPath);
let added = 0;
let skipped = 0;
const newCustomers = [];

for (const sheetName of wb.SheetNames) {
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
  for (const row of rows) {
    const name = clean(row[0]);
    // Skip header/blank rows; the Date column must be an Excel serial number.
    if (!name || name.toLowerCase() === 'customer' || typeof row[1] !== 'number') continue;

    const day = serialToDay(row[1]);
    const text = clean(row[2]);
    const user = clean(row[3]) || 'Unknown';
    if (!text) continue;

    // Find or create the customer (case-insensitive).
    let customer = store.customers.find((c) => c.name.toLowerCase() === name.toLowerCase());
    if (!customer) {
      customer = { id: crypto.randomUUID(), name, createdAt: new Date().toISOString() };
      store.customers.push(customer);
      newCustomers.push(name);
    }

    // One consolidated log per customer per day — skip if it already exists.
    if (store.updates.some((u) => u.customerId === customer.id && u.date === day)) {
      skipped++;
      continue;
    }

    const loggedAt = parseLoggedAt(row[4], day);
    store.updates.push({
      id: crypto.randomUUID(),
      customerId: customer.id,
      date: day,
      text,
      user,
      createdAt: loggedAt,
      updatedAt: loggedAt,
    });
    added++;
  }
}

// ---- Write back (atomic, same as the app) ----
await fs.mkdir(DATA_DIR, { recursive: true });
const tmp = `${DATA_FILE}.tmp`;
await fs.writeFile(tmp, JSON.stringify(store, null, 2), 'utf8');
await fs.rename(tmp, DATA_FILE);

console.log(`Imported ${added} updates (${skipped} already present, skipped).`);
if (newCustomers.length) console.log(`New customers: ${newCustomers.join(', ')}`);
console.log(`Store now has ${store.customers.length} customers and ${store.updates.length} updates.`);
