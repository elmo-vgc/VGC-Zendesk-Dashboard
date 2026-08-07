/**
 * One-off seeder for the Azure Customers checklist tab.
 * - Customers: the CSP / MSP / Ad-hoc grouping (mirrors data/azure_customers.md)
 * - Checklist items: parsed from the "May2026" sheet of the summary workbook
 * - Existing statuses: pre-filled from that sheet where customer names match
 *   (Engineer IC row -> checkedBy, Date row -> date, Yes/No/Non-Profit -> status)
 *
 * Usage: node scripts/seed-azure-customers.mjs [workbook.xlsx] [--force]
 */
import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import crypto from 'node:crypto';
import XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const DATA_DIR = process.env.DATA_DIR || path.join(ROOT, 'data');
const DATA_FILE = path.join(DATA_DIR, 'azure-customers.json');
const SHEET = 'May2026';

const args = process.argv.slice(2);
const force = args.includes('--force');
const workbookPath =
  args.find((a) => !a.startsWith('--')) ||
  path.join(ROOT, 'data', '00-All Azure Customers - Summary.xlsx');

// Grouped customer list (kept in sync with data/azure_customers.md).
const CUSTOMERS = {
  csp: ['Aluminium Offshore', 'ClinActis', 'Maintech'],
  msp: ['GhimLi Global (GLG)', 'Netline Group'],
  'ad-hoc': [
    'Asahi Kaisei', 'Avanide', 'Winnersship', 'Scanjet', 'Bulkhaul', 'Asiawide',
    'Johnson Control', 'K&FS', 'UA Sports(Triple Engage)', 'UA Sports(TripleAX)',
    'TIKI', 'Tech Marine', 'eCopy Corporation', 'YES CONSTRUCTION', 'HCSA',
    'OrangeTee & Tie Pte Ltd', 'Eastern Continent Construction Pte Ltd', 'Fuisland',
    'Glory IPO', 'Atlas (Advanide)', 'Banyan Home', 'SOS', 'GOURMETZ PTE. LTD',
    'Kelington Engineering', 'Christie',
  ],
};

const norm = (s) => String(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
/** Loose two-way match so "TIKI" matches "Tiki International Pte Ltd" etc. */
function namesMatch(a, b) {
  const na = norm(a);
  const nb = norm(b);
  if (!na || !nb) return false;
  const ca = na.replace(/ /g, '');
  const cb = nb.replace(/ /g, '');
  return na.includes(nb) || nb.includes(na) || ca.includes(cb) || cb.includes(ca) || na.split(' ')[0] === nb.split(' ')[0];
}

function serialToDay(v) {
  if (typeof v === 'number' && v > 20000) {
    return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  const m = String(v).trim().match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (m) return `${m[3]}-${String(m[2]).padStart(2, '0')}-${String(m[1]).padStart(2, '0')}`;
  return '';
}

function normStatus(v) {
  const s = String(v).trim().toLowerCase();
  if (s === 'yes') return 'yes';
  if (s === 'no') return 'no';
  if (s) return 'na'; // e.g. "Non-Profit" and other annotations
  return '';
}

const exists = await fs.access(DATA_FILE).then(() => true, () => false);
if (exists && !force) {
  console.error(`Refusing to overwrite ${DATA_FILE} — pass --force to replace it.`);
  process.exit(1);
}

const wb = XLSX.readFile(workbookPath);
const ws = wb.Sheets[SHEET];
if (!ws) {
  console.error(`Sheet "${SHEET}" not found. Sheets: ${wb.SheetNames.join(', ')}`);
  process.exit(1);
}
const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

// Checklist items: numbered rows after the "No. | Items" header.
const headerIdx = rows.findIndex((r) => String(r[0]).trim() === 'No.' && String(r[1]).trim() === 'Items');
const items = [];
for (let i = headerIdx + 1; i < rows.length; i++) {
  const r = rows[i];
  if (typeof r[0] !== 'number') break; // stops at the compliance-count/remarks rows
  items.push({ id: `item-${r[0]}`, order: r[0], label: String(r[1]).trim() });
}

// Sheet columns: customer name (row 0), Engineer IC (row 1), Date (row 2).
const engineerRow = rows.findIndex((r) => /engineer ic/i.test(String(r[1])));
const dateRow = rows.findIndex((r) => String(r[1]).trim() === 'Date');
const sheetCols = [];
rows[0].forEach((name, col) => {
  if (col >= 2 && String(name).trim()) {
    sheetCols.push({
      col,
      name: String(name).trim(),
      engineer: engineerRow >= 0 ? String(rows[engineerRow][col]).trim() : '',
      date: dateRow >= 0 ? serialToDay(rows[dateRow][col]) : '',
    });
  }
});

// Item values per sheet column, keyed by item order.
const valueByColAndOrder = new Map();
for (let i = headerIdx + 1; i < rows.length; i++) {
  const r = rows[i];
  if (typeof r[0] !== 'number') break;
  for (const sc of sheetCols) valueByColAndOrder.set(`${sc.col}:${r[0]}`, r[sc.col]);
}

const now = new Date().toISOString();
const customers = [];
let prefilled = 0;
for (const [group, names] of Object.entries(CUSTOMERS)) {
  names.forEach((name, i) => {
    const record = {
      id: crypto.randomUUID(),
      group,
      order: i + 1,
      name,
      checkedBy: '',
      checkedDate: '',
      checks: {},
      createdAt: now,
      updatedAt: now,
    };
    const match = sheetCols.find((sc) => namesMatch(sc.name, name));
    if (match) {
      record.checkedBy = match.engineer || '';
      record.checkedDate = match.date || '';
      for (const item of items) {
        const status = normStatus(valueByColAndOrder.get(`${match.col}:${item.order}`));
        if (status) {
          record.checks[item.id] = { status };
          prefilled++;
        }
      }
    }
    customers.push(record);
  });
}

await fs.mkdir(DATA_DIR, { recursive: true });
await fs.writeFile(DATA_FILE, JSON.stringify({ items, customers }, null, 2), 'utf8');
console.log(`Seeded ${customers.length} customers, ${items.length} checklist items, ${prefilled} pre-filled checks.`);
console.log(`Matched sheet columns: ${sheetCols.filter((sc) => customers.some((c) => namesMatch(sc.name, c.name))).map((sc) => sc.name).join(', ')}`);
