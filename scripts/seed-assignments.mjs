/**
 * One-off seeder: parses the "Monthly Assigments" sheet from the meeting-notes
 * workbook and writes data/monthly-assignments.json for the Monthly Assignments
 * tab. Refuses to overwrite an existing data file unless --force is passed.
 *
 * Usage: node scripts/seed-assignments.mjs [path-to-workbook.xlsx] [--force]
 */
import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import crypto from 'node:crypto';
import XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const DATA_DIR = process.env.DATA_DIR || path.join(ROOT, 'data');
const DATA_FILE = path.join(DATA_DIR, 'monthly-assignments.json');
const SHEET_NAME = 'Monthly Assigments'; // sic — matches the workbook tab

const args = process.argv.slice(2);
const force = args.includes('--force');
const fileArg = args.find((a) => !a.startsWith('--'));
const workbookPath =
  fileArg || path.join(ROOT, 'Notes of Meeting for VGC Technology Pte Ltd 20 July 2026.xlsx');

// Category section headers in the sheet (matched loosely; headers carry emoji).
const CATEGORY_MATCHERS = [
  { key: 'csp-vip', match: /csp and vip maintenance/i },
  { key: 'ad-hoc', match: /ad-hoc maintenance/i },
  { key: 'azure', match: /azure maintenance/i },
  { key: 'low-priority', match: /low priority/i },
];

const MONTH_NUM = {
  jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06',
  jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12',
};

/** "JUNE 2026" / "FEB 2026" -> "2026-06" (or null if not a month header). */
function parseMonthHeader(text) {
  const m = String(text).trim().match(/^([a-z]+)\s+(\d{4})$/i);
  if (!m) return null;
  const num = MONTH_NUM[m[1].slice(0, 3).toLowerCase()];
  return num ? `${m[2]}-${num}` : null;
}

function normStatus(text) {
  const s = String(text).trim().toLowerCase().replace(/\s+/g, '-');
  return ['yes', 'no', 'scheduled', 'on-hold'].includes(s) ? s : '';
}

function clean(text) {
  return String(text ?? '').replace(/\r\n/g, '\n').trim();
}

const existing = await fs.access(DATA_FILE).then(() => true, () => false);
if (existing && !force) {
  console.error(`Refusing to overwrite ${DATA_FILE} — pass --force to replace it.`);
  process.exit(1);
}

const wb = XLSX.readFile(workbookPath);
const ws = wb.Sheets[SHEET_NAME];
if (!ws) {
  console.error(`Sheet "${SHEET_NAME}" not found. Sheets: ${wb.SheetNames.join(', ')}`);
  process.exit(1);
}

const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
const now = new Date().toISOString();
const tasks = [];
let currentCategory = null;
let order = 0;
// Column index -> "YYYY-MM"; the "Assigned/ Done By" column is monthCol + 1.
// Only the first section carries the column header row, so it is remembered
// and reused for all subsequent sections.
let monthCols = new Map();

for (const row of rows) {
  const first = clean(row[0]);

  // Category section header (e.g. "📋 CSP and VIP Maintenance Tasks").
  const cat = CATEGORY_MATCHERS.find((c) => c.match.test(first));
  if (cat && !clean(row[1])) {
    currentCategory = cat.key;
    order = 0;
    continue;
  }

  // Column header row: map month columns.
  if (first === 'No.') {
    monthCols = new Map();
    row.forEach((cell, i) => {
      const month = parseMonthHeader(cell);
      if (month) monthCols.set(i, month);
    });
    continue;
  }

  // Stop at the hidden reference block at the bottom of the sheet.
  if (/^month reference/i.test(first)) break;

  if (!currentCategory) continue;
  const name = clean(row[1]);
  if (!name) continue; // blank spacer row

  const months = {};
  for (const [col, month] of monthCols) {
    const status = normStatus(row[col]);
    const doneBy = clean(row[col + 1]);
    if (status || doneBy) months[month] = { status, doneBy };
  }

  order += 1;
  tasks.push({
    id: crypto.randomUUID(),
    category: currentCategory,
    order,
    task: name,
    description: clean(row[2]),
    assignedTo: clean(row[3]),
    frequency: clean(row[4]),
    remarks: clean(row[5]),
    months,
    createdAt: now,
    updatedAt: now,
  });
}

if (!tasks.length) {
  console.error('No tasks parsed — check the sheet layout.');
  process.exit(1);
}

await fs.mkdir(DATA_DIR, { recursive: true });
await fs.writeFile(DATA_FILE, JSON.stringify({ tasks }, null, 2), 'utf8');

const byCat = tasks.reduce((m, t) => ((m[t.category] = (m[t.category] || 0) + 1), m), {});
console.log(`Seeded ${tasks.length} tasks to ${DATA_FILE}`);
for (const [k, n] of Object.entries(byCat)) console.log(`  ${k}: ${n}`);
