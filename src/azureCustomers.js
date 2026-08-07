import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

// JSON-file storage for the Azure Customers checklist tab (same pattern as
// meetingMinutes.js). DATA_DIR=/home/data on Azure keeps records persistent.
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const DATA_FILE = path.join(DATA_DIR, 'azure-customers.json');

/** Fixed customer groups (mirrors the OneDrive/Excel organisation). */
export const AZURE_GROUPS = [
  { key: 'csp', label: 'CSP' },
  { key: 'msp', label: 'MSP' },
  { key: 'ad-hoc', label: 'Ad-hoc' },
];

const STATUSES = new Set(['yes', 'no', 'na']);

// Serialises writes so concurrent requests can't corrupt the file.
let writeChain = Promise.resolve();

async function readStore() {
  try {
    const raw = await fs.readFile(DATA_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      items: Array.isArray(parsed.items) ? parsed.items : [],
      customers: Array.isArray(parsed.customers) ? parsed.customers : [],
    };
  } catch (err) {
    if (err.code === 'ENOENT') return { items: [], customers: [] };
    throw err;
  }
}

async function writeStore(store) {
  await fs.mkdir(DATA_DIR, { recursive: true });
  const tmp = `${DATA_FILE}.tmp`;
  await fs.writeFile(tmp, JSON.stringify(store, null, 2), 'utf8');
  await fs.rename(tmp, DATA_FILE); // atomic replace
}

// Runs `fn` after any in-flight write completes, keeping mutations serialised.
function withLock(fn) {
  const run = writeChain.then(fn, fn);
  writeChain = run.then(
    () => {},
    () => {}
  );
  return run;
}

/** Returns groups, checklist items (ordered) and customers (grouped order). */
export async function listAzureCustomers() {
  const store = await readStore();
  const groupOrder = new Map(AZURE_GROUPS.map((g, i) => [g.key, i]));
  return {
    groups: AZURE_GROUPS,
    items: [...store.items].sort((a, b) => (a.order ?? 0) - (b.order ?? 0)),
    customers: [...store.customers].sort(
      (a, b) =>
        (groupOrder.get(a.group) ?? 99) - (groupOrder.get(b.group) ?? 99) ||
        (a.order ?? 0) - (b.order ?? 0)
    ),
  };
}

/**
 * Updates the per-customer checklist header: checkedBy (engineer) and
 * checkedDate (YYYY-MM-DD). Empty string clears the field.
 */
export async function setAzureCustomerHeader(customerId, { checkedBy, checkedDate } = {}) {
  const cid = String(customerId || '').trim();
  const day = checkedDate === undefined ? undefined : String(checkedDate || '').trim();
  if (day !== undefined && day && !/^\d{4}-\d{2}-\d{2}$/.test(day)) {
    const err = new Error('Date must be in YYYY-MM-DD format.');
    err.status = 400;
    throw err;
  }
  return withLock(async () => {
    const store = await readStore();
    const customer = store.customers.find((c) => c.id === cid);
    if (!customer) {
      const err = new Error('Customer not found.');
      err.status = 404;
      throw err;
    }
    if (checkedBy !== undefined) customer.checkedBy = String(checkedBy || '').trim();
    if (day !== undefined) customer.checkedDate = day;
    customer.updatedAt = new Date().toISOString();
    await writeStore(store);
    return customer;
  });
}

/**
 * Sets one checklist cell status ('yes'|'no'|'na' or '' to clear).
 */
export async function setAzureCheck(customerId, itemId, { status } = {}) {
  const cid = String(customerId || '').trim();
  const iid = String(itemId || '').trim();
  const st = status === undefined ? undefined : String(status || '').trim().toLowerCase();
  if (st !== undefined && st && !STATUSES.has(st)) {
    const err = new Error('Status must be one of: yes, no, na.');
    err.status = 400;
    throw err;
  }
  return withLock(async () => {
    const store = await readStore();
    const customer = store.customers.find((c) => c.id === cid);
    if (!customer) {
      const err = new Error('Customer not found.');
      err.status = 404;
      throw err;
    }
    if (!store.items.some((i) => i.id === iid)) {
      const err = new Error('Checklist item not found.');
      err.status = 404;
      throw err;
    }
    if (!customer.checks || typeof customer.checks !== 'object') customer.checks = {};
    if (st === undefined || !st) delete customer.checks[iid];
    else customer.checks[iid] = { status: st };
    customer.updatedAt = new Date().toISOString();
    await writeStore(store);
    return customer;
  });
}
