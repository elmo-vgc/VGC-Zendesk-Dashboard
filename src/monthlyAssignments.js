import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import crypto from 'node:crypto';

// JSON-file storage for the Monthly Assignments tab, following the same
// pattern as meetingMinutes.js (no DB in this project). On Azure App Service
// Linux the /home tree is persistent, so DATA_DIR=/home/data keeps records.
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const DATA_FILE = path.join(DATA_DIR, 'monthly-assignments.json');

/** Default categories, seeded into the store on first read (mirrors the Excel sheet). */
const DEFAULT_CATEGORIES = [
  { key: 'csp-vip', label: 'CSP and VIP Maintenance Tasks' },
  { key: 'ad-hoc', label: 'Ad-hoc Maintenance Tasks' },
  { key: 'azure', label: 'Azure Maintenance Tasks' },
  { key: 'low-priority', label: 'Low Priority Tasks' },
];

const STATUSES = new Set(['yes', 'no', 'scheduled', 'on-hold']);
const MONTH_RE = /^\d{4}-(0[1-9]|1[0-2])$/;

// Serialises writes so concurrent requests can't corrupt the file.
let writeChain = Promise.resolve();

async function readStore() {
  try {
    const raw = await fs.readFile(DATA_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      categories:
        Array.isArray(parsed.categories) && parsed.categories.length
          ? parsed.categories
          : DEFAULT_CATEGORIES.map((c) => ({ ...c })),
      tasks: Array.isArray(parsed.tasks) ? parsed.tasks : [],
    };
  } catch (err) {
    if (err.code === 'ENOENT') {
      return { categories: DEFAULT_CATEGORIES.map((c) => ({ ...c })), tasks: [] };
    }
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

function badRequest(message) {
  const err = new Error(message);
  err.status = 400;
  return err;
}

/** Returns the category list in display order. */
export async function listCategories() {
  const store = await readStore();
  return store.categories;
}

/** Adds a category. Rejects blank or duplicate (case-insensitive) labels. */
export async function addCategory(label) {
  const clean = String(label || '').trim();
  if (!clean) throw badRequest('Category name is required.');
  return withLock(async () => {
    const store = await readStore();
    if (store.categories.some((c) => c.label.toLowerCase() === clean.toLowerCase())) {
      const err = new Error('A category with that name already exists.');
      err.status = 409;
      throw err;
    }
    let key = clean.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'category';
    while (store.categories.some((c) => c.key === key)) key += '-2';
    const category = { key, label: clean };
    store.categories.push(category);
    await writeStore(store);
    return category;
  });
}

/** Deletes a category. Blocked while it still contains tasks. */
export async function deleteCategory(key) {
  const k = String(key || '').trim();
  return withLock(async () => {
    const store = await readStore();
    const idx = store.categories.findIndex((c) => c.key === k);
    if (idx === -1) {
      const err = new Error('Category not found.');
      err.status = 404;
      throw err;
    }
    const inUse = store.tasks.filter((t) => t.category === k).length;
    if (inUse) {
      const err = new Error(
        `Cannot delete "${store.categories[idx].label}" — it still has ${inUse} task${inUse === 1 ? '' : 's'}. Delete or move them first.`
      );
      err.status = 409;
      throw err;
    }
    store.categories.splice(idx, 1);
    await writeStore(store);
  });
}

/** Returns all tasks sorted by category then row order. */
export async function listTasks() {
  const store = await readStore();
  const catOrder = new Map(store.categories.map((c, i) => [c.key, i]));
  return [...store.tasks].sort(
    (a, b) =>
      (catOrder.get(a.category) ?? 99) - (catOrder.get(b.category) ?? 99) ||
      (a.order ?? 0) - (b.order ?? 0)
  );
}

/** Adds a task to a category. Only `category` and `task` are required. */
export async function addTask({ category, task, description, assignedTo, frequency, remarks }) {
  const cat = String(category || '').trim();
  const name = String(task || '').trim();
  if (!name) throw badRequest('Task name is required.');
  return withLock(async () => {
    const store = await readStore();
    if (!store.categories.some((c) => c.key === cat)) {
      throw badRequest('A valid category is required.');
    }
    const maxOrder = store.tasks
      .filter((t) => t.category === cat)
      .reduce((m, t) => Math.max(m, t.order ?? 0), 0);
    const now = new Date().toISOString();
    const record = {
      id: crypto.randomUUID(),
      category: cat,
      order: maxOrder + 1,
      task: name,
      description: String(description || '').trim(),
      assignedTo: String(assignedTo || '').trim(),
      frequency: String(frequency || '').trim(),
      remarks: String(remarks || '').trim(),
      months: {},
      createdAt: now,
      updatedAt: now,
    };
    store.tasks.push(record);
    await writeStore(store);
    return record;
  });
}

/** Edits a task's text fields (task, description, assignedTo, frequency, remarks). */
export async function editTask(id, fields) {
  const tid = String(id || '').trim();
  const name = fields?.task !== undefined ? String(fields.task || '').trim() : undefined;
  if (name !== undefined && !name) throw badRequest('Task name cannot be blank.');
  return withLock(async () => {
    const store = await readStore();
    const task = store.tasks.find((t) => t.id === tid);
    if (!task) {
      const err = new Error('Task not found.');
      err.status = 404;
      throw err;
    }
    for (const key of ['task', 'description', 'assignedTo', 'frequency', 'remarks']) {
      if (fields?.[key] !== undefined) task[key] = String(fields[key] || '').trim();
    }
    task.updatedAt = new Date().toISOString();
    await writeStore(store);
    return task;
  });
}

/** Deletes a task by id. */
export async function deleteTask(id) {
  const tid = String(id || '').trim();
  return withLock(async () => {
    const store = await readStore();
    const idx = store.tasks.findIndex((t) => t.id === tid);
    if (idx === -1) {
      const err = new Error('Task not found.');
      err.status = 404;
      throw err;
    }
    store.tasks.splice(idx, 1);
    await writeStore(store);
  });
}

/**
 * Sets a task's status and/or done-by for one month ("YYYY-MM").
 * Passing an empty status and doneBy clears the month entry.
 */
export async function setMonthStatus(id, month, { status, doneBy } = {}) {
  const tid = String(id || '').trim();
  const key = String(month || '').trim();
  if (!MONTH_RE.test(key)) throw badRequest('Month must be in YYYY-MM format.');
  const st = status === undefined ? undefined : String(status || '').trim().toLowerCase();
  if (st !== undefined && st && !STATUSES.has(st)) {
    throw badRequest('Status must be one of: yes, no, scheduled, on-hold.');
  }
  return withLock(async () => {
    const store = await readStore();
    const task = store.tasks.find((t) => t.id === tid);
    if (!task) {
      const err = new Error('Task not found.');
      err.status = 404;
      throw err;
    }
    if (!task.months || typeof task.months !== 'object') task.months = {};
    const entry = task.months[key] || { status: '', doneBy: '' };
    if (st !== undefined) entry.status = st;
    if (doneBy !== undefined) entry.doneBy = String(doneBy || '').trim();
    if (!entry.status && !entry.doneBy) delete task.months[key];
    else task.months[key] = entry;
    task.updatedAt = new Date().toISOString();
    await writeStore(store);
    return task;
  });
}
