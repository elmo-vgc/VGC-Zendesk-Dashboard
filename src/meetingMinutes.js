import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import crypto from 'node:crypto';

// Simple JSON-file storage for the Maintenance Minutes tab (no DB in this project).
// On Azure App Service Linux the whole /home tree is persistent, so pointing
// DATA_DIR at /home/data keeps records across restarts/deploys.
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const DATA_FILE = path.join(DATA_DIR, 'maintenance-minutes.json');

// Serialises writes so concurrent requests can't corrupt the file.
let writeChain = Promise.resolve();

async function readStore() {
  try {
    const raw = await fs.readFile(DATA_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      customers: Array.isArray(parsed.customers) ? parsed.customers : [],
      updates: Array.isArray(parsed.updates) ? parsed.updates : [],
    };
  } catch (err) {
    if (err.code === 'ENOENT') return { customers: [], updates: [] };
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

/** Returns all maintenance customers, alphabetically. */
export async function listCustomers() {
  const store = await readStore();
  return [...store.customers].sort((a, b) => a.name.localeCompare(b.name));
}

/** Adds a new customer. Rejects blank or duplicate (case-insensitive) names. */
export async function addCustomer(name) {
  const clean = String(name || '').trim();
  if (!clean) {
    const err = new Error('Customer name is required.');
    err.status = 400;
    throw err;
  }
  return withLock(async () => {
    const store = await readStore();
    if (store.customers.some((c) => c.name.toLowerCase() === clean.toLowerCase())) {
      const err = new Error('A customer with that name already exists.');
      err.status = 409;
      throw err;
    }
    const customer = { id: crypto.randomUUID(), name: clean, createdAt: new Date().toISOString() };
    store.customers.push(customer);
    await writeStore(store);
    return customer;
  });
}

/** Returns daily updates (optionally filtered by customer), newest first. */
export async function listUpdates(customerId) {
  const store = await readStore();
  const cid = customerId ? String(customerId) : '';
  const nameById = new Map(store.customers.map((c) => [c.id, c.name]));
  return store.updates
    .filter((u) => !cid || u.customerId === cid)
    .map((u) => ({ ...u, customerName: nameById.get(u.customerId) || 'Unknown' }))
    .sort(
      (a, b) =>
        (b.date || '').localeCompare(a.date || '') ||
        (b.updatedAt || b.createdAt || '').localeCompare(a.updatedAt || a.createdAt || '')
    );
}

/**
 * Records a daily update for a customer. `user` is captured as the author.
 * If an entry already exists for the same customer and date, the new text is
 * appended to it (one consolidated log per customer per day) instead of
 * creating a separate row.
 */
export async function addUpdate({ customerId, date, text, user }) {
  const cid = String(customerId || '').trim();
  const body = String(text || '').trim();
  if (!cid) {
    const err = new Error('customerId is required.');
    err.status = 400;
    throw err;
  }
  if (!body) {
    const err = new Error('Update text is required.');
    err.status = 400;
    throw err;
  }
  const day = String(date || '').trim();
  const validDay = /^\d{4}-\d{2}-\d{2}$/.test(day) ? day : new Date().toISOString().slice(0, 10);
  const author = String(user || 'Unknown').trim() || 'Unknown';
  return withLock(async () => {
    const store = await readStore();
    if (!store.customers.some((c) => c.id === cid)) {
      const err = new Error('Customer not found.');
      err.status = 404;
      throw err;
    }
    const now = new Date().toISOString();
    const existing = store.updates.find((u) => u.customerId === cid && u.date === validDay);
    if (existing) {
      existing.text = existing.text ? `${existing.text}\n${body}` : body;
      existing.user = author;
      existing.updatedAt = now;
      await writeStore(store);
      return existing;
    }
    const update = {
      id: crypto.randomUUID(),
      customerId: cid,
      date: validDay,
      text: body,
      user: author,
      createdAt: now,
      updatedAt: now,
    };
    store.updates.push(update);
    await writeStore(store);
    return update;
  });
}

/**
 * Edits an existing log entry. Any of date/text/user may be supplied.
 * Rejects a date change that would collide with another entry for the same
 * customer (keeps one consolidated log per customer per day).
 */
export async function editUpdate(id, { date, text, user }) {
  const entryId = String(id || '').trim();
  if (!entryId) {
    const err = new Error('Update id is required.');
    err.status = 400;
    throw err;
  }
  return withLock(async () => {
    const store = await readStore();
    const entry = store.updates.find((u) => u.id === entryId);
    if (!entry) {
      const err = new Error('Update not found.');
      err.status = 404;
      throw err;
    }
    if (text != null) {
      const body = String(text).trim();
      if (!body) {
        const err = new Error('Update text is required.');
        err.status = 400;
        throw err;
      }
      entry.text = body;
    }
    if (date != null) {
      const day = String(date).trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) {
        const err = new Error('A valid date is required.');
        err.status = 400;
        throw err;
      }
      if (
        day !== entry.date &&
        store.updates.some((u) => u.id !== entryId && u.customerId === entry.customerId && u.date === day)
      ) {
        const err = new Error('Another log already exists for this customer on that date.');
        err.status = 409;
        throw err;
      }
      entry.date = day;
    }
    const author = user == null ? '' : String(user).trim();
    if (author) entry.user = author;
    entry.updatedAt = new Date().toISOString();
    await writeStore(store);
    return entry;
  });
}

/** Deletes a log entry by id. */
export async function deleteUpdate(id) {
  const entryId = String(id || '').trim();
  if (!entryId) {
    const err = new Error('Update id is required.');
    err.status = 400;
    throw err;
  }
  return withLock(async () => {
    const store = await readStore();
    const idx = store.updates.findIndex((u) => u.id === entryId);
    if (idx === -1) {
      const err = new Error('Update not found.');
      err.status = 404;
      throw err;
    }
    const [removed] = store.updates.splice(idx, 1);
    await writeStore(store);
    return removed;
  });
}
