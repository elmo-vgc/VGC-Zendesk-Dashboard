import 'dotenv/config';
import express from 'express';
import helmet from 'helmet';
import compression from 'compression';
import path from 'node:path';
import { promises as fs } from 'node:fs';
import { fileURLToPath } from 'node:url';
import dayjs from 'dayjs';

import {
  getOrganizations,
  getDashboardData,
  getOverviewData,
  getReportData,
  getSubdomain,
  resolveCspCustomers,
  getCspTickets,
} from './zendesk.js';
import { computeDashboardMetrics, computeReportMetrics, computeCsp } from './metrics.js';
import { generateInsights } from './insights.js';
import {
  listCustomers as listMaintenanceCustomers,
  addCustomer as addMaintenanceCustomer,
  setCustomerArchived as setMaintenanceCustomerArchived,
  listUpdates as listMaintenanceUpdates,
  addUpdate as addMaintenanceUpdate,
  editUpdate as editMaintenanceUpdate,
  deleteUpdate as deleteMaintenanceUpdate,
} from './meetingMinutes.js';
import {
  listCategories as listAssignmentCategories,
  addCategory as addAssignmentCategory,
  deleteCategory as deleteAssignmentCategory,
  listTasks as listAssignmentTasks,
  addTask as addAssignmentTask,
  editTask as editAssignmentTask,
  deleteTask as deleteAssignmentTask,
  setMonthStatus as setAssignmentMonth,
} from './monthlyAssignments.js';
import {
  listAzureCustomers,
  setAzureCheck,
  setAzureCustomerHeader,
} from './azureCustomers.js';
import { getServiceHealth } from './serviceHealth.js';
// NOTE: './report.js' pulls in the native `canvas` module (via chartjs-node-canvas)
// for the Word-report charts. It is imported lazily inside the /api/report handler
// so a missing/broken native dependency can never stop the server (or the
// dashboard + SSO) from booting.

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = process.env.PORT || 1234;

app.use(
  // CSP is disabled: the single-page UI relies on inline script/styles and the
  // chart.js CDN. The remaining helmet headers still apply.
  //
  // referrerPolicy is forced to 'same-origin' (helmet's default is
  // 'no-referrer', which strips the Referer header entirely). Azure Easy Auth's
  // CSRF protection rejects non-GET API calls whose Referer is empty with a
  // 403 (SubStatus 60), which otherwise causes an endless sign-in loop. Sending
  // the Referer for same-origin requests satisfies that check while still
  // omitting it on cross-origin navigations.
  helmet({ contentSecurityPolicy: false, referrerPolicy: { policy: 'same-origin' } })
);
app.use(compression());
app.use(express.json({ limit: '200kb' }));
app.use(
  express.static(path.join(__dirname, '..', 'public'), {
    // Never let the browser serve a stale app shell. Behind Azure Easy Auth a
    // cached HTML page can render without a valid auth session, causing every
    // API call to fail with 403. Forcing revalidation makes the browser hit the
    // server (and the login redirect) on each navigation.
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.html')) {
        res.setHeader('Cache-Control', 'no-store, must-revalidate');
      }
    },
  })
);

/** Health probe for App Service / monitoring. */
app.get('/healthz', (_req, res) => res.json({ ok: true }));

/** Lists Zendesk organizations for the customer dropdown. */
app.get('/api/organizations', async (_req, res) => {
  try {
    const organizations = await getOrganizations();
    res.json({ organizations });
  } catch (err) {
    console.error('Failed to load organizations:', err.message);
    res.status(500).json({ error: err.message });
  }
});

/**
 * Live dashboard data (no AI). Body: { organizationId, organizationName, range }.
 */
app.post('/api/dashboard', async (req, res) => {
  const { organizationId, organizationName, range } = req.body || {};
  if (!organizationId || !range) {
    return res.status(400).json({ error: 'organizationId and range are required.' });
  }

  try {
    const { startISO, endISO, label } = resolveCalendarRange(range);
    const customerName = organizationName || `Organization ${organizationId}`;

    const data = await getDashboardData(Number(organizationId), startISO, endISO);
    const metrics = computeDashboardMetrics(data);

    res.json({
      customerName,
      periodLabel: label,
      metrics,
      subdomain: getSubdomain(),
      generatedAt: new Date().toISOString(),
    });
  } catch (err) {
    console.error('Dashboard load failed:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/**
 * Resolves a calendar-aligned named range into a date window.
 * Supported: today, yesterday, this_month, prev_month, this_year.
 */
function resolveCalendarRange(range, opts = {}) {
  const now = dayjs();
  let start;
  let endExclusive;
  let label;
  switch (range) {
    case 'custom': {
      const s = dayjs(opts.start);
      const e = dayjs(opts.end);
      if (!opts.start || !opts.end || !s.isValid() || !e.isValid()) {
        const err = new Error('Custom range requires valid start and end dates.');
        err.status = 400;
        throw err;
      }
      start = s.startOf('day');
      endExclusive = e.startOf('day').add(1, 'day');
      label = `${start.format('D MMM YYYY')} \u2013 ${e.format('D MMM YYYY')}`;
      break;
    }
    case 'today':
      // Business day: previous day 18:00 local until the current time.
      start = now.subtract(1, 'day').startOf('day').hour(18);
      endExclusive = now;
      label = `Today (${start.format('D MMM HH:mm')} \u2013 ${now.format('D MMM YYYY HH:mm')})`;
      break;
    case 'yesterday':
      // Business day: 18:00 two days ago until 18:00 the previous day.
      start = now.subtract(2, 'day').startOf('day').hour(18);
      endExclusive = now.subtract(1, 'day').startOf('day').hour(18);
      label = `Yesterday (${start.format('D MMM HH:mm')} \u2013 ${endExclusive.format('D MMM YYYY HH:mm')})`;
      break;
    case 'this_month':
      start = now.startOf('month');
      endExclusive = now.startOf('day').add(1, 'day');
      label = `This Month (${start.format('D MMM')} \u2013 ${now.format('D MMM YYYY')})`;
      break;
    case 'prev_month':
      start = now.subtract(1, 'month').startOf('month');
      endExclusive = now.startOf('month');
      label = `${start.format('MMMM YYYY')} (${start.format('D')}\u2013${endExclusive.subtract(1, 'day').format('D MMM')})`;
      break;
    case 'this_year':
      start = now.startOf('year');
      endExclusive = now.startOf('day').add(1, 'day');
      label = `This Year (${start.format('YYYY')})`;
      break;
    default: {
      const err = new Error('Invalid range.');
      err.status = 400;
      throw err;
    }
  }
  return {
    floorDate: start.format('YYYY-MM-DD'),
    endFloorDate: endExclusive.format('YYYY-MM-DD'),
    startISO: start.toISOString(),
    endISO: endExclusive.toISOString(),
    label,
  };
}

/**
 * Aggregate overview across all customers (no AI).
 * Body: { range } where range is a calendar-aligned key.
 */
app.post('/api/overview', async (req, res) => {
  const { range, start, end } = req.body || {};
  if (!range) {
    return res.status(400).json({ error: 'range is required.' });
  }

  try {
    const { startISO, endISO, label } = resolveCalendarRange(range, { start, end });
    const metrics = await getOverviewData(startISO, endISO, {
      includeUpdated: range === 'today',
      includePending: range === 'today',
      includeHold: range === 'today',
      includeAged: range === 'today',
      agedBeforeISO: dayjs().subtract(3, 'day').toISOString(),
    });
    res.json({
      periodLabel: label,
      metrics,
      subdomain: getSubdomain(),
      generatedAt: new Date().toISOString(),
    });
  } catch (err) {
    console.error('Overview load failed:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Lists CSP customers matched to Zendesk organizations. */
app.get('/api/csp/customers', async (_req, res) => {
  try {
    res.json({ customers: await resolveCspCustomers() });
  } catch (err) {
    console.error('Failed to load CSP customers:', err.message);
    res.status(500).json({ error: err.message });
  }
});

/**
 * Solved/closed tickets + resolution times for one CSP customer.
 * Body: { organizationId, start, end } (dates as YYYY-MM-DD).
 */
app.post('/api/csp', async (req, res) => {
  const { organizationId, start, end } = req.body || {};
  if (!organizationId || !start || !end) {
    return res.status(400).json({ error: 'organizationId, start and end are required.' });
  }

  try {
    const { startISO, endISO, label } = resolveCalendarRange('custom', { start, end });
    const rows = await getCspTickets(Number(organizationId), startISO, endISO);
    const metrics = computeCsp(rows);
    res.json({
      periodLabel: label,
      metrics,
      subdomain: getSubdomain(),
      generatedAt: new Date().toISOString(),
    });
  } catch (err) {
    console.error('CSP load failed:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/**
 * Generates and streams a .docx report (AI-written insights).
 * Body: { organizationId, organizationName, range }.
 */
app.post('/api/report', async (req, res) => {
  const { organizationId, organizationName, range } = req.body || {};
  if (!organizationId || !range) {
    return res.status(400).json({ error: 'organizationId and range are required.' });
  }

  try {
    const { floorDate, endFloorDate, label } = resolveCalendarRange(range);
    const customerName = organizationName || `Organization ${organizationId}`;

    const data = await getReportData(Number(organizationId), floorDate, endFloorDate);
    const metrics = computeReportMetrics(data);
    const insights = await generateInsights(metrics, customerName, label);
    const { buildReport } = await import('./report.js');
    const buffer = await buildReport({ customerName, periodLabel: label, metrics, insights });

    const safeName = customerName.replace(/[^a-z0-9]+/gi, '_');
    const safeRange = label.replace(/[^a-z0-9]+/gi, '_');
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${safeName}_${safeRange}_report.docx"`
    );
    res.send(buffer);
  } catch (err) {
    console.error('Report generation failed:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/**
 * Resolves the signed-in user's display name from Azure Easy Auth headers.
 * Falls back to a client-supplied name (local dev, where there is no SSO).
 */
function resolveUser(req) {
  const ssoName =
    req.get('x-ms-client-principal-name') || req.get('x-ms-client-display-name') || '';
  return { name: ssoName.trim(), authenticated: Boolean(ssoName.trim()) };
}

/** Returns the current signed-in user (SSO) for the Maintenance Minutes tab. */
app.get('/api/me', (req, res) => {
  const { name, authenticated } = resolveUser(req);
  res.json({ user: name || 'Local User', authenticated });
});

/** Lists maintenance-partner customers. */
app.get('/api/maintenance/customers', async (_req, res) => {
  try {
    res.json({ customers: await listMaintenanceCustomers() });
  } catch (err) {
    console.error('Failed to load maintenance customers:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Adds a maintenance-partner customer. Body: { name }. */
app.post('/api/maintenance/customers', async (req, res) => {
  try {
    const customer = await addMaintenanceCustomer(req.body?.name);
    res.status(201).json({ customer });
  } catch (err) {
    console.error('Failed to add maintenance customer:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Archives or restores a customer. Body: { archived: boolean }. */
app.patch('/api/maintenance/customers/:id/archive', async (req, res) => {
  try {
    const customer = await setMaintenanceCustomerArchived(
      req.params.id,
      Boolean(req.body?.archived)
    );
    res.json({ customer });
  } catch (err) {
    console.error('Failed to archive/restore maintenance customer:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Lists daily updates. Query: ?customerId=... (optional). */
app.get('/api/maintenance/updates', async (req, res) => {
  try {
    res.json({ updates: await listMaintenanceUpdates(req.query.customerId) });
  } catch (err) {
    console.error('Failed to load maintenance updates:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/**
 * Records a daily update. Body: { customerId, date, text }.
 * The author is taken from SSO when available, otherwise the posted name.
 */
app.post('/api/maintenance/updates', async (req, res) => {
  try {
    const { name, authenticated } = resolveUser(req);
    const user = authenticated ? name : req.body?.user;
    const update = await addMaintenanceUpdate({
      customerId: req.body?.customerId,
      date: req.body?.date,
      text: req.body?.text,
      user,
    });
    res.status(201).json({ update });
  } catch (err) {
    console.error('Failed to add maintenance update:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/**
 * Edits a log entry. Body: { date, text }.
 * The editor is recorded from SSO when available, otherwise the posted name.
 */
app.put('/api/maintenance/updates/:id', async (req, res) => {
  try {
    const { name, authenticated } = resolveUser(req);
    const user = authenticated ? name : req.body?.user;
    const update = await editMaintenanceUpdate(req.params.id, {
      date: req.body?.date,
      text: req.body?.text,
      user,
    });
    res.json({ update });
  } catch (err) {
    console.error('Failed to edit maintenance update:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Deletes a log entry by id. */
app.delete('/api/maintenance/updates/:id', async (req, res) => {
  try {
    await deleteMaintenanceUpdate(req.params.id);
    res.json({ ok: true });
  } catch (err) {
    console.error('Failed to delete maintenance update:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Lists all monthly-assignment tasks plus the category list. */
app.get('/api/assignments', async (_req, res) => {
  try {
    res.json({
      categories: await listAssignmentCategories(),
      tasks: await listAssignmentTasks(),
    });
  } catch (err) {
    console.error('Failed to load assignments:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Adds a category. Body: { label }. */
app.post('/api/assignments/categories', async (req, res) => {
  try {
    const category = await addAssignmentCategory(req.body?.label);
    res.status(201).json({ category });
  } catch (err) {
    console.error('Failed to add assignment category:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Deletes an empty category by key. */
app.delete('/api/assignments/categories/:key', async (req, res) => {
  try {
    await deleteAssignmentCategory(req.params.key);
    res.json({ ok: true });
  } catch (err) {
    console.error('Failed to delete assignment category:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Adds a task. Body: { category, task, description, assignedTo, frequency, remarks }. */
app.post('/api/assignments', async (req, res) => {
  try {
    const task = await addAssignmentTask(req.body || {});
    res.status(201).json({ task });
  } catch (err) {
    console.error('Failed to add assignment task:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Edits a task's text fields. Body: any of { task, description, assignedTo, frequency, remarks }. */
app.patch('/api/assignments/:id', async (req, res) => {
  try {
    const task = await editAssignmentTask(req.params.id, req.body || {});
    res.json({ task });
  } catch (err) {
    console.error('Failed to edit assignment task:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Sets one month's status/done-by for a task. Body: { status?, doneBy? }. */
app.patch('/api/assignments/:id/months/:month', async (req, res) => {
  try {
    const task = await setAssignmentMonth(req.params.id, req.params.month, req.body || {});
    res.json({ task });
  } catch (err) {
    console.error('Failed to set assignment month:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Deletes a task by id. */
app.delete('/api/assignments/:id', async (req, res) => {
  try {
    await deleteAssignmentTask(req.params.id);
    res.json({ ok: true });
  } catch (err) {
    console.error('Failed to delete assignment task:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Azure Customers checklist: groups, items and customers with their checks. */
app.get('/api/azure-customers', async (_req, res) => {
  try {
    res.json(await listAzureCustomers());
  } catch (err) {
    console.error('Failed to load azure customers:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Updates a customer-level checklist header. Body: { checkedBy?, checkedDate? }. */
app.patch('/api/azure-customers/:id', async (req, res) => {
  try {
    const customer = await setAzureCustomerHeader(req.params.id, req.body || {});
    res.json({ customer });
  } catch (err) {
    console.error('Failed to set azure customer header:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Sets one checklist cell status. Body: { status? } where status is 'yes'|'no'|'na'|''. */
app.patch('/api/azure-customers/:id/checks/:itemId', async (req, res) => {
  try {
    const customer = await setAzureCheck(req.params.id, req.params.itemId, req.body || {});
    res.json({ customer });
  } catch (err) {
    console.error('Failed to set azure check:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

/** Microsoft 365 service health for the VGC tenant (degraded services + open issues). */
app.get('/api/service-health', async (_req, res) => {
  try {
    res.json(await getServiceHealth());
  } catch (err) {
    // Missing credentials are a setup state, not a failure: the rest of the app
    // runs fine without Microsoft access.
    if (err.code === 'NO_CREDENTIAL') {
      return res.json({ configured: false, message: err.message });
    }
    console.error('Failed to load service health:', err.message);
    res.status(err.status || 500).json({ error: err.message });
  }
});

// ---- Daily backup of the JSON data stores ----
// Copies each store file into DATA_DIR/backups/<name>.<YYYY-MM-DD>.json once a
// day (on boot, then every 24h) and keeps the most recent 14 copies per file.
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const BACKUP_DIR = path.join(DATA_DIR, 'backups');
const BACKUP_KEEP = 14;
const STORE_FILES = [
  'maintenance-minutes.json',
  'monthly-assignments.json',
  'azure-customers.json',
];

async function backupDataStores() {
  const today = dayjs().format('YYYY-MM-DD');
  for (const name of STORE_FILES) {
    const src = path.join(DATA_DIR, name);
    const base = name.replace(/\.json$/, '');
    const dest = path.join(BACKUP_DIR, `${base}.${today}.json`);
    try {
      await fs.access(src);
      await fs.mkdir(BACKUP_DIR, { recursive: true });
      try {
        await fs.access(dest); // already backed up today
      } catch {
        await fs.copyFile(src, dest);
        console.log(`Backed up ${name} -> ${path.relative(DATA_DIR, dest)}`);
      }
      // Prune old copies, newest first by date-stamped name.
      const old = (await fs.readdir(BACKUP_DIR))
        .filter((f) => f.startsWith(`${base}.`) && f.endsWith('.json'))
        .sort()
        .reverse()
        .slice(BACKUP_KEEP);
      for (const f of old) await fs.rm(path.join(BACKUP_DIR, f), { force: true });
    } catch (err) {
      if (err.code !== 'ENOENT') console.error(`Backup of ${name} failed:`, err.message);
    }
  }
}
backupDataStores();
setInterval(backupDataStores, 24 * 60 * 60 * 1000).unref();

const server = app.listen(PORT, () => {
  console.log(`ITSM CSP Monthly Report running at http://localhost:${PORT}`);
});
server.on('error', (err) => {
  if (err.code === 'EADDRINUSE') {
    console.error(`Port ${PORT} is already in use. Stop the other process or set PORT.`);
  } else {
    console.error('Server failed to start:', err.message);
  }
  process.exit(1);
});
