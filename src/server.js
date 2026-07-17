import 'dotenv/config';
import express from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dayjs from 'dayjs';

import {
  getOrganizations,
  getDashboardData,
  getOverviewData,
  getReportData,
  getSubdomain,
} from './zendesk.js';
import { computeDashboardMetrics, computeReportMetrics } from './metrics.js';
import { generateInsights } from './insights.js';
import {
  listCustomers as listMaintenanceCustomers,
  addCustomer as addMaintenanceCustomer,
  listUpdates as listMaintenanceUpdates,
  addUpdate as addMaintenanceUpdate,
  editUpdate as editMaintenanceUpdate,
  deleteUpdate as deleteMaintenanceUpdate,
} from './meetingMinutes.js';
// NOTE: './report.js' pulls in the native `canvas` module (via chartjs-node-canvas)
// for the Word-report charts. It is imported lazily inside the /api/report handler
// so a missing/broken native dependency can never stop the server (or the
// dashboard + SSO) from booting.

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.static(path.join(__dirname, '..', 'public')));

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
    const { startISO, endISO, floorDate, label } = resolveCalendarRange(range);
    const customerName = organizationName || `Organization ${organizationId}`;

    const data = await getDashboardData(Number(organizationId), floorDate, startISO, endISO);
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
      start = now.startOf('day');
      endExclusive = start.add(1, 'day');
      label = `Today (${start.format('D MMM YYYY')})`;
      break;
    case 'yesterday':
      start = now.subtract(1, 'day').startOf('day');
      endExclusive = now.startOf('day');
      label = `Yesterday (${start.format('D MMM YYYY')})`;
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
    const { floorDate, endFloorDate, label } = resolveCalendarRange(range, { start, end });
    const metrics = await getOverviewData(floorDate, endFloorDate, {
      includeUpdated: range === 'today',
      includePending: range === 'today',
      includeHold: range === 'today',
      includeAged: range === 'today',
      agedBeforeDate: dayjs().subtract(3, 'day').format('YYYY-MM-DD'),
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

app.listen(PORT, () => {
  console.log(`ITSM CSP Monthly Report running at http://localhost:${PORT}`);
});
