import axios from 'axios';

/**
 * Creates an authenticated Zendesk API client using Basic auth with an
 * agent email + API token (format: "email/token:APITOKEN").
 */
function createClient() {
  const subdomain = process.env.ZENDESK_SUBDOMAIN;
  const email = process.env.ZENDESK_EMAIL;
  const token = process.env.ZENDESK_API_TOKEN;

  if (!subdomain || !email || !token) {
    throw new Error(
      'Missing Zendesk configuration. Set ZENDESK_SUBDOMAIN, ZENDESK_EMAIL and ZENDESK_API_TOKEN in your .env file.'
    );
  }

  return axios.create({
    baseURL: `https://${subdomain}.zendesk.com/api/v2`,
    auth: {
      username: `${email}/token`,
      password: token,
    },
    headers: { 'Content-Type': 'application/json' },
    timeout: 30000,
  });
}

/**
 * Follows Zendesk cursor/offset pagination and accumulates results from the
 * given collection key until there are no more pages (or a safety cap is hit).
 */
async function fetchAll(client, url, collectionKey, { max = 10000 } = {}) {
  const results = [];
  let nextUrl = url;

  while (nextUrl && results.length < max) {
    const { data } = await client.get(nextUrl);
    const batch = data[collectionKey] || [];
    results.push(...batch);

    // Offset pagination exposes next_page; cursor pagination uses links.next.
    nextUrl = data.next_page
      ? data.next_page.replace(/^.*\/api\/v2/, '')
      : data.links && data.links.next
      ? data.links.next.replace(/^.*\/api\/v2/, '')
      : null;
  }

  return results;
}

/**
 * Returns all organizations (used to populate the customer dropdown).
 */
export async function getOrganizations() {
  const client = createClient();
  const orgs = await fetchAll(client, '/organizations.json?page[size]=100', 'organizations');
  return orgs
    .map((o) => ({ id: o.id, name: o.name }))
    .sort((a, b) => a.name.localeCompare(b.name));
}

/**
 * Uses the Search API to fetch tickets for an organization that were created
 * within the given date range (inclusive start, exclusive end).
 * Dates are ISO strings (YYYY-MM-DD).
 */
async function searchTickets(client, organizationId, startDate, endDate) {
  const query = `type:ticket organization_id:${organizationId} created>=${startDate} created<${endDate}`;
  const url = `/search.json?query=${encodeURIComponent(query)}&per_page=100`;
  return fetchAll(client, url, 'results');
}

/**
 * Fetches ticket metrics (response/resolution times) for a set of ticket ids.
 * Uses the show-many pattern where available, falling back to per-ticket.
 */
async function getTicketMetrics(client, ticketIds) {
  const metricsById = new Map();

  // Zendesk exposes /ticket_metrics but not a reliable show_many, so we page
  // through all metrics and keep only those we care about. For large accounts
  // this is filtered client-side.
  const idSet = new Set(ticketIds);

  // Fetch metrics per ticket in small concurrent batches to stay within limits.
  const batchSize = 5;
  for (let i = 0; i < ticketIds.length; i += batchSize) {
    const batch = ticketIds.slice(i, i + batchSize);
    const responses = await Promise.all(
      batch.map((id) =>
        client
          .get(`/tickets/${id}/metrics.json`)
          .then((r) => r.data.ticket_metric)
          .catch(() => null)
      )
    );
    for (const m of responses) {
      if (m && idSet.has(m.ticket_id)) metricsById.set(m.ticket_id, m);
    }
  }

  return metricsById;
}

/**
 * Fetches satisfaction ratings for an organization within the date range.
 */
async function getSatisfactionRatings(client, organizationId, startEpoch, endEpoch) {
  const url = `/satisfaction_ratings.json?start_time=${startEpoch}&end_time=${endEpoch}&per_page=100`;
  const ratings = await fetchAll(client, url, 'satisfaction_ratings');
  return ratings.filter((r) => r.organization_id === organizationId);
}

/**
 * Aggregates all raw data needed to build a monthly report for one customer.
 * Returns tickets, a metrics map, and satisfaction ratings.
 */
export async function getMonthlyData(organizationId, startDate, endDate) {
  const client = createClient();

  const tickets = await searchTickets(client, organizationId, startDate, endDate);
  const ticketIds = tickets.map((t) => t.id);

  const startEpoch = Math.floor(new Date(startDate).getTime() / 1000);
  const endEpoch = Math.floor(new Date(endDate).getTime() / 1000);

  const [metrics, satisfaction] = await Promise.all([
    ticketIds.length ? getTicketMetrics(client, ticketIds) : Promise.resolve(new Map()),
    getSatisfactionRatings(client, organizationId, startEpoch, endEpoch).catch(() => []),
  ]);

  return { tickets, metrics, satisfaction };
}

/** Returns the configured Zendesk subdomain (for building ticket links). */
export function getSubdomain() {
  return process.env.ZENDESK_SUBDOMAIN;
}

/**
 * Fast, lightweight data fetch for the live dashboard. Uses only the Search API
 * (no per-ticket metric calls) so it stays responsive for auto-refresh.
 *
 * @param {number} organizationId
 * @param {string} startISO  - precise range start (ISO)
 * @param {string} endISO    - precise range end (ISO)
 */
export async function getDashboardData(organizationId, startISO, endISO) {
  const client = createClient();

  // Query with precise UTC timestamps, then filter to the exact window
  // client-side (supports "today" / business-day ranges).
  const query = `type:ticket organization_id:${organizationId} created>=${toSearchTs(
    startISO
  )} created<${toSearchTs(endISO)}`;
  const all = await fetchAll(
    client,
    `/search.json?query=${encodeURIComponent(query)}&per_page=100`,
    'results'
  );

  const start = new Date(startISO).getTime();
  const end = new Date(endISO).getTime();
  const { onsite: onsiteFieldId, srEngineer: srEngineerFieldId } = await getTicketFieldIds(client);
  const tickets = all
    .filter((t) => {
      const c = new Date(t.created_at).getTime();
      return c >= start && c <= end;
    })
    .map((t) => ({
      ...t,
      location: deriveLocation(t, onsiteFieldId),
      srEngineer: deriveSrEngineer(t, srEngineerFieldId),
    }));

  // Current open backlog (all-time unresolved tickets for this organization).
  let backlog = 0;
  try {
    const backlogQuery = `type:ticket organization_id:${organizationId} status<solved`;
    const { data } = await client.get(
      `/search.json?query=${encodeURIComponent(backlogQuery)}&per_page=1`
    );
    backlog = data.count ?? 0;
  } catch {
    backlog = 0;
  }

  const startEpoch = Math.floor(start / 1000);
  // Zendesk's satisfaction endpoint rejects an end_time in the future/too recent,
  // so clamp it to ~2 minutes ago for ranges that include today.
  const endEpoch = Math.min(Math.floor(end / 1000), Math.floor(Date.now() / 1000) - 120);

  // Satisfaction ratings don't reliably carry organization_id, so fetch all
  // ratings in the window and resolve each one's organization via its ticket.
  let satisfactionAll = [];
  try {
    satisfactionAll = await fetchAll(
      client,
      `/satisfaction_ratings.json?start_time=${startEpoch}&end_time=${endEpoch}&per_page=100`,
      'satisfaction_ratings'
    );
  } catch {
    satisfactionAll = [];
  }
  const ratedAll = await buildRatedTickets(client, satisfactionAll, {
    onsiteFieldId,
    srEngineerFieldId,
  }).catch(() => []);
  const rated = ratedAll.filter((r) => r.organizationId === organizationId);

  return { tickets, backlog, rated };
}

/** Runs a Search API query and returns only the total match count. */
async function countQuery(client, query) {
  try {
    const { data } = await client.get(
      `/search.json?query=${encodeURIComponent(query)}&per_page=1`
    );
    return data.count ?? 0;
  } catch {
    return 0;
  }
}

/**
 * Formats an ISO instant as a UTC timestamp accepted by the Search API.
 * Bare dates (YYYY-MM-DD) are interpreted at UTC midnight, which skews
 * local-time windows, so precise timestamps are used instead.
 */
function toSearchTs(iso) {
  return new Date(iso).toISOString().replace(/\.\d{3}Z$/, 'Z');
}

/**
 * Aggregate overview across ALL customers for a precise time window.
 * Uses count queries (accurate beyond the 1000-result search cap) for totals,
 * and a sampled fetch (up to 1000 tickets) to rank top customers.
 *
 * All breakdowns (status / priority / customer / engineer) and the details
 * list are scoped to tickets CREATED in the window ("came in"). When
 * `opts.includeUpdated` is set (the "today" business-day view), an additional
 * `updatedCount` / `updatedDetails` pair reports tickets UPDATED (handled) in
 * the window for the separate "Total Tickets Handled" card.
 *
 * @param {string} startISO - inclusive lower bound (ISO instant)
 * @param {string} endISO   - exclusive upper bound (ISO instant)
 */
export async function getOverviewData(startISO, endISO, opts = {}) {
  const client = createClient();
  const startTs = toSearchTs(startISO);
  const endTs = toSearchTs(endISO);
  const base = `type:ticket created>=${startTs} created<${endTs}`;
  const statuses = ['new', 'open', 'pending', 'hold', 'solved', 'closed'];
  const priorities = ['urgent', 'high', 'normal', 'low'];

  const [total, statusCounts, priorityCounts, backlog, orgs] = await Promise.all([
    countQuery(client, base),
    Promise.all(statuses.map((s) => countQuery(client, `${base} status:${s}`))),
    Promise.all(priorities.map((p) => countQuery(client, `${base} priority:${p}`))),
    countQuery(client, 'type:ticket status<solved'),
    getOrganizations(),
  ]);

  const byStatus = {};
  statuses.forEach((s, i) => {
    if (statusCounts[i]) byStatus[s] = statusCounts[i];
  });
  const byPriority = {};
  priorities.forEach((p, i) => {
    if (priorityCounts[i]) byPriority[p] = priorityCounts[i];
  });

  // Sample tickets (up to 1000) to rank top customers by volume.
  const sample = await fetchAll(
    client,
    `/search.json?query=${encodeURIComponent(base)}&per_page=100`,
    'results',
    { max: 1000 }
  );
  const orgMap = new Map(orgs.map((o) => [o.id, o.name]));
  const perOrg = {};
  for (const t of sample) {
    if (!t.organization_id) continue;
    perOrg[t.organization_id] = (perOrg[t.organization_id] || 0) + 1;
  }
  const topCustomers = Object.entries(perOrg)
    .map(([id, count]) => ({ name: orgMap.get(Number(id)) || `Org ${id}`, count }))
    .sort((a, b) => b.count - a.count)
    .slice(0, 10);

  // Detailed ticket list (from the sample), enriched with customer + location.
  const {
    onsite: onsiteFieldId,
    engineer: engineerFieldId,
    srEngineer: srEngineerFieldId,
  } = await getTicketFieldIds(client);

  // For tickets with no organization, resolve the requester name/email so the
  // "customer" column is still meaningful.
  const noOrgRequesterIds = [
    ...new Set(sample.filter((t) => !t.organization_id).map((t) => t.requester_id).filter(Boolean)),
  ];
  const requesterById = new Map();
  for (let i = 0; i < noOrgRequesterIds.length; i += 100) {
    const batch = noOrgRequesterIds.slice(i, i + 100);
    try {
      const { data } = await client.get(`/users/show_many.json?ids=${batch.join(',')}`);
      for (const u of data.users) requesterById.set(u.id, u.name || u.email || null);
    } catch {
      // Leave unresolved requesters as unknown.
    }
  }

  const details = sample
    .map((t) => ({
      id: t.id,
      customer:
        orgMap.get(t.organization_id) ||
        requesterById.get(t.requester_id) ||
        '(no organization)',
      subject: t.subject || '(no subject)',
      status: t.status,
      priority: t.priority || '-',
      location: deriveLocation(t, onsiteFieldId),
      engineer: deriveEngineer(t, engineerFieldId),
      srEngineer: deriveSrEngineer(t, srEngineerFieldId),
      created_at: t.created_at,
      updated_at: t.updated_at,
    }))
    .sort((a, b) => new Date(b.created_at) - new Date(a.created_at));

  // Ticket count per employee (from the sample), excluding unassigned. Counts
  // both the assigned engineer and the senior engineer/mentor on each ticket,
  // so senior engineers appear in the employee KPI breakdown too.
  const EXCLUDED_EMPLOYEES = new Set(['hlaing']);
  const isExcluded = (name) => EXCLUDED_EMPLOYEES.has(String(name).trim().toLowerCase());
  const byEngineer = {};
  for (const d of details) {
    if (d.engineer && d.engineer !== '-' && !isExcluded(d.engineer)) {
      byEngineer[d.engineer] = (byEngineer[d.engineer] || 0) + 1;
    }
    if (d.srEngineer && d.srEngineer !== '-' && d.srEngineer !== d.engineer && !isExcluded(d.srEngineer)) {
      byEngineer[d.srEngineer] = (byEngineer[d.srEngineer] || 0) + 1;
    }
  }

  // Aggregate CSAT for the window (all customers).
  const startEpoch = Math.floor(new Date(startISO).getTime() / 1000);
  // Clamp end_time to the past (Zendesk rejects a future/too-recent end_time).
  const endEpoch = Math.min(
    Math.floor(new Date(endISO).getTime() / 1000),
    Math.floor(Date.now() / 1000) - 120
  );
  let satisfaction = [];
  try {
    satisfaction = await fetchAll(
      client,
      `/satisfaction_ratings.json?start_time=${startEpoch}&end_time=${endEpoch}&per_page=100`,
      'satisfaction_ratings'
    );
  } catch {
    satisfaction = [];
  }
  const good = satisfaction.filter((r) => r.score === 'good').length;
  const bad = satisfaction.filter((r) => r.score === 'bad').length;
  const ratedTotal = good + bad;

  const rated = await buildRatedTickets(client, satisfaction, {
    onsiteFieldId,
    srEngineerFieldId,
    engineerFieldId,
    orgMap,
  }).catch(() => []);

  // Optionally: tickets UPDATED (handled) in the window, regardless of when
  // created. Fetched separately so the created-based breakdowns above stay
  // scoped to tickets that "came in" during the window.
  let updatedCount = 0;
  let updatedDetails = [];
  if (opts.includeUpdated) {
    const upBase = `type:ticket updated>=${startTs} updated<${endTs}`;
    updatedCount = await countQuery(client, upBase);
    const upSample = await fetchAll(
      client,
      `/search.json?query=${encodeURIComponent(upBase)}&per_page=100`,
      'results',
      { max: 1000 }
    );
    updatedDetails = await enrichTickets(client, upSample, {
      orgMap,
      onsiteFieldId,
      engineerFieldId,
      srEngineerFieldId,
    });
  }

  // Optionally: ALL currently-pending tickets (all-time outstanding).
  let pendingCount = 0;
  let pendingDetails = [];
  if (opts.includePending) {
    const pBase = 'type:ticket status:pending';
    pendingCount = await countQuery(client, pBase);
    const pSample = await fetchAll(
      client,
      `/search.json?query=${encodeURIComponent(pBase)}&per_page=100`,
      'results',
      { max: 1000 }
    );
    pendingDetails = await enrichTickets(client, pSample, {
      orgMap,
      onsiteFieldId,
      engineerFieldId,
      srEngineerFieldId,
    });
  }

  // Optionally: ALL currently-on-hold tickets (all-time outstanding).
  let holdCount = 0;
  let holdDetails = [];
  if (opts.includeHold) {
    const hBase = 'type:ticket status:hold';
    holdCount = await countQuery(client, hBase);
    const hSample = await fetchAll(
      client,
      `/search.json?query=${encodeURIComponent(hBase)}&per_page=100`,
      'results',
      { max: 1000 }
    );
    holdDetails = await enrichTickets(client, hSample, {
      orgMap,
      onsiteFieldId,
      engineerFieldId,
      srEngineerFieldId,
    });
  }

  // Optionally: tickets older than 3 days still Pending / On Hold / Open.
  const aged = {};
  if (opts.includeAged && opts.agedBeforeISO) {
    const before = toSearchTs(opts.agedBeforeISO);
    const defs = {
      Pending: `type:ticket status:pending created<${before}`,
      Hold: `type:ticket status:hold created<${before}`,
      Open: `type:ticket status<pending created<${before}`,
    };
    for (const [key, query] of Object.entries(defs)) {
      const count = await countQuery(client, query);
      const sample = await fetchAll(
        client,
        `/search.json?query=${encodeURIComponent(query)}&per_page=100`,
        'results',
        { max: 1000 }
      );
      const details = await enrichTickets(client, sample, {
        orgMap,
        onsiteFieldId,
        engineerFieldId,
        srEngineerFieldId,
      });
      aged[key] = { count, details };
    }
  }

  return {
    total,
    backlog,
    updatedCount,
    updatedDetails,
    pendingCount,
    pendingDetails,
    holdCount,
    holdDetails,
    agedPendingCount: aged.Pending ? aged.Pending.count : 0,
    agedPendingDetails: aged.Pending ? aged.Pending.details : [],
    agedHoldCount: aged.Hold ? aged.Hold.count : 0,
    agedHoldDetails: aged.Hold ? aged.Hold.details : [],
    agedOpenCount: aged.Open ? aged.Open.count : 0,
    agedOpenDetails: aged.Open ? aged.Open.details : [],
    open: (byStatus.new || 0) + (byStatus.open || 0),
    pending: byStatus.pending || 0,
    hold: byStatus.hold || 0,
    solved: byStatus.solved || 0,
    closed: byStatus.closed || 0,
    resolved: (byStatus.solved || 0) + (byStatus.closed || 0),
    urgentHigh: (byPriority.urgent || 0) + (byPriority.high || 0),
    byStatus,
    byPriority,
    byEngineer,
    topCustomers,
    details,
    rated,
    sampled: total > sample.length,
    sampleSize: sample.length,
    activeCustomers: Object.keys(perOrg).length,
    csat: { good, bad, ratedTotal, csatPct: ratedTotal ? (good / ratedTotal) * 100 : null },
  };
}

/**
 * Derives an "On-site" / "Remote" label for a ticket from the configured custom
 * field, falling back to tags. Returns '-' when unknown.
 */
function deriveLocation(ticket, fieldId) {
  let raw = null;
  if (fieldId && Array.isArray(ticket.custom_fields)) {
    const f = ticket.custom_fields.find((c) => String(c.id) === String(fieldId));
    if (f && f.value) raw = String(f.value);
  }
  if (!raw && Array.isArray(ticket.tags)) {
    if (ticket.tags.some((t) => /on[-_ ]?site/i.test(t))) raw = 'on-site';
    else if (ticket.tags.some((t) => /remote/i.test(t))) raw = 'remote';
  }
  if (!raw) return '-';
  const v = raw.toLowerCase();
  if (v.includes('remote')) return 'Remote';
  if (v.includes('on') && v.includes('site')) return 'On-site';
  return raw;
}

/**
 * Reads an engineer name from the configured custom field and formats it
 * (e.g. "jia_liang" -> "Jia Liang"). Returns '-' when unset or "na".
 */
function deriveEngineer(ticket, fieldId) {
  if (!fieldId || !Array.isArray(ticket.custom_fields)) return '-';
  const f = ticket.custom_fields.find((c) => String(c.id) === String(fieldId));
  const raw = f && f.value ? String(f.value).trim() : '';
  if (!raw || raw.toLowerCase() === 'na' || raw.toLowerCase() === 'no_mentor') return '-';
  return raw
    .replace(/[_-]+/g, ' ')
    .replace(/\b\w/g, (c) => c.toUpperCase())
    .trim();
}

/**
 * Reads a senior engineer name from the configured custom field. Values use a
 * "_mentor" suffix (e.g. "wood_mentor" -> "Wood", "no_mentor" -> "-").
 */
function deriveSrEngineer(ticket, fieldId) {
  if (!fieldId || !Array.isArray(ticket.custom_fields)) return '-';
  const f = ticket.custom_fields.find((c) => String(c.id) === String(fieldId));
  let raw = f && f.value ? String(f.value).trim() : '';
  raw = raw.replace(/_?mentor$/i, ''); // strip the role suffix
  if (!raw || raw.toLowerCase() === 'na' || raw.toLowerCase() === 'no') return '-';
  return raw
    .replace(/[_-]+/g, ' ')
    .replace(/\b\w/g, (c) => c.toUpperCase())
    .trim();
}

/**
 * Enriches a set of tickets (from search) with customer name (resolving the
 * requester for no-org tickets), location, and engineer names. Sorted newest
 * updated first.
 */
async function enrichTickets(client, sample, opts = {}) {
  const { orgMap, onsiteFieldId, engineerFieldId, srEngineerFieldId } = opts;
  const noOrgIds = [
    ...new Set(sample.filter((t) => !t.organization_id).map((t) => t.requester_id).filter(Boolean)),
  ];
  const requester = new Map();
  for (let i = 0; i < noOrgIds.length; i += 100) {
    const batch = noOrgIds.slice(i, i + 100);
    try {
      const { data } = await client.get(`/users/show_many.json?ids=${batch.join(',')}`);
      for (const u of data.users) requester.set(u.id, u.name || u.email || null);
    } catch {
      // ignore
    }
  }
  return sample
    .map((t) => ({
      id: t.id,
      customer:
        (orgMap && orgMap.get(t.organization_id)) ||
        requester.get(t.requester_id) ||
        '(no organization)',
      subject: t.subject || '(no subject)',
      status: t.status,
      priority: t.priority || '-',
      location: deriveLocation(t, onsiteFieldId),
      engineer: deriveEngineer(t, engineerFieldId),
      srEngineer: deriveSrEngineer(t, srEngineerFieldId),
      created_at: t.created_at,
      updated_at: t.updated_at,
    }))
    .sort((a, b) => new Date(b.updated_at) - new Date(a.updated_at));
}

/**
 * Builds a detailed list of the tickets that received a CSAT rating, fetching
 * the underlying tickets so subject/status are available.
 *
 * @param {import('axios').AxiosInstance} client
 * @param {Array} satisfaction - satisfaction rating objects (with ticket_id, score)
 * @param {Object} opts - { onsiteFieldId, srEngineerFieldId, engineerFieldId, orgMap }
 */
async function buildRatedTickets(client, satisfaction, opts = {}) {
  const { onsiteFieldId, srEngineerFieldId, engineerFieldId, orgMap } = opts;
  const scoreByTicket = new Map();
  for (const r of satisfaction) {
    if (r.ticket_id && (r.score === 'good' || r.score === 'bad')) {
      scoreByTicket.set(r.ticket_id, { score: r.score, comment: r.comment || '' });
    }
  }
  const ids = [...scoreByTicket.keys()];
  if (!ids.length) return [];

  const ticketById = new Map();
  for (let i = 0; i < ids.length; i += 100) {
    const batch = ids.slice(i, i + 100);
    try {
      const { data } = await client.get(`/tickets/show_many.json?ids=${batch.join(',')}`);
      for (const t of data.tickets) ticketById.set(t.id, t);
    } catch {
      // Missing tickets fall back to id-only rows.
    }
  }

  return ids
    .map((id) => {
      const t = ticketById.get(id) || {};
      const sc = scoreByTicket.get(id);
      const row = {
        id,
        subject: t.subject || `Ticket #${id}`,
        status: t.status || '-',
        priority: t.priority || '-',
        location: deriveLocation(t, onsiteFieldId),
        srEngineer: deriveSrEngineer(t, srEngineerFieldId),
        csatScore: sc.score,
        csatComment: sc.comment,
        organizationId: t.organization_id || null,
        created_at: t.created_at,
        updated_at: t.updated_at,
      };
      if (orgMap) row.customer = orgMap.get(t.organization_id) || '(no organization)';
      if (engineerFieldId) row.engineer = deriveEngineer(t, engineerFieldId);
      return row;
    })
    .sort((a, b) => new Date(b.updated_at || 0) - new Date(a.updated_at || 0));
}

/**
 * Data for the Word report: tickets (with description) plus resolved requester
 * email addresses. Used to list ticket details per customer.
 *
 * @param {number} organizationId
 * @param {string} floorDate     - inclusive lower bound (YYYY-MM-DD)
 * @param {string} endFloorDate  - exclusive upper bound (YYYY-MM-DD)
 */
export async function getReportData(organizationId, floorDate, endFloorDate) {
  const client = createClient();
  const { onsite: onsiteFieldId } = await getTicketFieldIds(client);
  const query = `type:ticket organization_id:${organizationId} created>=${floorDate} created<${endFloorDate}`;
  const tickets = await fetchAll(
    client,
    `/search.json?query=${encodeURIComponent(query)}&per_page=100`,
    'results',
    { max: 2000 }
  );

  // Resolve requester email addresses in batches of 100.
  const ids = [...new Set(tickets.map((t) => t.requester_id).filter(Boolean))];
  const emailById = new Map();
  for (let i = 0; i < ids.length; i += 100) {
    const batch = ids.slice(i, i + 100);
    try {
      const { data } = await client.get(`/users/show_many.json?ids=${batch.join(',')}`);
      for (const u of data.users) emailById.set(u.id, u.email || u.name || 'unknown');
    } catch {
      // Leave unresolved ids as unknown.
    }
  }

  const enriched = tickets.map((t) => ({
    ...t,
    requester_email: emailById.get(t.requester_id) || 'unknown',
    location: deriveLocation(t, onsiteFieldId),
  }));

  return { tickets: enriched };
}

// ---- CSP (Comprehensive Support Package) ----

/**
 * Customers covered by VGC's Comprehensive Support Package. Aliases are
 * normalized substrings used to match the Zendesk organization name.
 */
const CSP_CUSTOMERS = [
  { key: 'aluminium_offshore', label: 'Aluminium Offshore', aliases: ['aluminium offshore', 'aluminum offshore'] },
  { key: 'bulkhaul', label: 'Bulkhaul', aliases: ['bulkhaul'] },
  { key: 'clinactis', label: 'ClinActis', aliases: ['clinactis'] },
  { key: 'christie_corporate', label: 'Christie Corporate', aliases: ['christie corporate', 'christiecorporate', 'christie'] },
  { key: 'kkh_trading', label: 'KKH Trading', aliases: ['koh khang hin trading', 'koh khang hin', 'kkh trading', 'kkh'] },
  { key: 'maintech_engineering', label: 'Maintech Engineering', aliases: ['maintech engineering', 'maintech'] },
  { key: 'mandiri_securities', label: 'Mandiri Securities', aliases: ['mandiri securities', 'mandiri'] },
  { key: 'nkf', label: 'NKF', aliases: ['national kidney foundation', 'nkf'] },
];

function normalizeName(s) {
  return String(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

let cachedTimeFieldId = null;
let cachedFieldIds = null;

/**
 * Resolves the On-site/Remote, Engineer and Sr Engineer custom field ids.
 * Env vars win when set; otherwise the ids are looked up once via the ticket
 * fields API (matched by title) and cached for the process lifetime.
 */
async function getTicketFieldIds(client) {
  const fromEnv = {
    onsite: process.env.ZENDESK_ONSITE_REMOTE_FIELD_ID || null,
    engineer: process.env.ZENDESK_ENGINEER_FIELD_ID || null,
    srEngineer: process.env.ZENDESK_SR_ENGINEER_FIELD_ID || null,
  };
  if (fromEnv.onsite && fromEnv.engineer && fromEnv.srEngineer) return fromEnv;
  if (!cachedFieldIds) {
    try {
      const fields = await fetchAll(client, '/ticket_fields.json?page[size]=100', 'ticket_fields');
      const byTitle = (re) => fields.find((f) => re.test(f.title || ''))?.id || null;
      cachedFieldIds = {
        onsite: byTitle(/on-?site\s*\/\s*remote/i),
        engineer: byTitle(/^engineer\s*name/i),
        srEngineer: byTitle(/^sr\.?\s*engineer\s*name/i),
      };
    } catch {
      cachedFieldIds = null; // retry on the next request
      return fromEnv;
    }
  }
  return {
    onsite: fromEnv.onsite || cachedFieldIds.onsite,
    engineer: fromEnv.engineer || cachedFieldIds.engineer,
    srEngineer: fromEnv.srEngineer || cachedFieldIds.srEngineer,
  };
}

/**
 * Resolves the Time Tracking app's "Total time spent (sec)" custom field id.
 * Uses ZENDESK_TOTAL_TIME_FIELD_ID when set, otherwise looks it up once via
 * the ticket fields API and caches the result for the process lifetime.
 */
async function getTimeTrackingFieldId(client) {
  if (process.env.ZENDESK_TOTAL_TIME_FIELD_ID) return process.env.ZENDESK_TOTAL_TIME_FIELD_ID;
  if (cachedTimeFieldId) return cachedTimeFieldId;
  try {
    const fields = await fetchAll(client, '/ticket_fields.json?page[size]=100', 'ticket_fields');
    const f = fields.find((x) => /total time spent/i.test(x.title || ''));
    cachedTimeFieldId = f ? f.id : null;
  } catch {
    cachedTimeFieldId = null;
  }
  return cachedTimeFieldId;
}

/**
 * Matches each CSP customer to a Zendesk organization by normalized name.
 * Returns [{ key, label, id }] where id is null when no organization matched.
 */
export async function resolveCspCustomers() {
  const orgs = await getOrganizations();
  const normOrgs = orgs.map((o) => ({ ...o, norm: normalizeName(o.name) }));
  return CSP_CUSTOMERS.map((c) => {
    let match = null;
    for (const alias of c.aliases) {
      match = normOrgs.find((o) => o.norm.includes(normalizeName(alias)));
      if (match) break;
    }
    return { key: c.key, label: match ? match.name : c.label, id: match ? match.id : null };
  });
}

/**
 * Solved/closed tickets for a CSP customer created within the window, each
 * with the agent time logged via the Time Tracking app ("Total time spent"
 * custom field, seconds -> minutes). Tickets without logged time report null.
 * Sorted newest created first.
 *
 * @param {number} organizationId
 * @param {string} startISO - inclusive lower bound (ISO instant)
 * @param {string} endISO   - exclusive upper bound (ISO instant)
 */
export async function getCspTickets(organizationId, startISO, endISO) {
  const client = createClient();
  const timeFieldId = await getTimeTrackingFieldId(client);
  const tickets = await searchTickets(client, organizationId, toSearchTs(startISO), toSearchTs(endISO));
  const resolvedTickets = tickets.filter((t) => t.status === 'solved' || t.status === 'closed');
  // Ticket metrics are fetched only for the accurate solved_at timestamp.
  const metricsById = resolvedTickets.length
    ? await getTicketMetrics(client, resolvedTickets.map((t) => t.id))
    : new Map();

  return resolvedTickets
    .map((t) => {
      const m = metricsById.get(t.id);
      let loggedMinutes = null;
      if (timeFieldId && Array.isArray(t.custom_fields)) {
        const f = t.custom_fields.find((c) => String(c.id) === String(timeFieldId));
        const secs = f && f.value != null ? Number(f.value) : NaN;
        if (Number.isFinite(secs) && secs > 0) loggedMinutes = secs / 60;
      }
      return {
        id: t.id,
        subject: t.subject || '(no subject)',
        status: t.status,
        priority: t.priority || '-',
        created_at: t.created_at,
        solved_at: (m && m.solved_at) || null,
        loggedMinutes,
      };
    })
    .sort((a, b) => new Date(b.created_at) - new Date(a.created_at));
}
