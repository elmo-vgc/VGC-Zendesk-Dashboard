/**
 * Computes reporting metrics from raw Zendesk data.
 */

function minutes(metricValue) {
  // Ticket metrics expose { calendar, business } minute counts.
  if (!metricValue) return null;
  const val = metricValue.business ?? metricValue.calendar;
  return typeof val === 'number' ? val : null;
}

function average(values) {
  const nums = values.filter((v) => typeof v === 'number');
  if (!nums.length) return null;
  return nums.reduce((a, b) => a + b, 0) / nums.length;
}

function countBy(items, keyFn) {
  const map = {};
  for (const item of items) {
    const key = keyFn(item) || 'unknown';
    map[key] = (map[key] || 0) + 1;
  }
  return map;
}

/**
 * Builds the full metric set for a customer's month.
 * @param {Object} data - { tickets, metrics (Map), satisfaction }
 * @param {Object} slaTargets - { firstResponse, resolution } in minutes
 */
export function computeMetrics(data, slaTargets) {
  const { tickets, metrics, satisfaction } = data;

  const created = tickets.length;
  const solved = tickets.filter((t) => ['solved', 'closed'].includes(t.status)).length;
  const open = tickets.filter((t) =>
    ['new', 'open', 'pending', 'hold'].includes(t.status)
  ).length;

  // Response & resolution times (minutes).
  const firstResponseTimes = [];
  const resolutionTimes = [];
  for (const t of tickets) {
    const m = metrics.get(t.id);
    if (!m) continue;
    const fr = minutes(m.reply_time_in_minutes);
    const res = minutes(m.full_resolution_time_in_minutes);
    if (fr != null) firstResponseTimes.push(fr);
    if (res != null) resolutionTimes.push(res);
  }

  const avgFirstResponse = average(firstResponseTimes);
  const avgResolution = average(resolutionTimes);

  // SLA compliance approximated against configurable targets.
  const frWithinTarget = firstResponseTimes.filter((v) => v <= slaTargets.firstResponse).length;
  const resWithinTarget = resolutionTimes.filter((v) => v <= slaTargets.resolution).length;
  const slaFirstResponsePct = firstResponseTimes.length
    ? (frWithinTarget / firstResponseTimes.length) * 100
    : null;
  const slaResolutionPct = resolutionTimes.length
    ? (resWithinTarget / resolutionTimes.length) * 100
    : null;

  // CSAT.
  const goodRatings = satisfaction.filter((r) => r.score === 'good').length;
  const badRatings = satisfaction.filter((r) => r.score === 'bad').length;
  const ratedTotal = goodRatings + badRatings;
  const csatPct = ratedTotal ? (goodRatings / ratedTotal) * 100 : null;

  // Breakdowns.
  const byPriority = countBy(tickets, (t) => t.priority);
  const byType = countBy(tickets, (t) => t.type);
  const byStatus = countBy(tickets, (t) => t.status);

  return {
    volume: { created, solved, open },
    responseTime: {
      avgFirstResponseMinutes: avgFirstResponse,
      avgResolutionMinutes: avgResolution,
    },
    sla: {
      firstResponsePct: slaFirstResponsePct,
      resolutionPct: slaResolutionPct,
      firstResponseTargetMinutes: slaTargets.firstResponse,
      resolutionTargetMinutes: slaTargets.resolution,
    },
    csat: { goodRatings, badRatings, ratedTotal, csatPct },
    breakdown: { byPriority, byType, byStatus },
  };
}

/**
 * Formats a minute count as a human-friendly "Xh Ym" (or "N/A").
 */
export function formatMinutes(mins) {
  if (mins == null) return 'N/A';
  const total = Math.round(mins);
  const h = Math.floor(total / 60);
  const m = total % 60;
  if (h === 0) return `${m}m`;
  return `${h}h ${m}m`;
}

/**
 * CSP view: solved/closed tickets with the agent time logged via the Time
 * Tracking app. Tickets without logged time show '-' and are excluded from
 * the average.
 * @param {Array} rows - from getCspTickets
 */
export function computeCsp(rows) {
  const avg = average(rows.map((r) => r.loggedMinutes));
  return {
    count: rows.length,
    avgResolutionMinutes: avg,
    avgResolutionFormatted: avg == null ? '-' : formatMinutes(avg),
    rows: rows.map((r) => ({
      ...r,
      timeTaken: r.loggedMinutes == null ? '-' : formatMinutes(r.loggedMinutes),
    })),
  };
}

export function formatPct(pct) {
  return pct == null ? 'N/A' : `${pct.toFixed(1)}%`;
}

/**
 * Computes report metrics: status counts plus a detailed ticket list including
 * description and requester email. No response-time or SLA figures.
 * @param {Object} data - { tickets } from getReportData
 */
export function computeReportMetrics(data) {
  const { tickets } = data;
  const byStatus = countBy(tickets, (t) => t.status);
  const byPriority = countBy(tickets, (t) => t.priority);

  const details = tickets
    .map((t) => ({
      id: t.id,
      subject: t.subject || '(no subject)',
      description: t.description || '',
      email: t.requester_email || 'unknown',
      location: t.location || '-',
      status: t.status,
      priority: t.priority || '-',
      created_at: t.created_at,
    }))
    .sort((a, b) => new Date(b.created_at) - new Date(a.created_at));

  return {
    total: tickets.length,
    open: (byStatus.new || 0) + (byStatus.open || 0),
    pending: byStatus.pending || 0,
    hold: byStatus.hold || 0,
    solved: byStatus.solved || 0,
    closed: byStatus.closed || 0,
    resolved: (byStatus.solved || 0) + (byStatus.closed || 0),
    byStatus,
    byPriority,
    details,
  };
}
export function computeDashboardMetrics(data) {
  const { tickets, backlog = 0, rated = [] } = data;

  const byStatus = countBy(tickets, (t) => t.status);
  const byPriority = countBy(tickets, (t) => t.priority);
  const byType = countBy(tickets, (t) => t.type);

  const open = (byStatus.new || 0) + (byStatus.open || 0);
  const pending = byStatus.pending || 0;
  const hold = byStatus.hold || 0;
  const solved = byStatus.solved || 0;
  const closed = byStatus.closed || 0;
  const resolved = solved + closed;
  const urgentHigh = (byPriority.urgent || 0) + (byPriority.high || 0);

  const good = rated.filter((r) => r.csatScore === 'good').length;
  const bad = rated.filter((r) => r.csatScore === 'bad').length;
  const ratedTotal = good + bad;
  const csatPct = ratedTotal ? (good / ratedTotal) * 100 : null;

  const details = tickets
    .map((t) => ({
      id: t.id,
      subject: t.subject || '(no subject)',
      status: t.status,
      priority: t.priority || '-',
      type: t.type || '-',
      location: t.location || '-',
      srEngineer: t.srEngineer || '-',
      created_at: t.created_at,
      updated_at: t.updated_at,
    }))
    .sort((a, b) => new Date(b.created_at) - new Date(a.created_at));

  return {
    total: tickets.length,
    open,
    pending,
    hold,
    solved,
    closed,
    resolved,
    backlog,
    urgentHigh,
    byStatus,
    byPriority,
    byType,
    csat: { good, bad, ratedTotal, csatPct },
    details,
    rated,
  };
}
