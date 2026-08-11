import axios from 'axios';
import { exec } from 'node:child_process';
import { promisify } from 'node:util';

// Microsoft 365 Service Health via Microsoft Graph, for VGC's own tenant.
// No credential is stored: in Azure the App Service managed identity is used,
// and locally the developer's own Azure CLI login. The tenant blocks client
// secrets, so there is deliberately no secret-based path.

const execAsync = promisify(exec);
const GRAPH_RESOURCE = 'https://graph.microsoft.com';
const GRAPH_BASE = `${GRAPH_RESOURCE}/v1.0`;
const CACHE_MS = 60 * 1000;

// Health-overview statuses that mean "nothing wrong right now".
const HEALTHY_STATUSES = new Set([
  'serviceOperational',
  'serviceRestored',
  'postIncidentReviewPublished',
  'resolved',
  'resolvedExternal',
  'falsePositive',
]);

let tokenCache = { value: '', expiresAt: 0 };
let healthCache = { data: null, fetchedAt: 0 };

// Signals "can't authenticate here", so the route can show a setup state
// instead of a hard error.
function authError(message) {
  const err = new Error(message);
  err.code = 'NO_CREDENTIAL';
  return err;
}

function usingManagedIdentity() {
  return Boolean(process.env.IDENTITY_ENDPOINT && process.env.IDENTITY_HEADER);
}

/** App Service injects IDENTITY_ENDPOINT/IDENTITY_HEADER for its managed identity. */
async function tokenFromManagedIdentity() {
  try {
    const { data } = await axios.get(process.env.IDENTITY_ENDPOINT, {
      params: {
        resource: GRAPH_RESOURCE,
        'api-version': '2019-08-01',
        // Required when the app has user-assigned identities: without it the
        // endpoint can't tell which identity to issue a token for.
        ...(process.env.MS_HEALTH_IDENTITY_CLIENT_ID
          ? { client_id: process.env.MS_HEALTH_IDENTITY_CLIENT_ID }
          : {}),
      },
      headers: { 'X-IDENTITY-HEADER': process.env.IDENTITY_HEADER },
      timeout: 20000,
    });
    const ttl =
      Number(data.expires_in) ||
      Math.max(0, Number(data.expires_on) - Math.floor(Date.now() / 1000)) ||
      3600;
    return { value: data.access_token, ttl };
  } catch (err) {
    const body = err.response?.data;
    const detail =
      body?.error?.message ||
      body?.Message ||
      body?.error_description ||
      body?.error ||
      (typeof body === 'string' ? body.slice(0, 300) : '') ||
      err.code;
    const status = err.response?.status ? ` (HTTP ${err.response.status})` : '';
    const clean = new Error(
      `Managed identity token request failed${status}${detail ? `: ${String(detail).split('\n')[0]}` : '.'}`
    );
    clean.status = 502;
    throw clean;
  }
}

/** Local development: reuse whatever account the developer ran `az login` with. */
async function tokenFromAzureCli() {
  let stdout;
  try {
    // Fixed command string with no interpolation; `az` is a shell script/.cmd,
    // which cannot be spawned without a shell.
    ({ stdout } = await execAsync(
      `az account get-access-token --resource ${GRAPH_RESOURCE} --output json`,
      { timeout: 60000, windowsHide: true }
    ));
  } catch (err) {
    const missing = /ENOENT|not recognized|command not found/i.test(err.message || '');
    throw authError(
      missing
        ? 'Azure CLI not found. Install it and run "az login", or set MS_HEALTH_MOCK=1 to preview with sample data.'
        : 'Azure CLI is not signed in. Run "az login", or set MS_HEALTH_MOCK=1 to preview with sample data.'
    );
  }
  const parsed = JSON.parse(stdout);
  if (!parsed.accessToken) throw authError('Azure CLI returned no access token. Run "az login".');
  return { value: parsed.accessToken, ttl: 3000 };
}

async function getGraphToken() {
  if (tokenCache.value && Date.now() < tokenCache.expiresAt) return tokenCache.value;

  const { value, ttl } = usingManagedIdentity()
    ? await tokenFromManagedIdentity()
    : await tokenFromAzureCli();

  // Renew a minute early so a token can't expire mid-request.
  tokenCache = { value, expiresAt: Date.now() + Math.max(0, ttl - 60) * 1000 };
  return value;
}

async function graphGet(url, token, params) {
  try {
    const { data } = await axios.get(`${GRAPH_BASE}${url}`, {
      headers: { Authorization: `Bearer ${token}` },
      params,
      timeout: 30000,
    });
    return data.value || [];
  } catch (err) {
    if (err.response?.status === 403) {
      throw authError(
        usingManagedIdentity()
          ? 'The managed identity is missing the ServiceHealth.Read.All application role. Run the grant script, then restart the app.'
          : 'Your Azure CLI account cannot read service health. Set MS_HEALTH_MOCK=1 for sample data locally, or test in Azure.'
      );
    }
    const detail = err.response?.data?.error?.message || err.code;
    const clean = new Error(
      `Microsoft Graph request failed${detail ? `: ${String(detail).split('\n')[0]}` : '.'}`
    );
    clean.status = 502;
    throw clean;
  }
}

// Representative data so the page can be developed and demonstrated offline.
function mockHealth() {
  const iso = (minsAgo) => new Date(Date.now() - minsAgo * 60000).toISOString();
  const services = [
    { id: 'Exchange', service: 'Exchange Online', status: 'serviceDegradation', degraded: true },
    { id: 'Teams', service: 'Microsoft Teams', status: 'serviceOperational', degraded: false },
    { id: 'SharePoint', service: 'SharePoint Online', status: 'serviceOperational', degraded: false },
    { id: 'Intune', service: 'Microsoft Intune', status: 'investigating', degraded: true },
  ];
  return {
    configured: true,
    mock: true,
    services,
    degradedServices: services.filter((s) => s.degraded),
    activeIssues: [
      {
        id: 'EX000000',
        title: 'Users may experience delays sending mail',
        service: 'Exchange Online',
        feature: 'E-mail timely delivery',
        status: 'investigating',
        classification: 'incident',
        startDateTime: iso(95),
        lastModifiedDateTime: iso(20),
        highImpact: false,
        impactDescription: 'Sample data.',
      },
      {
        id: 'MO000001',
        title: 'Enrolment of new devices may fail intermittently',
        service: 'Microsoft Intune',
        feature: 'Device enrolment',
        status: 'serviceDegradation',
        classification: 'advisory',
        startDateTime: iso(300),
        lastModifiedDateTime: iso(45),
        highImpact: false,
        impactDescription: 'Sample data.',
      },
    ],
    incidentCount: 1,
    advisoryCount: 1,
    fetchedAt: new Date().toISOString(),
  };
}

/**
 * Returns currently degraded services and unresolved issues for the tenant.
 * Cached briefly so multiple viewers don't each hit Graph.
 */
export async function getServiceHealth() {
  if (process.env.MS_HEALTH_MOCK === '1') return mockHealth();

  if (healthCache.data && Date.now() - healthCache.fetchedAt < CACHE_MS) {
    return healthCache.data;
  }

  const token = await getGraphToken();
  const [overviews, issues] = await Promise.all([
    graphGet('/admin/serviceAnnouncement/healthOverviews', token),
    graphGet('/admin/serviceAnnouncement/issues', token, { $filter: 'isResolved eq false' }),
  ]);

  const services = overviews
    .map((o) => ({
      id: o.id,
      service: o.service,
      status: o.status,
      degraded: !HEALTHY_STATUSES.has(o.status),
    }))
    .sort((a, b) => Number(b.degraded) - Number(a.degraded) || a.service.localeCompare(b.service));

  const activeIssues = issues
    .map((i) => ({
      id: i.id,
      title: i.title,
      service: i.service,
      feature: i.feature || '',
      status: i.status,
      classification: i.classification,
      startDateTime: i.startDateTime,
      lastModifiedDateTime: i.lastModifiedDateTime,
      highImpact: Boolean(i.highImpact),
      impactDescription: i.impactDescription || '',
    }))
    .sort((a, b) => String(b.startDateTime).localeCompare(String(a.startDateTime)));

  const data = {
    configured: true,
    mock: false,
    services,
    degradedServices: services.filter((s) => s.degraded),
    activeIssues,
    incidentCount: activeIssues.filter((i) => i.classification === 'incident').length,
    advisoryCount: activeIssues.filter((i) => i.classification === 'advisory').length,
    fetchedAt: new Date().toISOString(),
  };

  healthCache = { data, fetchedAt: Date.now() };
  return data;
}
