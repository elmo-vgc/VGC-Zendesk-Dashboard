import { AzureOpenAI } from 'openai';

/**
 * Builds an Azure OpenAI client from environment configuration.
 */
function createAzureClient() {
  const endpoint = process.env.AZURE_AI_FOUNDRY_ENDPOINT || process.env.AZURE_OPENAI_ENDPOINT;
  const apiKey = process.env.AZURE_AI_FOUNDRY_API_KEY || process.env.AZURE_OPENAI_KEY;
  const deployment =
    process.env.AZURE_AI_FOUNDRY_DEPLOYMENT || process.env.AZURE_OPENAI_DEPLOYMENT;
  let apiVersion =
    process.env.AZURE_AI_FOUNDRY_API_VERSION ||
    process.env.AZURE_OPENAI_API_VERSION ||
    '2024-10-21';
  // "preview"/"latest" aren't valid for the deployments API path; use a GA value.
  if (apiVersion === 'preview' || apiVersion === 'latest') apiVersion = '2024-10-21';

  if (!endpoint || !apiKey || !deployment) {
    return null; // Insights are optional; caller falls back to a template.
  }

  const client = new AzureOpenAI({ endpoint, apiKey, apiVersion, deployment });
  return { client, deployment };
}

/**
 * Produces a plain-text summary of ticket counts for the model prompt.
 */
function metricsToText(metrics, customerName, periodLabel) {
  const { total, open, pending, hold, solved, closed, byPriority } = metrics;
  return [
    `Customer: ${customerName}`,
    `Reporting period: ${periodLabel}`,
    `Total tickets: ${total}`,
    `Open: ${open}`,
    `Pending: ${pending}`,
    `On hold: ${hold}`,
    `Solved: ${solved}`,
    `Closed: ${closed}`,
    `Tickets by priority: ${JSON.stringify(byPriority)}`,
  ].join('\n');
}

/**
 * Deterministic fallback used when Azure OpenAI is not configured or fails.
 */
function fallbackInsights(metrics, customerName, periodLabel) {
  const { total, solved, closed, open, pending } = metrics;
  const resolved = solved + closed;
  const summary =
    `During ${periodLabel}, ${customerName} logged ${total} support tickets, ` +
    `of which ${resolved} were resolved. ` +
    `${open} remain open and ${pending} are pending customer or agent action.`;
  return {
    executiveSummary: summary,
    trends: '',
    recommendations: 'Review any open and pending tickets to ensure timely follow-up.',
  };
}

/**
 * Generates written insights (executive summary, recommendations) from ticket
 * counts via Azure OpenAI, with a graceful fallback.
 */
export async function generateInsights(metrics, customerName, periodLabel) {
  const azure = createAzureClient();
  if (!azure) return fallbackInsights(metrics, customerName, periodLabel);

  const prompt = `You are a service delivery analyst writing a concise support ticket report for a customer.
Using ONLY the data below, write:
1. "executiveSummary": 3-4 sentence high-level overview of ticket activity (volume, resolved, open, pending).
2. "recommendations": 2-3 short, actionable recommendations.

Do NOT mention response times, resolution times, or SLA figures — that data is not provided.
Return strictly valid JSON with keys executiveSummary and recommendations. Do not invent numbers.

DATA:
${metricsToText(metrics, customerName, periodLabel)}`;

  try {
    const response = await azure.client.chat.completions.create({
      model: azure.deployment,
      messages: [
        { role: 'system', content: 'You write factual, professional support reports and reply only with JSON.' },
        { role: 'user', content: prompt },
      ],
      temperature: 0.3,
      response_format: { type: 'json_object' },
    });

    const content = response.choices[0]?.message?.content || '{}';
    const parsed = JSON.parse(content);
    return {
      executiveSummary:
        parsed.executiveSummary || fallbackInsights(metrics, customerName, periodLabel).executiveSummary,
      trends: '',
      recommendations: parsed.recommendations || '',
    };
  } catch (err) {
    console.error('Azure OpenAI insight generation failed:', err.message);
    return fallbackInsights(metrics, customerName, periodLabel);
  }
}
