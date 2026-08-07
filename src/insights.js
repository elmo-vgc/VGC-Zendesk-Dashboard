/**
 * Produces the written sections of the Word report from ticket counts.
 * Deterministic template only — AI generation was removed intentionally.
 */
export async function generateInsights(metrics, customerName, periodLabel) {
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
