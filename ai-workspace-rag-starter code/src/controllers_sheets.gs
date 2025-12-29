/**
 * controllers_sheets.gs — Sheets handlers
 */

function handleGenerateDashboardInsights() {
  try {
    const metrics = SheetsDashboard.getMetrics_();
    const changes = SheetsDashboard.computeChanges_(metrics);
    const prompt = Prompts.dashboardInsightsPrompt(metrics, changes);
    const insight = Gemini.generateText(prompt, { maxChars: 2000, retries: 2 });
    SpreadsheetApp.getUi().alert(insight);
  } catch (err) {
    Utils.log_('sheets_insights_error', { message: err.message });
    SpreadsheetApp.getUi().alert('Unable to generate insights. Ensure a "Metrics" sheet exists with headers: Week, Users, Revenue, Conversions.');
  }
}

const SheetsDashboard = (() => {
  function getMetrics_() {
    const sh = SpreadsheetApp.getActive().getSheetByName('Metrics');
    if (!sh) throw new Error('Metrics sheet not found.');
    const values = sh.getDataRange().getValues();
    values.shift(); // headers
    return values.map(r => ({
      week: r[0],
      users: Number(r[1]),
      revenue: Number(r[2]),
      conversions: Number(r[3])
    }));
  }

  function computeChanges_(rows) {
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const prev = rows[i - 1], curr = rows[i];
      out.push({
        week: curr.week,
        users: curr.users,
        revenue: curr.revenue,
        conversions: curr.conversions,
        usersChange: curr.users - prev.users,
        revenueChange: curr.revenue - prev.revenue,
        conversionsChange: curr.conversions - prev.conversions
      });
    }
    return out;
  }

  return { getMetrics_, computeChanges_ };
})();
