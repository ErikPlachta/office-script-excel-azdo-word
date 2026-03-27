/**
 * TEST 1: ADO API Fetch from Excel Office Scripts
 * 
 * VALIDATES:
 *   - Office Scripts enabled in tenant
 *   - fetch() to external URLs works (not blocked by tenant/network policy)
 *   - ADO PAT authentication works
 *   - WIQL query returns results
 * 
 * SETUP:
 *   1. Open any Excel workbook in Excel Online (browser)
 *   2. Go to Automate tab → New Script
 *   3. Paste this entire script, replacing the contents
 *   4. Update YOUR_ORG, YOUR_PROJECT, YOUR_PAT below
 *   5. Click Run
 * 
 * PASS: A1 = "Status: 200", A2 = comma-separated work item IDs
 * FAIL SCENARIOS:
 *   - No Automate tab → Office Scripts not enabled (admin must enable)
 *   - fetch() throws → tenant blocks external calls (deal-breaker)
 *   - Status 401 → PAT invalid or expired
 *   - Status 404 → org or project name wrong
 *   - Status 203 → PAT lacks scope (needs Work Items Read)
 */
async function main(workbook: ExcelScript.Workbook) {
  // ── CONFIG: Update these three values ──
  const org = "YOUR_ORG";
  const project = "YOUR_PROJECT";
  const pat = "YOUR_PAT";
  // ────────────────────────────────────────

  const sheet = workbook.getActiveWorksheet();
  sheet.getRange("A1:A5").clear();

  const url = `https://dev.azure.com/${org}/${project}/_apis/wit/wiql?api-version=7.1`;
  const body = JSON.stringify({
    query:
      "SELECT [System.Id], [System.Title] FROM workitems WHERE [System.WorkItemType] = 'User Story' ORDER BY [System.Id] DESC",
  });

  try {
    const resp = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: "Basic " + btoa(":" + pat),
      },
      body: body,
    });

    const data = (await resp.json()) as {
      workItems?: { id: number }[];
      message?: string;
    };

    sheet.getRange("A1").setValue("Status: " + resp.status);

    if (resp.status !== 200) {
      sheet.getRange("A2").setValue("Error: " + (data.message ?? "unknown"));
      return;
    }

    const ids: number[] =
      data.workItems?.map((w) => w.id).slice(0, 5) ?? [];
    sheet.getRange("A2").setValue("IDs: " + ids.join(", "));
    sheet.getRange("A3").setValue("Total results: " + (data.workItems?.length ?? 0));
    sheet.getRange("A4").setValue("TEST 1 PASSED");
  } catch (e) {
    sheet.getRange("A1").setValue("FETCH FAILED");
    sheet.getRange("A2").setValue(String(e));
    sheet.getRange("A3").setValue("This likely means tenant blocks external fetch calls.");
  }
}
