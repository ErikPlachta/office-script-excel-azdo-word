/**
 * TEST 5: Word Office Scripts — fetch() and Graph API Auth Test
 * 
 * VALIDATES:
 *   - Can Word Office Scripts call fetch() at all?
 *   - Does Graph API auth work implicitly (delegated token)?
 *   - Can Word script read Excel workbook data via Graph?
 * 
 * PREREQUISITE: Test 4 passed (Automate tab exists in Word Online)
 * 
 * SETUP:
 *   1. Open any .docx in Word Online → Automate tab → New Script
 *   2. Paste this script
 *   3. If running Test B, replace YOUR_WORKBOOK_FILE_ID with the actual
 *      file ID of your Excel workbook from OneDrive/SharePoint URL
 *   4. Run
 * 
 * EXPECTED OUTCOMES (most likely to least likely):
 * 
 *   OUTCOME 1 — fetch() throws entirely:
 *     → Word Scripts sandbox blocks external calls
 *     → Word-side automation is dead. Must rearchitect.
 * 
 *   OUTCOME 2 — Graph /me returns 401:
 *     → fetch() works but no implicit OAuth token
 *     → Graph bridge from Word is dead without explicit auth
 *     → Must rearchitect (Power Automate or Excel-side doc gen)
 * 
 *   OUTCOME 3 — Graph /me returns 200, table read returns 401/403:
 *     → Implicit auth exists but scoped; can't read other files
 *     → Might need admin consent or different Graph scope
 * 
 *   OUTCOME 4 — Both return 200:
 *     → Full implicit auth works. Original plan is viable. (Unlikely but ideal.)
 * 
 * NOTE ON WORD OFFICE SCRIPTS API:
 *   Word scripts use Word.RequestContext, not ExcelScript.Workbook.
 *   The API surface is different from Excel Office Scripts.
 *   If the editor shows type errors on Word.RequestContext, it may
 *   indicate the tenant has Excel-only Office Scripts support.
 */
async function main(context: Word.RequestContext) {
  const body = context.document.body;

  // ── TEST A: Can fetch() reach Graph API at all? ──
  body.insertParagraph("── TEST 5A: Graph /me fetch ──", "End");
  try {
    const resp = await fetch("https://graph.microsoft.com/v1.0/me");
    const data = await resp.json();
    body.insertParagraph("Status: " + resp.status, "End");
    if (resp.status === 200) {
      body.insertParagraph("Name: " + data.displayName, "End");
      body.insertParagraph("5A RESULT: Implicit auth WORKS", "End");
    } else {
      body.insertParagraph(
        "Error: " + (data.error?.message ?? JSON.stringify(data)),
        "End"
      );
      body.insertParagraph("5A RESULT: fetch works, auth FAILS", "End");
    }
  } catch (e) {
    body.insertParagraph("FETCH THREW: " + String(e), "End");
    body.insertParagraph("5A RESULT: fetch() BLOCKED in Word Scripts", "End");
  }

  // ── TEST B: Can we read Excel workbook table via Graph? ──
  body.insertParagraph("", "End");
  body.insertParagraph("── TEST 5B: Graph Excel table read ──", "End");

  // Replace with your actual workbook file ID (from OneDrive URL or Graph Explorer)
  const fileId = "YOUR_WORKBOOK_FILE_ID";

  if (fileId === "YOUR_WORKBOOK_FILE_ID") {
    body.insertParagraph("SKIPPED: Replace YOUR_WORKBOOK_FILE_ID first", "End");
  } else {
    try {
      const resp2 = await fetch(
        `https://graph.microsoft.com/v1.0/me/drive/items/${fileId}/workbook/tables/TestTable/rows`
      );
      const data2 = await resp2.json();
      body.insertParagraph("Status: " + resp2.status, "End");
      if (resp2.status === 200) {
        const rowCount = data2.value?.length ?? 0;
        body.insertParagraph("Table rows: " + rowCount, "End");
        body.insertParagraph("5B RESULT: Cross-file read WORKS", "End");
      } else {
        body.insertParagraph(
          "Error: " + (data2.error?.message ?? JSON.stringify(data2)),
          "End"
        );
        body.insertParagraph("5B RESULT: Cross-file read FAILS", "End");
      }
    } catch (e) {
      body.insertParagraph("FETCH THREW: " + String(e), "End");
      body.insertParagraph("5B RESULT: fetch() BLOCKED for Graph workbook calls", "End");
    }
  }

  body.insertParagraph("", "End");
  body.insertParagraph("── TEST 5 COMPLETE ──", "End");

  await context.sync();
}
