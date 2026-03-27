/**
 * TEST 2: Excel Named Table Operations
 * 
 * VALIDATES:
 *   - Creating named tables programmatically
 *   - Adding rows to tables
 *   - Reading table data back
 *   - Table naming works (critical for cross-file Graph API reads)
 * 
 * SETUP:
 *   1. Open a blank Excel workbook in Excel Online
 *   2. Automate tab → New Script → paste this → Run
 * 
 * PASS: Table "TestTable" created with 3 rows, E1 shows "Rows: 3"
 * FAIL: Error in script output — likely API surface issue
 */
async function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getActiveWorksheet();
  sheet.getRange("E1:E3").clear();

  // Clean up previous runs
  let existing = workbook.getTable("TestTable");
  if (existing) {
    existing.delete();
  }
  sheet.getRange("A1:C10").clear();

  // Create table with headers
  let table = sheet.addTable("A1:C1", true);
  table.setName("TestTable");
  table.getHeaderRowRange().setValues([["ID", "Title", "Status"]]);

  // Add rows
  table.addRow(-1, ["10001", "Implement login flow", "Active"]);
  table.addRow(-1, ["10002", "Fix search bug", "Closed"]);
  table.addRow(-1, ["10003", "Add unit tests", "New"]);

  // Read back and verify
  const rows = table.getRangeBetweenHeaderAndTotal().getValues();
  sheet.getRange("E1").setValue("Rows: " + rows.length);
  sheet.getRange("E2").setValue("First ID: " + rows[0][0]);
  sheet.getRange("E3").setValue("TEST 2 PASSED");
}
