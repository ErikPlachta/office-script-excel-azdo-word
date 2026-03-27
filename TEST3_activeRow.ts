/**
 * TEST 3: Active Cell Row Extraction from Named Table
 * 
 * VALIDATES:
 *   - Detecting which table row the user's cursor is on
 *   - Reading row data from a named table by cursor position
 *   - This is the mechanism for "select a ticket" in the real workflow
 * 
 * PREREQUISITE: Run TEST 2 first (creates TestTable with sample data)
 * 
 * SETUP:
 *   1. Run Test 2 to create TestTable
 *   2. Click on any cell within the table body (row 2, 3, or 4 — not header)
 *   3. Automate tab → New Script → paste this → Run
 * 
 * PASS: E1 shows the selected row's data (e.g., "Selected: 10001 | Implement login flow | Active")
 * FAIL SCENARIOS:
 *   - "TestTable not found" → Run Test 2 first
 *   - "Cursor not in table body" → Click inside a data row, not header or outside
 */
async function main(workbook: ExcelScript.Workbook) {
  const cell = workbook.getActiveCell();
  const sheet = cell.getWorksheet();

  sheet.getRange("E1:E3").clear();

  const table = workbook.getTable("TestTable");
  if (!table) {
    sheet.getRange("E1").setValue("ERROR: TestTable not found. Run Test 2 first.");
    return;
  }

  const tableRange = table.getRangeBetweenHeaderAndTotal();
  const tableStartRow = tableRange.getRowIndex();
  const activeRow = cell.getRowIndex();
  const relativeRow = activeRow - tableStartRow;

  if (relativeRow < 0 || relativeRow >= tableRange.getRowCount()) {
    sheet.getRange("E1").setValue("ERROR: Cursor not in table body. Click a data row first.");
    return;
  }

  const rowValues = tableRange.getRow(relativeRow).getValues()[0];
  sheet.getRange("E1").setValue("Selected: " + rowValues.join(" | "));
  sheet.getRange("E2").setValue("Row index: " + relativeRow);
  sheet.getRange("E3").setValue("TEST 3 PASSED");
}
