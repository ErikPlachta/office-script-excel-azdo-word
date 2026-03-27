/**
 * TEST 4: Word Online Office Scripts Availability Check
 * 
 * THIS IS A MANUAL TEST — no script to run.
 * 
 * Word Online Office Scripts (Automate tab) is in limited rollout / preview
 * as of early-to-mid 2025. This test determines if your tenant has access,
 * which is a prerequisite for the Word-side automation in the plan.
 * 
 * STEPS:
 *   1. Open any .docx file in Word Online (browser — NOT desktop app)
 *   2. Look at the ribbon tabs: Home, Insert, Draw, Design, Layout, References, Review, View...
 *   3. Check: Is there an "Automate" tab?
 * 
 * RESULT A — "Automate" tab IS present:
 *   ✓ Word Office Scripts available in your tenant
 *   → Proceed to Test 5 to validate fetch/Graph capabilities
 * 
 * RESULT B — "Automate" tab is NOT present:
 *   ✗ Word Office Scripts not available in your tenant
 *   → The plan's Word-side script (populateDoc.ts) cannot work as designed
 *   → Architecture must change: doc generation needs to move to Excel side
 *     or use Power Automate as the bridge
 * 
 * ADDITIONAL CHECK (if Automate tab exists):
 *   1. Click Automate tab
 *   2. Click "New Script"
 *   3. Verify the code editor opens without errors
 *   4. Note: Word Office Scripts use a different API surface than Excel
 *      (Word.RequestContext vs ExcelScript.Workbook)
 * 
 * RECORD YOUR RESULT:
 *   Automate tab present: [ YES / NO ]
 *   Code editor opens:    [ YES / NO ]
 *   Date checked:         ___________
 *   Tenant:               ___________
 */
