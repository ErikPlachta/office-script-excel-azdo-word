# MVP Validation Tests

Validate assumptions before building. Run in order — later tests depend on earlier ones.

## Test Matrix

| Test | File | Platform | Validates | Depends On |
|------|------|----------|-----------|------------|
| 1 | `TEST1_adoFetch.ts` | Excel Online | Office Scripts enabled, `fetch()` works, ADO PAT auth | — |
| 2 | `TEST2_tableOps.ts` | Excel Online | Named table create/write/read | — |
| 3 | `TEST3_activeRow.ts` | Excel Online | Active cell → table row extraction | Test 2 |
| 4 | `TEST4_wordAvailability.ts` | Word Online | Automate tab exists | — |
| 5 | `TEST5_wordGraphAuth.ts` | Word Online | `fetch()` + Graph implicit auth | Test 4 |

## Decision Tree

```
Test 1 FAIL (fetch blocked) → STOP. Office Scripts can't call ADO. Entire approach dead.
Test 1 FAIL (401)           → PAT issue. Fix and retry.
Test 1 PASS                 → Excel-ADO bridge confirmed. Continue.

Test 4 FAIL (no Automate)   → Word Scripts unavailable. Rearchitect doc generation.
Test 5 FAIL (fetch blocked) → Word can't call Graph. Rearchitect doc generation.
Test 5 FAIL (401 on Graph)  → No implicit auth. Rearchitect doc generation.
Test 5 PASS                 → Original plan viable.
```

## Rearchitect Options (if Tests 4/5 fail)

1. **Power Automate** — manually triggered flow reads Excel payload, populates Word template, saves renamed copy. Simplest fix.
2. **Excel-side doc gen** — Office Script in Excel generates `.docx` via base64/XML manipulation. Complex but no extra systems.
3. **Power Automate minimal** — Excel script does all ADO work; single PA flow handles only the Word template fill + save.

## Setup

Before running, you need:
- [ ] ADO Personal Access Token with **Work Items (Read)** scope
- [ ] ADO organization name and project name
- [ ] An Excel workbook open in Excel Online (browser, not desktop)
- [ ] A Word doc open in Word Online (for tests 4-5)
