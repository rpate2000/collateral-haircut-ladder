# Collateral Haircut Ladder

**Decision:** Is the modeled USD 200M collateral requirement still covered after correlated mark shocks, extra haircuts, and an equity eligibility removal? Which issuer-pool caps make gross market value misleading?

## Result preview

[Open the standalone interactive demo](https://rydham-analytics-previews-0100.vercel.app/collateral-haircut-ladder/)

![Recognized collateral falls from $230.00M to $196.11M against a $200M requirement.](./preview.svg)

Excel model output preview, not a native screenshot. The combined stress turns a $30.00M surplus into a $3.89M shortfall.

**[Open the formula-driven Excel workbook](Collateral-Haircut-Ladder.xlsx).** The Decision sheet’s six amber inputs govern observation day, collateral requirement, incremental haircut, risky-asset price shock, issuer cap, and equity exclusion. “What changed?” compares current values against frozen baseline controls, and the chart shows the gap between eligible and recognized value per issuer pool. Copy C5:C10 to B5:B10 to reset. A desktop spreadsheet engine must recalculate formulas after edits. If spreadsheet preview shows cached values, download the file to edit.

| USD | Baseline | Higher haircut and price shock; equity excluded |
| --- | ---: | ---: |
| Gross marked value | 294,311,394.61 | 294,311,394.61 |
| Eligible after haircut | 255,619,768.40 | 196,108,088.62 |
| Recognized after issuer cap | 230,000,000.00 | 196,108,088.62 |
| Surplus / shortfall | +30,000,000.00 | −3,891,911.38 |

The illustrated baseline uses day 119, $200M required, +2 percentage points of haircut, 3% credit/equity mark shock and a 23%-of-requirement cap per issuer pool. The joint stress uses +8 percentage points, a 15% shock and no eligible equity, holding requirement and cap fixed. The gross line is the *unshocked* snapshot in both columns. Changing only the price shock to 18% lowers eligible value while leaving recognized value unchanged because all pools remain capped.

### Regenerate and verify

```bash
python -m pip install numpy xlsxwriter openpyxl
python build.py                 # audit full corpus and regenerate workbook
python build.py --audit-only    # audit without rewriting workbook
```

- **Data grain:** 500 fictional desks × 100 distinct slots × 120 observations = 6,000,000 position-day facts. Each position links to one class and issuer pool; dated marks vary with class, desk, and slot, including a late equity shock. Values are integer cents through aggregation. All 3,000 class/pool/day sums independently agree with masked sums. Corpus checksum: **3,513,654,353,064 cents**.
- **Excel modeling:** `Collateral-Haircut-Ladder.xlsx` uses INDEX, SUMIF, MIN and validated inputs to separate gross marks, valuation/eligibility stress and the concentration gate. Source is the complete corpus’s 3,000 auditable grouped totals, not a claim that Excel loads six million rows.
- **Python data QA:** `build.py` audits every aggregate, checks all six independent input changes, stress arithmetic, exact workbook snapshot read-back and the workbook’s formulas, validation rules and cached baseline totals. LibreOffice was unavailable here; workbook structure and cached formula outputs were verified programmatically, not in native Excel or LibreOffice.
- **Limits:** Entirely fictional, one currency, simplified issuer pools and policy. No employer or client inputs, real margin agreements, credit advice, or production-work claim.
