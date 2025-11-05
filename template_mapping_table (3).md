# Narrative Template to Excel Column Mapping Table

| # | Template Field/Blank | Excel Column Name | Column # | Notes |
|---|---------------------|-------------------|----------|-------|
| **TABLE - RIGHT COLUMN** |
| 1 | Narrative Classification | No direct mapping | - | Derive from: Serious Event (19), Results in Death (25), Action Taken (20) |
| 2 | Treatment Group | NOT IN FILE | - | Need randomization/treatment data |
| 3 | SAE Case Number | Sponsor-Defined Identifier | 5 | Or use Sequence Number (4) |
| 4 | Preferred Term | Dictionary-Derived Term | 9 | |
| 4 | (Verbatim Term) | Reported Term for the Adverse Event | 6 | |
| 5 | Onset Date | Start Date/Time of Adverse Event | 31 | |
| 5 | (Study Day) | Study Day of Start of Adverse Event | 33 | |
| 6 | Serious Criteria | Multiple columns | 23-28 | Congenital Anomaly (23), Disability (24), Death (25), Hospitalization (26), Life Threatening (27), Other Important (28) |
| 7 | Severity | Standard Toxicity Grade | 29 | |
| 8 | Relationship to Study Drug | Causality | 21 | |
| 9 | Action Taken with Study Drug | Action Taken with Study Treatment | 20 | |
| 10 | Event Outcome | Outcome of Adverse Event | 22 | |
| **NARRATIVE TEXT** |
| 11 | Subject XXXX-XXX | Unique Subject Identifier | 3 | |
| 12 | [xx]-year-old | NOT IN FILE | - | Need demographics data |
| 13 | [a/an] | NOT IN FILE | - | Derive from age |
| 14 | [Race] | NOT IN FILE | - | Need demographics data |
| 15 | [male/female] | NOT IN FILE | - | Need demographics data |
| 16 | Study C-935788-061 | Study Identifier | 1 | Actual value: C-906289-002 |
| 17 | [placebo/fostamatinib] | NOT IN FILE | - | Need treatment/randomization data |
| 18 | [xxx] (medical history) | NOT IN FILE | - | Need medical history data |
| 19 | [medication preferred terms] | NOT IN FILE | - | Need concomitant medication data |
| 20 | [dd Month yyyy] (study drug start) | NOT IN FILE | - | Need exposure/dosing data |
| 21 | [dd Month yyyy] (last dose) | NOT IN FILE | - | Need exposure/dosing data |
| 22 | [Preferred Term] (SAE heading) | Dictionary-Derived Term | 9 | Same as row 4 |
| 23 | [dd Month yyyy] (SAE onset) | Start Date/Time of Adverse Event | 31 | Same as row 5 |
| 24 | (Day xx) | Study Day of Start of Adverse Event | 33 | Same as row 5 |
| 25 | Grade xx | Standard Toxicity Grade | 29 | Same as row 7 |
| 26 | [event preferred term in bold] | Dictionary-Derived Term | 9 | Same as row 4 |
| 27 | [Study Drug Action Taken statement] | Action Taken with Study Treatment | 20 | Same as row 9; convert to sentence |
| 28 | [preferred term] (investigator assessment) | Dictionary-Derived Term | 9 | Same as row 4 |
| 29 | [severity] in intensity | Standard Toxicity Grade | 29 | Same as row 7 |
| 30 | [possibly/probably/unlikely/not] related | Causality | 21 | Same as row 8 |
| 31 | [alternative etiology] | NOT IN FILE | - | May need narrative text or case forms |

## Summary
- **11 blanks** can be filled from ae_sdtm.xlsx
- **12 blanks** require additional data sources (demographics, treatment, dosing, medical history, conmed)
- **8 blanks** are repeated values from earlier in the template
