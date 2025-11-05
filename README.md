# SAE Narrative Template Filler

## Overview
This script automatically fills the SAE Narrative Template with patient data from the Excel file.

## Files
- **fill_narrative.py** - Main script to fill the narrative template
- **ae_sdtm.xlsx** - Source data file with adverse event information
- **061 SAE Narrative Template_8.17.22.docx** - Original template
- **Filled_Narrative_C-906289-002-0086-003.docx** - Generated output for first patient

## Usage

### Setup (one-time)
```bash
# Create virtual environment
python3 -m venv venv

# Activate virtual environment
source venv/bin/activate

# Install dependencies
pip install pandas openpyxl python-docx
```

### Run the script
```bash
source venv/bin/activate
python fill_narrative.py
```

## Data Mapping

### Successfully Filled Fields (from Excel)
The script fills the following fields from the ae_sdtm.xlsx file:

**Table - Right Column:**
1. ✅ Narrative Classification - Derived from serious event criteria
2. ❌ Treatment Group - **[N/A]** (not in Excel file)
3. ✅ SAE Case Number - From "Sponsor-Defined Identifier" (Column 5)
4. ✅ Preferred Term - From "Dictionary-Derived Term" (Column 9)
5. ✅ Verbatim Term - From "Reported Term for the Adverse Event" (Column 6)
6. ✅ Onset Date - From "Start Date/Time of Adverse Event" (Column 31)
7. ✅ Study Day - From "Study Day of Start of Adverse Event" (Column 33)
8. ✅ Serious Criteria - Derived from columns 23-28
9. ✅ Severity - From "Standard Toxicity Grade" (Column 29)
10. ✅ Relationship - From "Causality" (Column 21)
11. ✅ Action Taken - From "Action Taken with Study Treatment" (Column 20)
12. ✅ Outcome - From "Outcome of Adverse Event" (Column 22)

**Narrative Text:**
- ✅ Subject ID - From "Unique Subject Identifier"
- ✅ Study ID - From "Study Identifier"
- ✅ Preferred Term - From "Dictionary-Derived Term"
- ✅ Onset Date - From "Start Date/Time of Adverse Event"
- ✅ Study Day - From "Study Day of Start of Adverse Event"
- ✅ Severity (Grade) - From "Standard Toxicity Grade"
- ✅ Causality - From "Causality" (converted to narrative text)
- ✅ Action Taken - From "Action Taken with Study Treatment" (converted to sentence)

### Fields Marked as [N/A] (not in Excel)
These fields require additional data sources:
- Age
- Race
- Sex/Gender
- Treatment Group (placebo/active drug)
- Medical History
- Concomitant Medications
- Study Drug Start Date
- Last Dose Date
- Alternative Etiology

## Patient Data Used (First Patient)

**Subject ID:** C-906289-002-0086-003

**Adverse Events (4 total):**
1. Back pain (UPPER BACK PAIN)
   - Onset: 08 June 2023 (Day 29)
   - Severity: Grade 1
   - Serious: No
   - Causality: NOT RELATED
   - Action: DOSE NOT CHANGED
   - Outcome: NOT RECOVERED/NOT RESOLVED

2. Pain in extremity (PAIN-LEFT ARM)
   - Onset: 28 July 2023 (Day 79)
   - Severity: Grade 1
   - Serious: No
   - Causality: NOT RELATED
   - Action: DOSE NOT CHANGED
   - Outcome: RECOVERED/RESOLVED

3. Pruritus (PRURITUS)
   - Onset: 28 July 2023 (Day 79)
   - Severity: Grade 1
   - Serious: No
   - Causality: NOT RELATED
   - Action: DOSE NOT CHANGED
   - Outcome: RECOVERED/RESOLVED

4. Macule (MACULE-LEFT POSTERIOR ELBOW)
   - Onset: 29 July 2023 (Day 80)
   - Severity: Grade 1
   - Serious: No
   - Causality: NOT RELATED
   - Action: DOSE NOT CHANGED
   - Outcome: RECOVERED/RESOLVED

## Notes
- The script uses the first adverse event (Back pain) as the primary event for the narrative
- All dates are formatted as "dd Month yyyy" (e.g., "08 June 2023")
- Causality is converted to narrative text (e.g., "NOT RELATED" → "not related")
- Action taken is converted to complete sentences
- Fields not available in the Excel file are filled with **[N/A]**

