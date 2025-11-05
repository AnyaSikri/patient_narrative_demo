"""
Script to fill SAE Narrative Template with patient data from Excel file
"""
import pandas as pd
from docx import Document
from datetime import datetime

def get_patient_data(excel_file, subject_id):
    """Extract data for a specific patient from Excel file"""
    df = pd.read_excel(excel_file)
    patient_data = df[df['Unique Subject Identifier'] == subject_id]
    return patient_data

def format_date(date_val):
    """Format date to 'dd Month yyyy' format"""
    if pd.isna(date_val):
        return '[N/A]'
    try:
        if isinstance(date_val, str):
            date_obj = pd.to_datetime(date_val)
        else:
            date_obj = date_val
        return date_obj.strftime('%d %B %Y')
    except:
        return str(date_val)

def derive_narrative_classification(row):
    """Derive narrative classification based on serious event criteria"""
    if pd.notna(row.get('Results in Death')) and row.get('Results in Death') == 'Y':
        return 'Fatal SAE'
    elif pd.notna(row.get('Serious Event')) and row.get('Serious Event') == 'Y':
        return 'Non-fatal SAE'
    else:
        return 'Non-serious AE'

def get_serious_criteria(row):
    """Get all applicable serious criteria"""
    criteria = []
    if pd.notna(row.get('Congenital Anomaly or Birth Defect')) and row.get('Congenital Anomaly or Birth Defect') == 'Y':
        criteria.append('Congenital Anomaly')
    if pd.notna(row.get('Persist or Signif Disability/Incapacity')) and row.get('Persist or Signif Disability/Incapacity') == 'Y':
        criteria.append('Disability')
    if pd.notna(row.get('Results in Death')) and row.get('Results in Death') == 'Y':
        criteria.append('Death')
    if pd.notna(row.get('Requires or Prolongs Hospitalization')) and row.get('Requires or Prolongs Hospitalization') == 'Y':
        criteria.append('Hospitalization')
    if pd.notna(row.get('Is Life Threatening')) and row.get('Is Life Threatening') == 'Y':
        criteria.append('Life Threatening')
    if pd.notna(row.get('Other Medically Important Serious Event')) and row.get('Other Medically Important Serious Event') == 'Y':
        criteria.append('Other Important')
    
    return ', '.join(criteria) if criteria else 'None'

def convert_causality_to_text(causality):
    """Convert causality code to narrative text"""
    if pd.isna(causality):
        return '[N/A]'
    causality_map = {
        'NOT RELATED': 'not related',
        'UNLIKELY': 'unlikely related',
        'POSSIBLY': 'possibly related',
        'PROBABLY': 'probably related',
        'RELATED': 'related'
    }
    return causality_map.get(str(causality).upper(), str(causality))

def convert_action_taken_to_text(action):
    """Convert action taken code to narrative sentence"""
    if pd.isna(action):
        return '[N/A]'
    action_map = {
        'DOSE NOT CHANGED': 'The study drug dose was not changed',
        'DOSE REDUCED': 'The study drug dose was reduced',
        'DOSE INCREASED': 'The study drug dose was increased',
        'DRUG INTERRUPTED': 'The study drug was interrupted',
        'DRUG WITHDRAWN': 'The study drug was withdrawn',
        'NOT APPLICABLE': 'No action was taken'
    }
    return action_map.get(str(action).upper(), str(action))

def fill_table_cell(cell, text):
    """Fill a table cell with text"""
    # Clear existing content
    for paragraph in cell.paragraphs:
        paragraph.clear()
    # Add new text
    if not cell.paragraphs:
        cell.add_paragraph(text)
    else:
        cell.paragraphs[0].text = str(text)

def fill_narrative_template(template_path, patient_data, output_path):
    """Fill the narrative template with patient data"""
    doc = Document(template_path)
    
    # Get the first AE row (primary event for the narrative)
    first_ae = patient_data.iloc[0]
    
    # Extract key data
    subject_id = str(first_ae['Unique Subject Identifier'])
    study_id = str(first_ae['Study Identifier'])
    sae_number = str(first_ae['Sponsor-Defined Identifier'])
    preferred_term = str(first_ae['Dictionary-Derived Term'])
    verbatim_term = str(first_ae['Reported Term for the Adverse Event'])
    onset_date = format_date(first_ae['Start Date/Time of Adverse Event'])
    study_day = str(int(first_ae['Study Day of Start of Adverse Event'])) if pd.notna(first_ae['Study Day of Start of Adverse Event']) else '[N/A]'
    severity = str(int(first_ae['Standard Toxicity Grade'])) if pd.notna(first_ae['Standard Toxicity Grade']) else '[N/A]'
    causality = str(first_ae['Causality']) if pd.notna(first_ae['Causality']) else '[N/A]'
    action_taken = str(first_ae['Action Taken with Study Treatment']) if pd.notna(first_ae['Action Taken with Study Treatment']) else '[N/A]'
    outcome = str(first_ae['Outcome of Adverse Event']) if pd.notna(first_ae['Outcome of Adverse Event']) else '[N/A]'
    
    # Derived values
    narrative_class = derive_narrative_classification(first_ae)
    serious_criteria = get_serious_criteria(first_ae)
    
    # Determine if serious or not for proper terminology (SAE vs AE)
    is_serious = first_ae.get('Serious Event') == 'Y'
    event_type = 'SAE' if is_serious else 'AE'
    
    # Fill the table (assuming the first table in the document)
    if doc.tables:
        table = doc.tables[0]
        
        # The table has 2 columns: left (labels) and right (values to fill)
        # We need to fill the right column cells
        # Based on the template structure, fill each row
        
        # Row 1: Narrative Classification
        if len(table.rows) > 0:
            fill_table_cell(table.rows[0].cells[1], narrative_class)
        
        # Row 2: Treatment Group
        if len(table.rows) > 1:
            fill_table_cell(table.rows[1].cells[1], '[N/A]')
        
        # Row 3: SAE Case Number
        if len(table.rows) > 2:
            fill_table_cell(table.rows[2].cells[1], sae_number)
        
        # Row 4: Preferred Term (Verbatim)
        if len(table.rows) > 3:
            fill_table_cell(table.rows[3].cells[1], f'{preferred_term} ({verbatim_term})')
        
        # Row 5: Onset Date (Study Day)
        if len(table.rows) > 4:
            fill_table_cell(table.rows[4].cells[1], f'{onset_date} (Day {study_day})')
        
        # Row 6: Serious Criteria
        if len(table.rows) > 5:
            fill_table_cell(table.rows[5].cells[1], serious_criteria)
        
        # Row 7: Severity
        if len(table.rows) > 6:
            fill_table_cell(table.rows[6].cells[1], f'Grade {severity}')
        
        # Row 8: Relationship to Study Drug
        if len(table.rows) > 7:
            fill_table_cell(table.rows[7].cells[1], causality)
        
        # Row 9: Action Taken
        if len(table.rows) > 8:
            fill_table_cell(table.rows[8].cells[1], action_taken)
        
        # Row 10: Event Outcome
        if len(table.rows) > 9:
            fill_table_cell(table.rows[9].cells[1], outcome)
    
    # Now fill the narrative text placeholders
    # We'll replace bracketed placeholders in paragraphs
    replacements = {
        'Subject XXXX-XXX': f'Subject {subject_id}',  # Full subject ID with label
        'Subject XXXX-XX': f'Subject {subject_id}',  # Also handle 2-X pattern
        'XXXX-XXX': subject_id,  # Use full subject ID for traceability
        'XXXX-XX': subject_id,  # Also handle 2-X pattern
        '[xx]-year-old': '[N/A]-year-old',
        '[a/an]': '[N/A]',
        '[Race]': '[N/A]',
        '[male/female]': '[N/A]',
        'Study C-935788-061': f'Study {study_id}',
        'Study C935788061': f'Study {study_id}',  # Handle "Study C935788061" pattern
        'C-935788-061': study_id,
        'C935788061': study_id,  # Handle version without dashes
        '[placebo/fostamatinib]': '[N/A]',
        '[xxx]': '[N/A]',  # medical history
        '[medication preferred terms]': '[N/A]',
        '[Preferred Term in bold and title case]': preferred_term,
        '[Preferred Term]': preferred_term,
        'Day xx': f'Day {study_day}',
        'Grade xx': f'Grade {severity}',
        '[event preferred term in bold]': preferred_term,
        f'On [dd Month yyyy] (Day {study_day})': f'On {onset_date} (Day {study_day})',  # Specific AE onset context
        '[Study Drug Action Taken statement.]': convert_action_taken_to_text(action_taken) + '.',  # With period
        '[Study Drug Action Taken statement]': convert_action_taken_to_text(action_taken),
        '[dd Month yyyy]': '[N/A]',  # Generic date placeholder (study drug start and last dose dates)
        '[preferred term]': preferred_term,
        '[severity] in intensity': f'Grade {severity} in intensity',  # Fix intensity phrasing
        '[severity]': f'Grade {severity}',  # Just severity without "in intensity"
        '[possibly/probably/unlikely/not] related to study drug': f'{convert_causality_to_text(causality)} to study drug',
        '[possibly/probably/unlikely/not] related': convert_causality_to_text(causality),
        'and related ~or~ [possibly/probably/unlikely/not] related to study drug': f'and {convert_causality_to_text(causality)} to study drug',
        '[alternative etiology]': '[N/A]',
    }
    
    # Replace placeholders in all paragraphs
    for paragraph in doc.paragraphs:
        original_text = paragraph.text
        # Normalize non-breaking spaces to regular spaces for consistent replacement
        new_text = original_text.replace('\xa0', ' ')
        
        # First pass: replace all placeholders
        for key, value in replacements.items():
            if key in new_text:
                new_text = new_text.replace(key, str(value))
        
        # Second pass: Replace SAE with AE if this is a non-serious event
        if not is_serious:
            new_text = new_text.replace('SAE:', f'{event_type}:')
            new_text = new_text.replace('the SAE', f'the {event_type}')
            new_text = new_text.replace('this SAE', f'this {event_type}')
            new_text = new_text.replace(' SAE ', f' {event_type} ')
            new_text = new_text.replace('a SAE', f'a {event_type}')
        
        # Third pass: Clean up any duplicate "related" text and malformed phrases
        # Fix patterns like "related ~or~ not related related to study drug"
        new_text = new_text.replace('related ~or~ not related related to study drug', 'not related to study drug')
        new_text = new_text.replace('related ~or~ possibly related related to study drug', 'possibly related to study drug')
        new_text = new_text.replace('related ~or~ probably related related to study drug', 'probably related to study drug')
        new_text = new_text.replace('related ~or~ unlikely related related to study drug', 'unlikely related to study drug')
        # Fix patterns like "related ~or~ not related related"
        new_text = new_text.replace('related ~or~ not related related', 'not related')
        new_text = new_text.replace('related ~or~ possibly related related', 'possibly related')
        new_text = new_text.replace('related ~or~ probably related related', 'probably related')
        new_text = new_text.replace('related ~or~ unlikely related related', 'unlikely related')
        # Fix any remaining "related ~or~" patterns
        new_text = new_text.replace('related ~or~ not related', 'not related')
        new_text = new_text.replace('related ~or~ possibly related', 'possibly related')
        new_text = new_text.replace('related ~or~ probably related', 'probably related')
        new_text = new_text.replace('related ~or~ unlikely related', 'unlikely related')
        # Also fix if there's just duplicate "related"
        if 'related related' in new_text:
            new_text = new_text.replace('related related', 'related')
        
        # Apply the changes if text was modified
        if new_text != original_text:
            # Clear and rebuild paragraph with new text
            # Keep first run and clear the rest
            if paragraph.runs:
                paragraph.runs[0].text = new_text
                # Remove other runs
                for _ in range(len(paragraph.runs) - 1):
                    paragraph._element.remove(paragraph.runs[-1]._element)
    
    # Save the filled document
    doc.save(output_path)
    print(f"Narrative template filled successfully!")
    print(f"Output saved to: {output_path}")

def main():
    # Configuration
    excel_file = 'ae_sdtm.xlsx'
    template_file = '061 SAE Narrative Template_8.17.22.docx'
    subject_id = 'C-906289-002-0086-003'
    output_file = f'Filled_Narrative_{subject_id}.docx'
    
    print(f"Reading patient data for: {subject_id}")
    patient_data = get_patient_data(excel_file, subject_id)
    
    print(f"Found {len(patient_data)} adverse events for this patient")
    print("\nAdverse Events:")
    for idx, row in patient_data.iterrows():
        print(f"  - {row['Dictionary-Derived Term']} ({row['Reported Term for the Adverse Event']})")
    
    print(f"\nFilling narrative template...")
    fill_narrative_template(template_file, patient_data, output_file)
    
    print("\nKey data used:")
    first_ae = patient_data.iloc[0]
    print(f"  Subject ID: {first_ae['Unique Subject Identifier']}")
    print(f"  Study ID: {first_ae['Study Identifier']}")
    print(f"  Primary AE: {first_ae['Dictionary-Derived Term']}")
    print(f"  Onset Date: {format_date(first_ae['Start Date/Time of Adverse Event'])}")
    print(f"  Severity: Grade {int(first_ae['Standard Toxicity Grade']) if pd.notna(first_ae['Standard Toxicity Grade']) else 'N/A'}")

if __name__ == '__main__':
    main()

