import os
import json
import re
from datetime import datetime
from docx import Document
from config import Patients_path, GENERATED_OUTPUTS, CES_path, WES_path, WES_MITO_path, CES_MITO_path

def get_template_paths(template_type):
    """Get the full paths of all template documents based on template type."""
    # Select the appropriate path based on template type
    if template_type.upper() == "CES":
        base_path = CES_path
    elif template_type.upper() == "WES":
        base_path = WES_path
    elif template_type.upper() == "WES_MITO":
        base_path = WES_MITO_path
    elif template_type.upper() == "CES_MITO":
        base_path = CES_MITO_path
    
    # Get all docx files in the folder
    template_paths = []
    if os.path.exists(base_path):
        for file in os.listdir(base_path):
            if file.endswith('.docx') and template_type.upper() in file.upper():
                template_paths.append(os.path.join(base_path, file))
    
    return template_paths

def normalize_text(text):
    if not isinstance(text, str):
        return text
    # Replace multiple spaces with single space
    text = re.sub(r'\s+', ' ', text)
    # Fix common encoding issues
    text = text.replace('Ã©', 'é')
    # Normalize spaces after commas
    text = re.sub(r',\s*', ', ', text)
    return text.strip()

def process_patient_json(patient_json_path, output_path):
    """Process a single patient JSON file."""
    # Extract patient ID from filename
    patient_id = os.path.basename(patient_json_path).split('_')[0]
    
    # Load the JSON file
    try:
        with open(patient_json_path, 'r') as f:
            patient_data = json.load(f)
    except Exception as e:
        print(f"Error loading {patient_json_path}: {str(e)}")
        return
    
    # Normalize text in patient data
    patient_data = {k: normalize_text(v) for k, v in patient_data.items()}
    
    # Add today's date for special placeholders
    today_date = datetime.now().strftime("%d-%b-%Y")  # Format: 19-Apr-2025
    patient_data["Todays_date"] = today_date
    patient_data["Today_date"] = today_date
    patient_data["Todays_Date"] = today_date
    
    # Handle Age placeholder by combining Years, Months, and Days
    age_str = ""
    if patient_data.get("Age_Years") not in [None, "", "null"]:
        age_str += f"{patient_data['Age_Years']}"
    
    if patient_data.get("Age_Months") not in [None, "", "null"]:
        if age_str:
            age_str += f" {patient_data['Age_Months']}"
        else:
            age_str += f"{patient_data['Age_Months']}"
    
    if patient_data.get("Age_Days") not in [None, "", "null"]:
        if age_str:
            age_str += f" {patient_data['Age_Days']}"
        else:
            age_str += f"{patient_data['Age_Days']}"
    
    patient_data["Age"] = age_str
    
    # Get template type
    template_type = patient_data.get("Template_Type")
    if not template_type:
        print(f"Template_Type not found in {patient_json_path}")
        return
    
    # Get template paths
    template_paths = get_template_paths(template_type)
    if not template_paths:
        print(f"No templates found for type: {template_type}")
        return
    
    # Extract batch name from directory structure
    batch_folder = os.path.basename(os.path.dirname(patient_json_path))
    
    # Create batch-specific output directory
    batch_output_path = os.path.join(output_path, batch_folder)
    os.makedirs(batch_output_path, exist_ok=True)
    
    # Create patient-specific folder inside the batch folder
    patient_output_path = os.path.join(batch_output_path, patient_id)
    os.makedirs(patient_output_path, exist_ok=True)
    
    # Import the placeholder replacement function
    from Changes.placeholder_changes import replace_placeholders
    
    # Process each template document
    for template_path in template_paths:
        template_name = os.path.basename(template_path).replace('.docx', '')
        
        # Process document
        document = Document(template_path)
        
        # Replace placeholders
        replace_placeholders(document, patient_data)
        
        # Save processed document with template name included in patient-specific folder
        output_file = os.path.join(patient_output_path, f"{template_name}.docx")
        document.save(output_file)
        print(f"Processed {patient_id} using {template_name} template")

def process_all_patient_jsons(patients_path, output_path):
    """Process all patient JSON files in the patients_path directory and subdirectories."""
    # Walk through all directories and subdirectories
    for root, dirs, files in os.walk(patients_path):
        for file in files:
            # Process only JSON files with _PID.json naming pattern
            if file.endswith('_PID.json'):
                patient_json_path = os.path.join(root, file)
                print(f"Processing {patient_json_path}")
                process_patient_json(patient_json_path, output_path)

def main():
    # Create output directory if it doesn't exist
    os.makedirs(GENERATED_OUTPUTS, exist_ok=True)
    
    # Process all patient JSON files
    print(f"Looking for patient JSONs in {Patients_path}")
    process_all_patient_jsons(Patients_path, GENERATED_OUTPUTS)
    print("Processing complete!")

if __name__ == "__main__":
    main()
