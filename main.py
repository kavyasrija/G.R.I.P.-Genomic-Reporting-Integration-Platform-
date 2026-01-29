import os
import json
import re
from datetime import datetime
from docx import Document
from config import Patients_path, GENERATED_OUTPUTS, CES_path, WES_path, WES_MITO_path, CES_MITO_path
import argparse
import time
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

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
    output_batch_folder = os.path.join(output_path, batch_folder)
    os.makedirs(output_batch_folder, exist_ok=True)
    
    # Create patient-specific folder inside the batch folder
    output_patient_folder = os.path.join(output_batch_folder, patient_id)
    os.makedirs(output_patient_folder, exist_ok=True)
    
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
        output_file = os.path.join(output_patient_folder, f"{template_name}.docx")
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

def process_batch(batch_name):
    """
    1. Runs test_27_04_2025.py for the given batch_name.
    2. For each patient in Patients_path/batch_name:
        - Loads all *_Placeholder.json, *_PID.json, *_Render_Doc.json.
        - Determines Template_Type (from *_Placeholder.json) and selects the template docx from the right folder.
        - Replaces placeholders in the template docx using merged data from all JSONs.
        - Saves the processed document in the patient folder.
    """
    import subprocess
    import glob
    from Changes.placeholder_changes import replace_placeholders

    # 1. Run test_27_04_2025.py for the batch
    subprocess.run(["python", "test_27_04_2025.py", batch_name], check=False)

    batch_folder = os.path.join(Patients_path, batch_name)
    if not os.path.exists(batch_folder):
        print(f"Batch folder not found: {batch_folder}")
        return

    # Ensure output batch folder exists in GENERATED_OUTPUTS
    output_batch_folder = os.path.join(GENERATED_OUTPUTS, batch_name)
    os.makedirs(output_batch_folder, exist_ok=True)

    def merge_today_and_age_placeholders(data):
        # Add today's date for special placeholders
        today_date = datetime.now().strftime("%d-%b-%Y")  # Format: 19-Apr-2025
        data["Todays_date"] = today_date
        data["Today_date"] = today_date
        data["Todays_Date"] = today_date
        data["{Today_date}"] = today_date

        # Handle Age placeholder by combining Years, Months, and Days
        age_str = ""
        if data.get("Age_Years") not in [None, "", "null"]:
            age_str += f"{data['Age_Years']}"
        if data.get("Age_Months") not in [None, "", "null"]:
            if age_str:
                age_str += f" {data['Age_Months']}"
            else:
                age_str += f"{data['Age_Months']}"
        if data.get("Age_Days") not in [None, "", "null"]:
            if age_str:
                age_str += f" {data['Age_Days']}"
            else:
                age_str += f"{data['Age_Days']}"
        data["Age"] = age_str
        return data

    for patient_code in os.listdir(batch_folder):
        patient_dir = os.path.join(batch_folder, patient_code)
        if not os.path.isdir(patient_dir):
            continue

        # Find all three JSONs
        placeholder_json = glob.glob(os.path.join(patient_dir, f"{patient_code}_Placeholder.json"))
        pid_json = glob.glob(os.path.join(patient_dir, f"{patient_code}_PID.json"))
        render_json = glob.glob(os.path.join(patient_dir, f"{patient_code}_Render_Doc.json"))

        if not placeholder_json:
            print(f"No Placeholder JSON for {patient_code}")
            continue
        if not pid_json:
            print(f"No PID JSON for {patient_code}")
            continue
        if not render_json:
            print(f"No Render_Doc JSON for {patient_code}")
            continue

        # Load all JSONs and merge
        def load_json(path):
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                print(f"Error loading {path}: {e}")
                return {}

        # Always get Template_Type from Placeholder JSON
        placeholder_data = load_json(placeholder_json[0])
        template_type = placeholder_data.get("Template_Type", "")
        if not template_type:
            print(f"Template_Type missing in Placeholder JSON for {patient_code}")
            continue
        # Merge all JSONs for placeholder replacement
        data = {}
        data.update(placeholder_data)
        data.update(load_json(pid_json[0]))
        data.update(load_json(render_json[0]))
        data = merge_today_and_age_placeholders(data)

        # Determine template folder
        template_folder = None
        if "WES" in template_type.upper():
            template_folder = WES_path
        elif "CES" in template_type.upper():
            template_folder = CES_path
        elif "MITO" in template_type.upper() and "WES" in template_type.upper():
            template_folder = WES_MITO_path
        elif "MITO" in template_type.upper() and "CES" in template_type.upper():
            template_folder = CES_MITO_path
        else:
            print(f"Unrecognized Template_Type for {patient_code}: {template_type}")
            continue

        # Find the template docx
        template_docx = None
        for file in os.listdir(template_folder):
            if file.endswith('.docx') and template_type.upper() in file.upper():
                template_docx = os.path.join(template_folder, file)
                break
        if not template_docx:
            print(f"No matching template docx for {patient_code}: {template_type}")
            continue

        # Output patient folder in GENERATED_OUTPUTS
        output_patient_folder = os.path.join(output_batch_folder, patient_code)
        os.makedirs(output_patient_folder, exist_ok=True)

        # Replace placeholders in the template docx
        try:
            doc = Document(template_docx)
            replace_placeholders(doc, data)
            output_docx = os.path.join(output_patient_folder, f"{patient_code}_FINAL.docx")
            doc.save(output_docx)
            print(f"Processed and saved: {output_docx}")
        except Exception as e:
            print(f"Error processing {patient_code}: {e}")

class DocxHandler(FileSystemEventHandler):
    def __init__(self, batch_name):
        self.batch_name = batch_name
        self.input_word_dir = os.path.join("Input_Word", batch_name)
        self.placeholders_dir = os.path.join("Placeholders JSON", batch_name)
        self.generated_outputs_dir = os.path.join("GENERATED_OUTPUTS", batch_name)

    def report_exists(self, patient_id):
        # Looks for any *_FINAL.docx in GENERATED_OUTPUTS/<batch>/<patient_id>/
        patient_output_dir = os.path.join(self.generated_outputs_dir, patient_id)
        if not os.path.exists(patient_output_dir):
            return False
        for f in os.listdir(patient_output_dir):
            if f.endswith("_FINAL.docx"):
                return True
        return False

    def process_patient_if_ready(self, patient_id):
        import glob
        patient_dir = os.path.join(self.placeholders_dir, patient_id)
        required_files = [
            f"{patient_id}_Render_Doc.json",
            f"{patient_id}_PID.json",
            f"{patient_id}_Placeholder.json"
        ]
        all_exist = all(os.path.exists(os.path.join(patient_dir, f)) for f in required_files)
        if all_exist:
            if self.report_exists(patient_id):
                print(f"Report already exists for {patient_id}, skipping processing.")
                return
            print(f"All required JSONs found for {patient_id}. Processing...")
            try:
                process_batch(self.batch_name)
            except Exception as e:
                print(f"Error processing batch {self.batch_name}: {e}")
        else:
            print(f"Missing JSON files for {patient_id} in {patient_dir}. Skipping processing.")

    def on_created(self, event):
        self._handle_event(event)
    def on_deleted(self, event):
        self._handle_event(event)
    def on_modified(self, event):
        self._handle_event(event)

    def _handle_event(self, event):
        # Check all patients on any event in either watched folder
        self.check_all_patients()

    def check_all_patients(self):
        # Get all patient IDs from Input_Word/<batch_name>/*.docx and Placeholders JSON/<batch_name>/*
        patient_ids = set()
        # From docx files in Input_Word
        if os.path.exists(self.input_word_dir):
            for f in os.listdir(self.input_word_dir):
                if f.endswith('.docx'):
                    import re
                    match = re.match(r"([^[\s(]+)", f)
                    if match:
                        patient_ids.add(match.group(1))
        # From directories in Placeholders JSON
        if os.path.exists(self.placeholders_dir):
            for d in os.listdir(self.placeholders_dir):
                if os.path.isdir(os.path.join(self.placeholders_dir, d)):
                    patient_ids.add(d)
        for patient_id in patient_ids:
            # If patient folder doesn't exist in Placeholders JSON, create it and run test_27_04_2025.py to generate Render_Doc JSON
            patient_folder = os.path.join(self.placeholders_dir, patient_id)
            render_doc_path = os.path.join(patient_folder, f"{patient_id}_Render_Doc.json")
            if not os.path.exists(patient_folder):
                os.makedirs(patient_folder, exist_ok=True)
                import subprocess
                print(f"Created folder for patient {patient_id} in {patient_folder}, running test_27_04_2025.py to generate Render_Doc JSON...")
                subprocess.run(["python", "test_27_04_2025.py", self.batch_name], check=False)
            elif not os.path.exists(render_doc_path):
                import subprocess
                print(f"Render_Doc JSON missing for patient {patient_id} in {patient_folder}, running test_27_04_2025.py...")
                subprocess.run(["python", "test_27_04_2025.py", self.batch_name], check=False)
            self.process_patient_if_ready(patient_id)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--batch", required=True)
    args = parser.parse_args()
    batch_name = args.batch
    watch_dir_docx = os.path.join("Input_Word", batch_name)
    watch_dir_json = os.path.join("Placeholders JSON", batch_name)
    watch_dir_outputs = os.path.join("GENERATED_OUTPUTS", batch_name)
    event_handler = DocxHandler(batch_name)
    observer = Observer()
    # Watch Input_Word/<batch_name> for docx events
    if os.path.exists(watch_dir_docx):
        observer.schedule(event_handler, watch_dir_docx, recursive=False)
    else:
        print(f"Input_Word directory does not exist: {watch_dir_docx}")
    # Watch Placeholders JSON/<batch_name> recursively for JSON events
    if os.path.exists(watch_dir_json):
        observer.schedule(event_handler, watch_dir_json, recursive=True)
    else:
        print(f"Placeholders JSON directory does not exist: {watch_dir_json}")
    # Watch GENERATED_OUTPUTS/<batch_name> recursively for output doc events
    if os.path.exists(watch_dir_outputs):
        observer.schedule(event_handler, watch_dir_outputs, recursive=True)
    else:
        print(f"GENERATED_OUTPUTS directory does not exist: {watch_dir_outputs}")
    observer.start()
    print(f"Watching {watch_dir_docx}, {watch_dir_json}, and {watch_dir_outputs} for changes...")
    # On startup, check all patients for completeness
    event_handler.check_all_patients()
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()

if __name__ == "__main__":
    main()
