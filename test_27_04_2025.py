import os
import json
from collections import OrderedDict
from docx import Document
import re
import pandas as pd


def clean_gene_name(gene_name):
    clean_name = re.split(r'[\s\(]', gene_name)[0]
    return clean_name.strip()


def extract_variant_interpretations(doc):
    variant_texts = set()

    for para in doc.paragraphs:
        if "VARIANT INTERPRETATION" in para.text.upper():
            variant_texts.add(para.text.strip())

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if "VARIANT INTERPRETATION" in cell.text.upper():
                    variant_texts.add(cell.text.strip())

    output = {}
    for idx, text in enumerate(variant_texts):
        cleaned = text.replace("VARIANT INTERPRETATION:", "").strip()
        output[f"VARIANT INTERPRETATION_{idx + 1}"] = cleaned

    return output


def extract_target_tables(doc):
    extracted = {}
    table_counter = 1

    for table_index, table in enumerate(doc.tables):
        data = [[cell.text.strip() for cell in row.cells] for row in table.rows]
        if data and any("Gene & Transcript" in cell for cell in data[0]):
            records = []
            row_idx = 0
            while row_idx < len(data) - 1:
                headers = data[row_idx]
                values = data[row_idx + 1]
                record = {}
                for i in range(min(len(headers), len(values))):
                    key = headers[i].strip()
                    val = values[i].strip()
                    if key:
                        unique_key = f"{key}_{table_counter}"
                        record[unique_key] = val
                records.append(record)
                row_idx += 2
            flat_dict = {}
            for rec in records:
                flat_dict.update(rec)
            extracted[f"table_{table_counter}"] = flat_dict
            table_counter += 1

    return extracted


def extract_flattened_table_with_coverage(doc_path):
    doc = Document(doc_path)
    flattened_data = OrderedDict()
    heading_found = False
    row_index = 1

    for para in doc.paragraphs:
        if 'variants relevant to indication for testing' in para.text.lower():
            heading_found = True

    if heading_found:
        for table in doc.tables:
            if len(table.columns) == 8 and len(table.rows) >= 2:
                headers = [cell.text.strip() for cell in table.rows[0].cells]
                for row in table.rows[1:]:
                    for i, cell in enumerate(row.cells):
                        key = f"{headers[i]}_{row_index}".strip()
                        flattened_data[key] = cell.text.strip()
                    row_index += 1
                break

    for table in doc.tables:
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                if cell.text.strip() in ['≥ 1X', '≥ 20X']:
                    clean_key = cell.text.strip().replace('≥', '').strip()
                    try:
                        value = table.cell(r_idx + 1, c_idx).text.strip()
                        flattened_data[clean_key] = value
                    except IndexError:
                        print(f"⚠️ Value for {cell.text.strip()} not found.")

    return flattened_data


def extract_text_under_heading(doc_path, heading_text):
    doc = Document(doc_path)
    collecting = False
    collected_text = []

    for para in doc.paragraphs:
        text = para.text.strip()

        if heading_text.upper() in text.upper():
            collecting = True
            continue

        if collecting:
            if text == "":
                continue
            if text.isupper() and len(text.split()) < 10:
                break
            collected_text.append(text)

    return "\n".join(collected_text)


def extract_barcode_from_filename(filename):
    barcode = re.split(r'[ \(\)]', filename)[0]
    return barcode.strip()


def extract_sample_code(docx_path):
    filename = os.path.basename(docx_path)
    sample_code = os.path.splitext(filename)[0]
    return sample_code


def process_docx_to_json(docx_path, output_folder, heading_text, gene_summary_excel, gene_summary_dict):
    doc = Document(docx_path)
    final_output = {}

    final_output.update(extract_variant_interpretations(doc))
    final_output.update(extract_target_tables(doc))
    final_output.update(extract_flattened_table_with_coverage(docx_path))

    heading_section_text = extract_text_under_heading(docx_path, heading_text)
    final_output["section_text_under_heading"] = heading_section_text

    gene_summaries = {}
    table_keys = [k for k in final_output.keys() if k.startswith('table_')]
    gene_counter = 1

    for table_key in table_keys:
        table_dict = final_output[table_key]
        for key, val in table_dict.items():
            if 'Gene' in key and val:
                gene_name = clean_gene_name(val.strip()).upper()
                summary = gene_summary_dict.get(gene_name, "")
                if not summary:
                    print(f"⚠️ No summary found for gene: {gene_name}")
                gene_summaries[f"Gene_Summary_Txt_{gene_counter}"] = summary
                gene_counter += 1

    final_output.update(gene_summaries)

    for table_key in table_keys:
        table_dict = final_output.pop(table_key)
        final_output.update(table_dict)

    filename = os.path.basename(docx_path)
    barcode = extract_barcode_from_filename(filename)
    output_path = os.path.join(output_folder, f"Batch1_Apr_2025", barcode)

    os.makedirs(output_path, exist_ok=True)

    output_filename = f"{barcode}_Render_Doc.json"
    output_json_path = os.path.join(output_path, output_filename)

    with open(output_json_path, "w", encoding="utf-8") as f:
        json.dump(final_output, f, indent=4, ensure_ascii=False)

    print(f"✅ Saved JSON: {output_json_path}")


def process_all_files(input_folder, output_folder, heading_text, gene_summary_excel, gene_summary_dict):
    for filename in os.listdir(input_folder):
        if filename.endswith(".docx") and not filename.startswith("~$"):
            input_path = os.path.join(input_folder, filename)
            print(f"🔍 Processing: {filename}")

            try:
                process_docx_to_json(input_path, output_folder, heading_text, gene_summary_excel, gene_summary_dict)
            except Exception as e:
                print(f"❌ Error processing {filename}: {e}")


def find_batch_folder(root_folder, batch_name):
    for dirpath, dirnames, filenames in os.walk(root_folder):
        if os.path.basename(dirpath) == batch_name:
            return dirpath
    return None


def main():
    root_input_folder = r"C:\Users\kavya_1089\Downloads\Core_CSP_Automation\Input_Word"
    batch_name = "Batch1_Apr_2025"
    output_folder = r"C:\Users\kavya_1089\Downloads\Core_CSP_Automation\Placeholders JSON"
    heading_text = "VARIANTS RELEVANT TO INDICATION FOR TESTING"
    gene_summary_excel = r"C:\Users\kavya_1089\Downloads\Core_CSP_Automation\Core_CSP_gene_summary_Updated.xlsx"

    gene_summary_df = pd.read_excel(gene_summary_excel)
    gene_summary_dict = {row['Gene'].strip().upper(): row['Gene Summary'].strip() for _, row in gene_summary_df.iterrows()}

    batch_folder = find_batch_folder(root_input_folder, batch_name)
    if not batch_folder:
        print(f"❌ Batch folder '{batch_name}' not found in '{root_input_folder}'")
        return

    process_all_files(batch_folder, output_folder, heading_text, gene_summary_excel, gene_summary_dict)


if __name__ == "__main__":
    main()
