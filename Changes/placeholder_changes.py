import re
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def extract_text_from_table(table):
    text = ""
    for row in table.rows:
        for cell in row.cells:
            text += cell.text + "\n"
    return text

def extract_text_from_shapes(doc):
    text = ""
    for shape in doc.inline_shapes:
        if shape._inline.graphic.graphicData.uri == 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing':
            txbx = shape._inline.graphic.graphicData.find('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}txbx')
            if txbx is not None:
                for p in txbx.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'):
                    for t in p.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'):
                        text += t.text + "\n"
    return text

def extract_text_from_footer(doc):
    text = ""
    for section in doc.sections:
        footer = section.footer
        if footer:
            for paragraph in footer.paragraphs:
                text += paragraph.text + "\n"
            for table in footer.tables:
                text += extract_text_from_table(table)
    return text

def get_placeholders(doc):
    content = ""
    
    # Extract text from paragraphs
    for paragraph in doc.paragraphs:
        content += paragraph.text + "\n"
        
    # Extract text from tables
    for table in doc.tables:
        content += extract_text_from_table(table)
        
    # Extract text from shapes
    content += extract_text_from_shapes(doc)
    
    # Extract text from footers
    content += extract_text_from_footer(doc)
    
    return set(re.findall(r'\{(.*?)\}', content))

def get_mapped_key(key):
    # Special mapping for metrics that use underscores in placeholders
    mapping = {
        "Mean Sequencing Depth": "Mean_Sequencing_Depth",
        "Overall Alignment Rate": "Overall_Alignment_Rate",
        "Q30 Score": "Q30_Score",
        "Overall Data Generated": "Overall_Data_Generated",
    }
    return mapping.get(key, key)

def apply_run_formatting(run):
    run.font.name = 'Calibri'
    run.font.size = Pt(10)

def replace_in_run(run, placeholder, value):
    old_text = run.text
    new_text = old_text.replace('{' + placeholder + '}', str(value))
    run.text = new_text

def replace_in_paragraph(paragraph, placeholder, value):
    # Get mapped key for special cases
    mapped_placeholder = get_mapped_key(placeholder)
    
    full_text = paragraph.text
    if '{' + mapped_placeholder + '}' not in full_text:
        return

    # Ensure value is properly formatted
    if isinstance(value, str):
        # Normalize spaces while preserving line breaks
        value = re.sub(r'[ \t]+', ' ', value)
        value = re.sub(r',\s*', ', ', value)
        value = value.strip()
    
    # Create a single run with all text
    while len(paragraph.runs) > 1:
        paragraph._p.remove(paragraph.runs[-1]._r)
    
    if len(paragraph.runs) == 0:
        run = paragraph.add_run()
    else:
        run = paragraph.runs[0]
    
    run.text = full_text.replace('{' + mapped_placeholder + '}', str(value))
    apply_run_formatting(run)

def replace_text_in_table(table, placeholder, value):
    # Get mapped key for special cases
    mapped_placeholder = get_mapped_key(placeholder)
    
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                if '{' + mapped_placeholder + '}' in paragraph.text:
                    replace_in_paragraph(paragraph, mapped_placeholder, value)

def replace_text_in_textbox(textbox, placeholder, value):

    # Get mapped key for special cases
    mapped_placeholder = get_mapped_key(placeholder)
    
    for paragraph in textbox.paragraphs:
        if '{' + mapped_placeholder + '}' in paragraph.text:
            # Preserve existing formatting by keeping the original run properties
            original_props = []
            for run in paragraph.runs:
                if run.text and '{' + mapped_placeholder + '}' in run.text:
                    # Store the run's properties
                    original_props.append({
                        'color': run._element.rPr.xpath('.//w:color') if run._element.rPr else None,
                        'font': run.font.name,
                        'size': run.font.size,
                        'bold': run.bold,
                        'italic': run.italic
                    })
                    
            # Clear the paragraph
            for run in paragraph.runs:
                run.text = ""
            
            # Add new run with preserved formatting
            new_text = paragraph.text.replace('{' + mapped_placeholder + '}', str(value))
            new_run = paragraph.add_run(new_text)
            
            # Apply stored formatting
            if original_props:
                props = original_props[0]
                new_run.font.name = props['font']
                new_run.font.size = props['size']
                new_run.bold = props['bold']
                new_run.italic = props['italic']
                
                # Restore color if it existed
                if props['color']:
                    color_tag = props['color'][0]
                    new_color = color_tag.get(qn('w:val'))
                    if new_color:
                        new_run.font.color.rgb = new_color

def replace_text_in_shapes(doc, placeholder, value):
    # Handle text boxes in document body
    for element in doc._element.body.iter():
        if element.tag.endswith('}drawing'):
            # Find text box content
            for txbx in element.iter():
                if txbx.tag.endswith('}txbxContent'):
                    # Process paragraphs in text box
                    for p in txbx.iter():
                        if p.tag.endswith('}p'):
                            for r in p.iter():
                                if r.tag.endswith('}r'):
                                    for t in r.iter():
                                        if t.tag.endswith('}t'):
                                            if '{' + placeholder + '}' in t.text:
                                                t.text = t.text.replace('{' + placeholder + '}', str(value))
    
    # Handle inline shapes
    for shape in doc.inline_shapes:
        if hasattr(shape, '_inline'):
            try:
                content = shape._inline.graphic.graphicData
                if content is not None:
                    for element in content.iter():
                        if element.tag.endswith('}txbxContent'):
                            for p in element.iter():
                                if p.tag.endswith('}p'):
                                    for r in p.iter():
                                        if r.tag.endswith('}r'):
                                            for t in r.iter():
                                                if t.tag.endswith('}t'):
                                                    if '{' + placeholder + '}' in t.text:
                                                        t.text = t.text.replace('{' + placeholder + '}', str(value))
            except AttributeError:
                continue

def replace_placeholders(doc, placeholder_data):
    # Replace in paragraphs
    for paragraph in doc.paragraphs:
        for key, value in placeholder_data.items():
            replace_in_paragraph(paragraph, key, value)
    
    # Replace in tables
    for table in doc.tables:
        for key, value in placeholder_data.items():
            replace_text_in_table(table, key, value)
    
    # Replace in shapes
    for key, value in placeholder_data.items():
        replace_text_in_shapes(doc, key, value)
    
    # Replace in footers
    for section in doc.sections:
        if section.footer:
            for paragraph in section.footer.paragraphs:
                for key, value in placeholder_data.items():
                    replace_in_paragraph(paragraph, key, value)
            for table in section.footer.tables:
                for key, value in placeholder_data.items():
                    replace_text_in_table(table, key, value)
