import re
from docx import Document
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
    # Get both inline and floating shapes
    for shape in doc.element.xpath('//w:drawing'):
        textbox = shape.xpath('.//w:txbxContent')
        if textbox:
            for t in textbox:
                text += t.xpath('string(.)') + "\n"
    return text

def extract_text_from_footer(doc):
    text = ""
    for section in doc.sections:
        footer = section.footer
        if footer:
            # Extract text from footer paragraphs
            for paragraph in footer.paragraphs:
                text += paragraph.text + "\n"
            # Extract text from footer tables
            for table in footer.tables:
                text += extract_text_from_table(table)
    return text

def find_words_in_curly_braces(doc_path):
    try:
        doc = Document(doc_path)
        content = ""
        
        # Extract text from paragraphs
        for paragraph in doc.paragraphs:
            content += paragraph.text + "\n"
            
        # Extract text from tables
        for table in doc.tables:
            content += extract_text_from_table(table)
            
        # Extract text from shapes using new method
        content += extract_text_from_shapes(doc)
        
        # Extract text from footers
        content += extract_text_from_footer(doc)
        
        words = re.findall(r'\{(.*?)\}', content)
        for word in words:
            print(word)
    except FileNotFoundError:
        print(f"File not found: {doc_path}")
    except Exception as e:
        print(f"An error occurred: {e}")

# Example usage
# Replace 'your_doc_path_here.txt' with the actual document path
# find_words_in_curly_braces('your_doc_path_here.txt')

doc  = r"C:\Users\kavya_1089\Downloads\New folder\NEGATIVE_WES.docx"
find_words_in_curly_braces(doc)