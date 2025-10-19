import fitz  # PyMuPDF
import docx
from docx.shared import Pt, RGBColor, Inches
import camelot
import pandas as pd
import os
import shutil # Import the shutil library

# --- Configuration ---
PDF_SOURCE_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\input_pdfs'
WORD_OUTPUT_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\output_word_docs'
TEMP_IMG_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\temp_images' # Folder for temporarily storing extracted images

# (All the functions like add_tables_to_doc, add_images_to_doc, etc. remain exactly the same)
def add_tables_to_doc(pdf_path, page_num, doc):
    """
    Uses Camelot to find and add tables from a specific PDF page to the Word doc.
    """
    try:
        # Camelot works with page numbers starting from 1
        tables = camelot.read_pdf(pdf_path, pages=str(page_num + 1))
        if tables.n > 0:
            print(f"  > Found {tables.n} table(s) on page {page_num + 1}.")
            for table in tables:
                df = table.df
                if df.empty:
                    continue
                
                # Add a title for the table for context
                doc.add_paragraph(f"Table from page {page_num + 1}", style='Caption')
                
                # Create a table in the Word document
                word_table = doc.add_table(rows=df.shape[0] + 1, cols=df.shape[1])
                word_table.style = 'Table Grid'
                
                # Write the headers
                for j, col_name in enumerate(df.columns):
                    word_table.cell(0, j).text = str(col_name)
                
                # Write the data rows
                for i, row in df.iterrows():
                    for j, cell_value in enumerate(row):
                        word_table.cell(i + 1, j).text = str(cell_value)
                doc.add_paragraph() # Add some space after the table
            return True
    except Exception as e:
        print(f"  > Warning: Could not process tables on page {page_num + 1}. Error: {e}")
    return False

def add_images_to_doc(page, doc):
    """
    Extracts images from a page and adds them to the Word document.
    """
    images = page.get_images(full=True)
    if not images:
        return False

    print(f"  > Found {len(images)} image(s) on page {page.number + 1}.")
    for img_index, img in enumerate(images):
        xref = img[0]
        base_image = fitz.Pixmap(page.parent, xref)
        
        # Convert to a format that python-docx can handle (e.g., PNG)
        img_filename = f"page{page.number}-img{img_index}.png"
        img_path = os.path.join(TEMP_IMG_FOLDER, img_filename)
        
        # Check if pixmap is valid before saving
        if base_image.width > 0 and base_image.height > 0:
            base_image.save(img_path)
            doc.add_picture(img_path, width=Inches(4.0)) # Adjust width as needed
        else:
             print(f"  > Warning: Skipping invalid image {img_index} on page {page.number + 1}.")

    return True

def add_text_to_doc(page, doc):
    """
    Extracts and adds formatted text from the page to the Word document.
    """
    page_data = page.get_text("dict")
    for block in page_data["blocks"]:
        if block["type"] == 0:  # Text block
            p = doc.add_paragraph()
            for line in block["lines"]:
                for span in line["spans"]:
                    run = p.add_run(span["text"])
                    font_name = span["font"]
                    flags = span["flags"]
                    run.bold = "bold" in font_name.lower() or (flags & 2**4)
                    run.italic = "italic" in font_name.lower() or (flags & 2**1)
                    run.font.size = Pt(int(span["size"]))
                    r, g, b = ((span["color"] >> 16) & 0xFF, (span["color"] >> 8) & 0xFF, span["color"] & 0xFF)
                    run.font.color.rgb = RGBColor(r, g, b)
                p.add_run(" ") # Add space between lines of a block

def reconstruct_document():
    """
    Main function to orchestrate the high-fidelity PDF to DOCX conversion.
    """
    # Create output directories if they don't exist
    for folder in [WORD_OUTPUT_FOLDER, TEMP_IMG_FOLDER]:
        if not os.path.exists(folder):
            os.makedirs(folder)

    pdf_files = [f for f in os.listdir(PDF_SOURCE_FOLDER) if f.endswith('.pdf')]
    if not pdf_files:
        print(f"No PDF files found in '{PDF_SOURCE_FOLDER}'.")
        return

    for pdf_file in pdf_files:
        print(f"Processing '{pdf_file}'...")
        pdf_path = os.path.join(PDF_SOURCE_FOLDER, pdf_file)
        doc = docx.Document()
        
        pdf_document = fitz.open(pdf_path)
        
        for page_num, page in enumerate(pdf_document):
            print(f"- Processing page {page_num + 1}/{len(pdf_document)}...")
            
            add_tables_to_doc(pdf_path, page_num, doc)
            add_images_to_doc(page, doc)
            add_text_to_doc(page, doc)
            
            if page_num < len(pdf_document) - 1:
                doc.add_page_break()
        
        word_filename = f"{os.path.splitext(pdf_file)[0]}.docx"
        word_path = os.path.join(WORD_OUTPUT_FOLDER, word_filename)
        doc.save(word_path)
        print(f"Successfully converted '{pdf_file}' to '{word_filename}'\n")

    print("All conversions complete!")

if __name__ == '__main__':
    reconstruct_document()
    
    # --- NEW CLEANUP CODE ---
    # Add a final cleanup step for our own temporary image folder
    try:
        if os.path.exists(TEMP_IMG_FOLDER):
            shutil.rmtree(TEMP_IMG_FOLDER)
            print(f"Successfully cleaned up '{TEMP_IMG_FOLDER}' directory.")
    except Exception as e:
        print(f"Warning: Could not remove temp folder '{TEMP_IMG_FOLDER}'. Reason: {e}")