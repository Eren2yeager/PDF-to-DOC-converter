import fitz  # PyMuPDF
import docx
from docx.shared import Pt, RGBColor, Inches
import camelot
import pandas as pd
import os
import shutil # Import the shutil library
import logging
import time

# --- Configuration ---
PDF_SOURCE_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\input_pdfs'
WORD_OUTPUT_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\output_word_docs'
TEMP_IMG_FOLDER = r'Q:\pro_lan_stuff\gem-ft-work\pdf_to_doc_converter\temp_images' # Folder for temporarily storing extracted images
LOG_FOLDER = 'logs'  # Folder for storing log files

# --- Setup Logging ---
def setup_logging():
    """Set up basic logging configuration"""
    if not os.path.exists(LOG_FOLDER):
        os.makedirs(LOG_FOLDER)
    
    # Create a timestamp for the log file
    timestamp = time.strftime("%Y%m%d-%H%M%S")
    log_file = os.path.join(LOG_FOLDER, f"pdf_to_word_{timestamp}.log")
    
    # Configure logging
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_file),
            logging.StreamHandler()  # Also output to console
        ]
    )
    
    logging.info("PDF to Word Converter Started")
    logging.info(f"Input folder: {PDF_SOURCE_FOLDER}")
    logging.info(f"Output folder: {WORD_OUTPUT_FOLDER}")

# Create logger instance
setup_logging()

def add_tables_to_doc(pdf_path, page_num, doc):
    """
    Uses Camelot to find and add tables from a specific PDF page to the Word doc.
    """
    try:
        # Camelot works with page numbers starting from 1
        tables = camelot.read_pdf(pdf_path, pages=str(page_num + 1))
        if tables.n > 0:
            logging.info(f"Found {tables.n} table(s) on page {page_num + 1}.")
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
        logging.warning(f"Could not process tables on page {page_num + 1}. Error: {e}")
    return False

def add_images_to_doc(page, doc):
    """
    Extracts images from a page and adds them to the Word document.
    """
    try:
        images = page.get_images(full=True)
        if not images:
            return False

        logging.info(f"Found {len(images)} image(s) on page {page.number + 1}.")
        
        # Ensure temp folder exists
        if not os.path.exists(TEMP_IMG_FOLDER):
            os.makedirs(TEMP_IMG_FOLDER)
            
        for img_index, img in enumerate(images):
            xref = img[0]
            base_image = fitz.Pixmap(page.parent, xref)
            
            # Convert to a format that python-docx can handle (e.g., PNG)
            img_filename = f"page{page.number}-img{img_index}.png"
            img_path = os.path.join(TEMP_IMG_FOLDER, img_filename)
            
            # Check if pixmap is valid before saving
            if base_image.width > 0 and base_image.height > 0:
                # Handle color space conversion if needed
                if base_image.n - base_image.alpha > 3:
                    # CMYK: convert to RGB
                    base_image = fitz.Pixmap(fitz.csRGB, base_image)
                
                base_image.save(img_path)
                doc.add_picture(img_path, width=Inches(6.0)) # Adjust width as needed
                
                # Add a caption
                p = doc.add_paragraph(f"Image {img_index + 1} from page {page.number + 1}")
                p.style = 'Caption'
                doc.add_paragraph() # Add spacing
            else:
                logging.warning(f"Skipping invalid image {img_index} on page {page.number + 1}.")

        return True
    except Exception as e:
        logging.error(f"Error extracting images from page {page.number + 1}: {e}")
        return False

def add_text_to_doc(page, doc):
    """
    Extracts and adds formatted text from the page to the Word document.
    """
    try:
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
        return True
    except Exception as e:
        logging.error(f"Error extracting text from page {page.number + 1}: {e}")
        return False

def add_fallback_image(page, doc):
    """
    Creates a fallback image of the entire page when other extraction methods fail.
    """
    try:
        # Ensure temp folder exists
        if not os.path.exists(TEMP_IMG_FOLDER):
            os.makedirs(TEMP_IMG_FOLDER)
            
        # Create a high-resolution image of the page
        zoom_factor = 2.0  # Higher resolution for better quality
        matrix = fitz.Matrix(zoom_factor, zoom_factor)
        pixmap = page.get_pixmap(matrix=matrix, alpha=False)
        
        # Save the pixmap as a temporary image
        temp_img_path = os.path.join(TEMP_IMG_FOLDER, f"fallback_page_{page.number}.png")
        pixmap.save(temp_img_path)
        
        # Add the image to the document
        doc.add_picture(temp_img_path, width=Inches(6.0))
        
        # Add a caption
        p = doc.add_paragraph("Full page image (fallback)")
        p.style = 'Caption'
        
        logging.info(f"Added fallback image for page {page.number + 1}")
        return True
    except Exception as e:
        logging.error(f"Error creating fallback image for page {page.number + 1}: {e}")
        return False

def convert_pdf_to_word():
    """
    Main function to orchestrate the high-fidelity PDF to DOCX conversion.
    """
    # Create output directories if they don't exist
    for folder in [WORD_OUTPUT_FOLDER, TEMP_IMG_FOLDER]:
        if not os.path.exists(folder):
            os.makedirs(folder)

    pdf_files = [f for f in os.listdir(PDF_SOURCE_FOLDER) if f.endswith('.pdf')]
    if not pdf_files:
        logging.warning(f"No PDF files found in '{PDF_SOURCE_FOLDER}'.")
        return

    successful_conversions = 0
    failed_conversions = 0
    start_time = time.time()

    for pdf_file in pdf_files:
        try:
            logging.info(f"Processing '{pdf_file}'...")
            pdf_path = os.path.join(PDF_SOURCE_FOLDER, pdf_file)
            doc = docx.Document()
            
            # Add document properties
            doc.core_properties.title = os.path.splitext(pdf_file)[0]
            doc.core_properties.author = "PDF to Word Converter"
            
            pdf_document = fitz.open(pdf_path)
            
            for page_num, page in enumerate(pdf_document):
                logging.info(f"Processing page {page_num + 1}/{len(pdf_document)}...")
                
                # Track if any content was successfully added
                content_added = False
                
                # Try to add tables
                if add_tables_to_doc(pdf_path, page_num, doc):
                    content_added = True
                
                # Try to add images
                if add_images_to_doc(page, doc):
                    content_added = True
                
                # Try to add text
                if add_text_to_doc(page, doc):
                    content_added = True
                
                # If no content was added, use fallback
                if not content_added:
                    logging.warning(f"No content extracted from page {page_num + 1}, using fallback...")
                    add_fallback_image(page, doc)
                
                # Add page break if not the last page
                if page_num < len(pdf_document) - 1:
                    doc.add_page_break()
            
            word_filename = f"{os.path.splitext(pdf_file)[0]}.docx"
            word_path = os.path.join(WORD_OUTPUT_FOLDER, word_filename)
            doc.save(word_path)
            logging.info(f"Successfully saved '{word_filename}'")
            successful_conversions += 1
            
        except Exception as e:
            logging.error(f"Error converting '{pdf_file}': {e}")
            failed_conversions += 1

    # Log conversion summary
    total_time = time.time() - start_time
    total_files = successful_conversions + failed_conversions
    success_rate = (successful_conversions / total_files * 100) if total_files > 0 else 0
    
    logging.info("=" * 50)
    logging.info("Conversion Summary:")
    logging.info(f"Total files processed: {total_files}")
    logging.info(f"Successful conversions: {successful_conversions}")
    logging.info(f"Failed conversions: {failed_conversions}")
    logging.info(f"Success rate: {success_rate:.2f}%")
    logging.info(f"Total processing time: {total_time:.2f} seconds")
    if total_files > 0:
        logging.info(f"Average time per file: {total_time / total_files:.2f} seconds")
    logging.info("=" * 50)
    
    # Clean up temporary files
    try:
        temp_files = os.listdir(TEMP_IMG_FOLDER)
        logging.info(f"Cleaning up {len(temp_files)} temporary files...")
        shutil.rmtree(TEMP_IMG_FOLDER)
        logging.info("Temporary files cleanup completed")
    except Exception as e:
        logging.error(f"Error cleaning up temporary files: {e}")
    
    # Print summary to console
    print("\nConversion Summary:")
    print(f"Successfully converted: {successful_conversions} files")
    print(f"Failed conversions: {failed_conversions} files")
    print(f"\nOutput files are available in: {WORD_OUTPUT_FOLDER}")

if __name__ == '__main__':
    convert_pdf_to_word()