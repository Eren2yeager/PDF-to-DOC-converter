# PDF to Word Converter

A high-fidelity PDF to Word document converter that preserves tables, images, text formatting, and annotations.

## Features

- **High-fidelity conversion** - Preserves document structure and formatting
- **Table extraction** - Detects and reconstructs tables with proper formatting
- **Image handling** - Extracts and places images with captions
- **Text formatting** - Preserves bold, italic, and other text styles
- **Annotation support** - Extracts links and annotations
- **Multi-threading** - Parallel processing for faster conversion of large documents
- **Configurable** - Command-line options to customize conversion process

## Requirements

- Python 3.6+
- Required Python packages:
  - PyMuPDF (fitz)
  - python-docx
  - camelot-py
  - opencv-python
  - numpy
  - pandas
  - tqdm

## Installation

1. Clone or download this repository
2. Install required packages:

```bash
pip install pymupdf python-docx camelot-py opencv-python numpy pandas tqdm
```

## Usage

### Basic Usage

```bash
python pdf_to_word.py
```

This will convert all PDF files in the `input_pdfs` directory and save the resulting Word documents to the `output_word_docs` directory.

### Command-line Options

```bash
python pdf_to_word.py [options] [files]
```

#### Folder Options

- `--input-folder PATH` - Set input folder for PDF files (default: ./input_pdfs)
- `--output-folder PATH` - Set output folder for Word documents (default: ./output_word_docs)
- `--temp-folder PATH` - Set temporary folder for processing (default: ./temp_img)
- `--log-folder PATH` - Set folder for log files (default: ./logs)

#### Multi-threading Options

- `--multithreading` - Enable multi-threading for faster processing
- `--workers N` - Set number of worker threads (default: CPU count + 4)

#### Feature Toggles

- `--skip-tables` - Skip table extraction (faster but less complete)
- `--skip-images` - Skip image extraction (faster but less complete)
- `--skip-annotations` - Skip annotations and links (faster but less complete)

#### Debug Options

- `--debug` - Enable debug logging
- `--keep-temp` - Keep temporary files after processing

#### File Selection

- `files` - Specific PDF files to process (if not specified, all PDFs in input folder will be processed)

### Examples

Convert all PDFs in the input folder:
```bash
python pdf_to_word.py
```

Convert specific PDF files:
```bash
python pdf_to_word.py "Document1.pdf" "Document2.pdf"
```

Convert with multi-threading:
```bash
python pdf_to_word.py --multithreading
```

Skip tables and images for faster conversion:
```bash
python pdf_to_word.py --skip-tables --skip-images
```

Use custom folders:
```bash
python pdf_to_word.py --input-folder "./my_pdfs" --output-folder "./my_docs"
```

Enable debug logging:
```bash
python pdf_to_word.py --debug
```

## Limitations

- Table extraction may not be perfect for complex tables
- Image quality depends on the PDF's image quality
- Some complex formatting may not be preserved exactly
- Very large PDFs may require significant processing time and memory

## Troubleshooting

- If you encounter memory issues, try disabling multi-threading or processing fewer files at once
- For conversion errors, enable debug logging (`--debug`) to get more detailed information
- If tables are not extracted correctly, try adjusting the table extraction parameters in the code

## License

- There is no need for a license its open source