# XLSX to PDF Conversion Script

This folder contains one comprehensive script for converting Excel files to PDF with intelligent page fitting.

## Script: `xlsx_to_pdf.py`

**The Ultimate XLSX to PDF Converter with Smart Page Fitting**

### Simple Usage (Recommended)
```bash
# Convert files in current directory
python3 xlsx_to_pdf.py .

# Convert with output to specific folder
python3 xlsx_to_pdf.py . pdf_output

# Convert from different input folder
python3 xlsx_to_pdf.py /path/to/xlsx/files converted_pdfs
```

### Advanced Usage
```bash
# Use fixed font size for very wide sheets
python3 xlsx_to_pdf.py . -o small_pdfs --strategy fixed --font-size 6

# Auto sizing with custom output directory
python3 xlsx_to_pdf.py . --output-dir final_pdfs --strategy auto

# Verbose output for detailed processing info
python3 xlsx_to_pdf.py . pdf_output --verbose
```

## Features

### Automatic Optimization
- **Smart font sizing** based on column count:
  - ≤10 columns: 10pt font (readable)
  - ≤20 columns: 8pt font (compact) 
  - ≤30 columns: 7pt font (tight)
  - >30 columns: 6pt font (very compact)
- **Landscape orientation** for better column fitting
- **Minimal margins** for maximum content space
- **Column width optimization** based on content and font size

### Flexible Options
- **Simple syntax**: Just specify input and output folders
- **Advanced control**: Override font sizes and strategies
- **Multiple output formats**: Use positional arguments or flags
- **Build directory system**: Modified files stored separately for organization

### User-Friendly Interface
- **Progress indicators**: Shows processing status
- **Detailed feedback**: Clear success/failure messages
- **Visual summary**: Final statistics and file locations
- **Error handling**: Graceful failure with helpful messages

## Command Line Options

| Option | Short | Description |
|--------|-------|-------------|
| `--output-dir` | `-o` | Specify output directory for PDFs |
| `--strategy` | | Choose `auto` (column-based) or `fixed` font sizing |
| `--font-size` | | Set fixed font size (used with `--strategy fixed`) |
| `--clean-build` | | Automatically remove build directory after processing |
| `--verbose` | `-v` | Show detailed processing information |
| `--help` | `-h` | Show help message with examples |

## How It Works

The script uses a clean build process to organize files:

1. **Input Processing**:
   - Reads original Excel files from input directory
   - Preserves original files unchanged

2. **Build Directory**:
   - Creates a `build/` subdirectory in the script's location
   - Saves optimized Excel files to the build directory
   - Keeps originals untouched in the input directory

3. **PDF Generation**:
   - Converts optimized files from build directory to PDF
   - Saves PDFs to specified output directory (defaults to input directory)

4. **Cleanup** (optional):
   - Use `--clean-build` flag to automatically remove build directory
   - Or manually delete `build/` folder after verifying results

### Directory Structure After Processing:
```
input-folder/                                  # Your Excel files
├── Checkliste_APP.1.1.xlsx                   # Original file (unchanged)
├── Checkliste_APP.1.1.pdf                    # Generated PDF (default output)
├── Checkliste_APP.2.1.xlsx                   # Original file (unchanged)
└── Checkliste_APP.2.1.pdf                    # Generated PDF (default output)

script-folder/                                 # Where xlsx_to_pdf.py is located
└── build/                                     # Build directory (auto-created)
    ├── Checkliste_APP.1.1.xlsx              # Optimized version
    └── Checkliste_APP.2.1.xlsx              # Optimized version
```

## Requirements

- **Python 3** with openpyxl: `pip3 install openpyxl`
- **LibreOffice** installed on macOS
- **Virtual environment** recommended for package management

## What the Script Does

1. **Analyzes** each Excel file to count columns and determine optimal settings
2. **Optimizes** Excel files for single-page printing:
   - Sets landscape orientation for wide content
   - Applies intelligent font sizing based on column count
   - Sets minimal margins for maximum space utilization
   - Optimizes column widths for readability
   - Configures print areas to used content only
3. **Creates modified versions** in build directory (preserves originals)
4. **Converts** optimized files to PDF using LibreOffice
5. **Organizes output** in specified directory with clear feedback

## Examples

### Basic Conversion
```bash
# Convert all XLSX files in current directory to PDFs
python3 xlsx_to_pdf.py .
```

### Organized Output
```bash
# Create organized output structure
python3 xlsx_to_pdf.py . final_pdfs
```

### Custom Font Size for Wide Sheets
```bash
# Force small font for sheets with many columns
python3 xlsx_to_pdf.py . tiny_pdfs --strategy fixed 
```

### Process Different Folder
```bash
# Convert files from another location
python3 xlsx_to_pdf.py "/path/to/checklists" "converted_checklists"
```

### Auto-cleanup Build Directory
```bash
# Automatically remove build directory after processing
python3 xlsx_to_pdf.py . final_pdfs --clean-build
```

## Output

- **PDF files** saved to specified directory (or same as input if not specified)
- **Build directory** contains modified Excel files (originals remain untouched)
- **Progress display** showing file-by-file processing status
- **Summary report** with success/failure statistics

All columns will fit on one page with optimized, readable text!