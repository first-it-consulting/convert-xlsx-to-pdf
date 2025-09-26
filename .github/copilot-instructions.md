# XLSX to PDF Converter - AI Agent Instructions

## Project Overview
This is a specialized Excel-to-PDF conversion tool designed for documents with many columns (like BSI Grundschutz compliance checklists). The core challenge is fitting wide spreadsheets onto single PDF pages while maintaining readability.

## Architecture & Key Components

### Core Processing Pipeline
1. **Input Processing**: Scan for `*.xlsx` files (excludes `*_original.xlsx` patterns)
2. **Build System**: Creates temporary `build/` directory for optimized Excel files
3. **Optimization Engine**: `fix_excel_page_setup()` applies intelligent formatting
4. **PDF Conversion**: LibreOffice subprocess calls with `calc_pdf_Export` filter
5. **Output Organization**: PDFs to specified directory, build cleanup optional

### Smart Font Sizing Algorithm (`determine_font_size()`)
The project's core innovation - column-count-based font sizing:
- ≤10 columns → 10pt (readable)
- ≤20 columns → 8pt (compact)  
- ≤30 columns → 7pt (tight)
- >30 columns → 6pt (very compact)

Override with `--strategy fixed --font-size N` for consistent sizing.

## Critical Dependencies & Environment

### Required System Dependencies
- **LibreOffice**: Hardcoded macOS path `/Applications/LibreOffice.app/Contents/MacOS/soffice`
- **Python 3**: With `openpyxl==3.1.5` (see `requirements.txt`)
- **Virtual Environment**: Pre-configured in `venv/` directory

### Environment Setup Commands
```bash
source venv/bin/activate                    # Activate existing venv
python3 xlsx_to_pdf.py --help              # Verify installation
```

## Development Patterns & Conventions

### Error Handling Strategy
- **Graceful degradation**: Continue processing other files if one fails
- **Detailed reporting**: Per-file success/failure with specific error messages
- **Build safety**: Never modify original Excel files (build directory pattern)

### File Processing Patterns
```python
# Always use build directory for modifications
build_file = os.path.join(build_dir, os.path.basename(xlsx_file))
wb.save(build_file)  # Never save to original file

# Filter out backup files from processing
xlsx_files = [f for f in xlsx_files if not f.endswith('_original.xlsx')]
```

### Page Setup Optimization Pattern
```python
# Standard page fitting formula
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.page_setup.orientation = 'landscape'
# Minimal margins for maximum content space
ws.page_margins.left = 0.2  # etc.
```

## Command Line Interface Patterns

### Dual Syntax Support
- Positional: `python3 xlsx_to_pdf.py input_dir output_dir`  
- Flag-based: `python3 xlsx_to_pdf.py input_dir -o output_dir`

### Common Usage Patterns
```bash
# Auto-sizing (recommended for mixed column counts)
python3 xlsx_to_pdf.py /path/to/excel/files pdf_output

# Fixed sizing (for consistent look across documents)
python3 xlsx_to_pdf.py . -o tiny_pdfs --strategy fixed --font-size 6

# With cleanup (removes build directory after conversion)
python3 xlsx_to_pdf.py . output --clean-build
```

## Integration Points & External Dependencies

### LibreOffice Integration
- **Subprocess call pattern**: Always use `--headless` and `--convert-to pdf:calc_pdf_Export`
- **Output directory handling**: LibreOffice requires explicit `--outdir` parameter
- **Error detection**: Check `result.returncode` and capture `stderr`

### openpyxl Usage Patterns
- **Font preservation**: Always preserve existing font properties when changing size
- **Cell iteration**: Use `ws.iter_rows(min_row, max_row, min_col, max_col)` for efficiency
- **Sheet validation**: Check for content with `ws.max_row > 1 or ws.cell(1,1).value`

## Debugging & Troubleshooting

### Verbose Mode
Use `--verbose` flag for detailed per-sheet processing information.

### Common Failure Points
1. **LibreOffice not installed**: Check hardcoded path in `convert_to_pdf()`
2. **openpyxl missing**: Install with `pip3 install openpyxl`
3. **Permission issues**: Build directory creation or PDF output permissions
4. **Empty sheets**: Script skips sheets with no content (expected behavior)

## Testing & Validation
- Test with sample files containing varying column counts (5, 15, 25, 35+ columns)
- Verify build directory isolation (originals unchanged)
- Check PDF page fitting across different content densities