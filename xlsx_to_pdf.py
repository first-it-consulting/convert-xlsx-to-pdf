#!/usr/bin/env python3
"""
Ultimate XLSX to PDF Converter with Smart Page Fitting
A comprehensive script that combines automatic optimization with advanced customization options.

Requirements:
- openpyxl: pip3 install openpyxl
- LibreOffice: Must be installed on the system

Usage: 
  Simple mode:  python3 xlsx_to_pdf.py <input_folder> [output_folder]
  Advanced:     python3 xlsx_to_pdf.py <input_folder> [options]

Features:
- Automatic font sizing based on column count
- Landscape orientation for better column fitting
- Minimal margins for maximum space
- Column width optimization
- Flexible output directory options
"""

import os
import sys
import glob
import subprocess
import argparse
from pathlib import Path

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError as e:
    OPENPYXL_AVAILABLE = False

def determine_font_size(num_columns, strategy='auto', fixed_size=8):
    """Determine appropriate font size based on strategy and column count"""
    if strategy == 'auto':
        if num_columns <= 10:
            return 10  # Normal size for fewer columns
        elif num_columns <= 20:
            return 8   # Smaller for medium column count
        elif num_columns <= 30:
            return 7   # Even smaller for many columns
        else:
            return 6   # Very small for extensive columns
    else:  # fixed strategy
        return fixed_size

def fix_excel_page_setup(xlsx_file, strategy='auto', fixed_font_size=8, build_dir=None):
    """Fix Excel page setup to fit content to one page with configurable settings"""
    if not OPENPYXL_AVAILABLE:
        print("    ✗ openpyxl not available. Install with: pip3 install openpyxl")
        return None
    
    try:
        print(f"  Optimizing page setup: {os.path.basename(xlsx_file)}")
        
        # Create build directory if specified
        if build_dir:
            os.makedirs(build_dir, exist_ok=True)
            build_file = os.path.join(build_dir, os.path.basename(xlsx_file))
        else:
            build_file = xlsx_file.replace('.xlsx', '_modified.xlsx')
        
        # Load workbook from original file
        wb = openpyxl.load_workbook(xlsx_file)
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            
            # Check if sheet has content
            if ws.max_row > 1 or ws.max_column > 1 or ws.cell(1, 1).value is not None:
                min_row = ws.min_row
                max_row = ws.max_row
                min_col = ws.min_column
                max_col = ws.max_column
                
                num_columns = max_col - min_col + 1
                font_size = determine_font_size(num_columns, strategy, fixed_font_size)
                
                print(f"    Sheet '{sheet_name}': {num_columns} columns → font size {font_size}")
                
                # Set page setup for fitting to one page
                ws.page_setup.fitToWidth = 1  # Fit to 1 page wide
                ws.page_setup.fitToHeight = 1  # Fit to 1 page tall
                ws.page_setup.scale = None  # Disable percentage scaling
                ws.page_setup.orientation = 'landscape'  # Better for wide sheets
                
                # Set minimal margins for maximum space
                ws.page_margins.left = 0.2
                ws.page_margins.right = 0.2
                ws.page_margins.top = 0.3
                ws.page_margins.bottom = 0.3
                ws.page_margins.header = 0.1
                ws.page_margins.footer = 0.1
                
                # Apply font size to all used cells
                for row in ws.iter_rows(min_row=min_row, max_row=max_row, 
                                      min_col=min_col, max_col=max_col):
                    for cell in row:
                        if cell.font:
                            # Preserve existing formatting but change size
                            new_font = openpyxl.styles.Font(
                                name=cell.font.name or 'Calibri',
                                size=font_size,
                                bold=cell.font.bold,
                                italic=cell.font.italic,
                                vertAlign=cell.font.vertAlign,
                                underline=cell.font.underline,
                                strike=cell.font.strike,
                                color=cell.font.color
                            )
                            cell.font = new_font
                        else:
                            cell.font = openpyxl.styles.Font(name='Calibri', size=font_size)
                
                # Optimize column widths based on font size and content
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    
                    for cell in column:
                        try:
                            if cell.value:
                                cell_length = len(str(cell.value))
                                if cell_length > max_length:
                                    max_length = cell_length
                        except:
                            pass
                    
                    # Calculate width based on font size
                    width_factor = font_size / 10.0
                    adjusted_width = min(max_length * width_factor * 0.9, 12)
                    
                    # Ensure minimum readable width
                    if adjusted_width < 3:
                        adjusted_width = 3
                    
                    ws.column_dimensions[column_letter].width = adjusted_width
                
                # Set print area to used range
                ws.print_area = f"{ws.cell(min_row, min_col).coordinate}:{ws.cell(max_row, max_col).coordinate}"
            else:
                print(f"    Sheet '{sheet_name}': Empty, skipping")
        
        # Save optimized file to build directory or as modified file
        wb.save(build_file)
        wb.close()
        
        print(f"    ✓ Modified file saved: {build_file}")
        return build_file
        
    except Exception as e:
        print(f"    ✗ Error optimizing {xlsx_file}: {e}")
        return None

def convert_to_pdf(xlsx_file, output_dir=None):
    """Convert Excel file to PDF using LibreOffice"""
    try:
        print(f"  Converting to PDF: {os.path.basename(xlsx_file)}")
        
        # Determine output directory
        if output_dir:
            os.makedirs(output_dir, exist_ok=True)
            outdir = output_dir
        else:
            outdir = os.path.dirname(xlsx_file)
        
        # Convert using LibreOffice
        result = subprocess.run([
            '/Applications/LibreOffice.app/Contents/MacOS/soffice',
            '--headless',
            '--convert-to', 'pdf:calc_pdf_Export',
            '--outdir', outdir,
            xlsx_file
        ], capture_output=True, text=True)
        
        if result.returncode == 0:
            pdf_filename = os.path.basename(xlsx_file).replace('.xlsx', '.pdf')
            pdf_file = os.path.join(outdir, pdf_filename)
            print(f"    ✓ Created PDF: {pdf_file}")
            return True
        else:
            print(f"    ✗ LibreOffice conversion failed: {result.stderr}")
            return False
            
    except Exception as e:
        print(f"    ✗ Error during conversion: {e}")
        return False

def parse_arguments():
    """Parse command line arguments with flexible syntax"""
    parser = argparse.ArgumentParser(
        description='Ultimate XLSX to PDF Converter with Smart Page Fitting',
        epilog="""
Examples:
  Simple mode (auto font sizing):
    python3 xlsx_to_pdf.py /path/to/xlsx/files
    python3 xlsx_to_pdf.py /path/to/xlsx/files pdf_output
  
  Advanced options:
    python3 xlsx_to_pdf.py /path/to/xlsx/files -o pdf_output --strategy fixed --font-size 6
    python3 xlsx_to_pdf.py /path/to/xlsx/files --output-dir converted --strategy auto
        """,
        formatter_class=argparse.RawDescriptionHelpFormatter
    )
    
    parser.add_argument('input_folder', 
                       help='Path to folder containing XLSX files')
    
    parser.add_argument('output_folder', nargs='?', 
                       help='Output folder for PDF files (optional, can also use --output-dir)')
    
    parser.add_argument('--output-dir', '-o', 
                       help='Output directory for PDF files (alternative to positional argument)')
    
    parser.add_argument('--strategy', choices=['auto', 'fixed'], default='auto',
                       help='Font sizing strategy: auto (column-based) or fixed size (default: auto)')
    
    parser.add_argument('--font-size', type=int, default=8, metavar='SIZE',
                       help='Fixed font size when using --strategy fixed (default: 8)')
    
    parser.add_argument('--verbose', '-v', action='store_true',
                       help='Show detailed processing information')
    
    parser.add_argument('--clean-build', action='store_true',
                       help='Automatically remove build directory after processing')
    
    return parser.parse_args()

def main():
    args = parse_arguments()
    
    # Validate input folder
    if not os.path.exists(args.input_folder):
        print(f"❌ Error: Input folder '{args.input_folder}' does not exist!")
        sys.exit(1)
    
    # Determine output directory (prioritize --output-dir over positional argument)
    # Determine output directory (default to input folder if not specified)
    output_dir = args.output_dir or args.output_folder or args.input_folder
    
    if output_dir != args.input_folder and not os.path.exists(output_dir):
        print(f"📁 Creating output directory: {output_dir}")
        os.makedirs(output_dir, exist_ok=True)
    
    # Create build directory in the same location as the script
    script_dir = os.path.dirname(os.path.abspath(__file__))
    build_dir = os.path.join(script_dir, "build")
    if os.path.exists(build_dir):
        print(f"🧹 Cleaning existing build directory: {build_dir}")
        import shutil
        shutil.rmtree(build_dir)
    
    print(f"🏗️  Creating build directory: {build_dir}")
    os.makedirs(build_dir, exist_ok=True)
    
    # Find Excel files (exclude backup files)
    xlsx_pattern = os.path.join(args.input_folder, "*.xlsx")
    xlsx_files = glob.glob(xlsx_pattern)
    xlsx_files = [f for f in xlsx_files if not f.endswith('_original.xlsx')]
    
    if not xlsx_files:
        print(f"❌ No XLSX files found in {args.input_folder}")
        sys.exit(1)
    
    # Display configuration
    print("🔄 Ultimate XLSX to PDF Converter")
    print("=" * 60)
    print(f"📂 Input folder:     {args.input_folder}")
    print(f"🏗️  Build folder:     {build_dir}")
    print(f"📂 Output folder:    {output_dir if output_dir != args.input_folder else 'Same as input folder (default)'}")
    print(f"📊 Files to process: {len(xlsx_files)}")
    print(f"🎯 Font strategy:    {args.strategy}")
    
    if args.strategy == 'auto':
        print("   📏 Auto sizing:     ≤10 cols→10pt, ≤20 cols→8pt, ≤30 cols→7pt, >30 cols→6pt")
    else:
        print(f"   📏 Fixed font size:  {args.font_size}pt")
    
    if not OPENPYXL_AVAILABLE:
        print("❌ ERROR: openpyxl not available. Install with: pip3 install openpyxl")
        sys.exit(1)
    
    print("=" * 60)
    
    # Process files
    success_count = 0
    failed_files = []
    build_files = []
    
    for i, xlsx_file in enumerate(xlsx_files, 1):
        print(f"\n[{i}/{len(xlsx_files)}] Processing: {os.path.basename(xlsx_file)}")
        
        # Step 1: Optimize and save to build directory
        build_file = fix_excel_page_setup(xlsx_file, args.strategy, args.font_size, build_dir)
        
        if build_file:
            build_files.append(build_file)
            # Step 2: Convert the build file to PDF
            if convert_to_pdf(build_file, output_dir):
                success_count += 1
            else:
                failed_files.append(f"{os.path.basename(xlsx_file)} (PDF conversion failed)")
        else:
            failed_files.append(f"{os.path.basename(xlsx_file)} (Excel optimization failed)")
    
    # Final summary
    print("\n" + "=" * 60)
    print("📊 PROCESSING COMPLETE!")
    print(f"✅ Successfully processed: {success_count}/{len(xlsx_files)} files")
    print(f"🏗️  Modified Excel files: {build_dir}")
    print(f"📁 PDF files saved to: {output_dir}")
    
    if failed_files:
        print(f"❌ Failed files ({len(failed_files)}):")
        for failed in failed_files:
            print(f"   • {failed}")
    
    if success_count > 0:
        print(f"🏗️  Modified Excel files stored in '{build_dir}' folder")
        print("🎉 All PDFs are optimized to fit content on one page!")
        
        # Clean up build directory if requested
        if args.clean_build:
            print(f"🧹 Cleaning up build directory: {build_dir}")
            import shutil
            shutil.rmtree(build_dir)
            print("✅ Build directory cleaned up successfully")
        else:
            print(f"\n💡 The build directory contains {len(build_files)} modified Excel files.")
            print("   You can safely delete the build folder after verifying your PDFs.")
            print("   Use --clean-build flag to automatically remove it next time.")
    
    print("=" * 60)

if __name__ == "__main__":
    main()