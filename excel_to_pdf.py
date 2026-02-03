#!/usr/bin/env python3
"""
Excel to PDF Converter for Linux
Converts multiple Excel files into a single multi-page PDF using LibreOffice
"""

import os
import subprocess
import glob
from pypdf import PdfWriter, PdfReader
import argparse
import tempfile
import shutil

def check_libreoffice():
    """Check if LibreOffice is installed"""
    try:
        result = subprocess.run(
            ['libreoffice', '--version'],
            capture_output=True,
            text=True,
            timeout=5
        )
        if result.returncode == 0:
            print(f"✓ LibreOffice found: {result.stdout.strip()}")
            return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass
    
    print("✗ LibreOffice not found!")
    print("Install with: sudo apt-get install libreoffice")
    return False

def excel_to_pdf(excel_file, output_dir):
    """
    Convert a single Excel file to PDF using LibreOffice
    Returns the path to the generated PDF
    """
    # LibreOffice headless conversion
    cmd = [
        'libreoffice',
        '--headless',
        '--convert-to', 'pdf',
        '--outdir', output_dir,
        excel_file
    ]
    
    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=30
        )
        
        if result.returncode == 0:
            # Get the expected PDF filename
            base_name = os.path.splitext(os.path.basename(excel_file))[0]
            pdf_file = os.path.join(output_dir, f"{base_name}.pdf")
            
            if os.path.exists(pdf_file):
                return pdf_file
            else:
                print(f"Warning: PDF not created for {excel_file}")
                return None
        else:
            print(f"Error converting {excel_file}: {result.stderr}")
            return None
            
    except subprocess.TimeoutExpired:
        print(f"Timeout converting {excel_file}")
        return None
    except Exception as e:
        print(f"Error converting {excel_file}: {e}")
        return None

def merge_pdfs(pdf_files, output_file):
    """Merge multiple PDF files into a single PDF"""
    writer = PdfWriter()
    
    for pdf_file in pdf_files:
        try:
            reader = PdfReader(pdf_file)
            for page in reader.pages:
                writer.add_page(page)
            print(f"  ✓ Added {os.path.basename(pdf_file)} ({len(reader.pages)} page(s))")
        except Exception as e:
            print(f"  ✗ Error reading {pdf_file}: {e}")
            continue
    
    with open(output_file, "wb") as output:
        writer.write(output)
    
    print(f"\n✅ Merged PDF created: {output_file}")
    print(f"   Total pages: {len(writer.pages)}")

def natural_sort_key(filename):
    """
    Sort files naturally (e.g., file1, file2, file10 instead of file1, file10, file2)
    """
    import re
    return [int(text) if text.isdigit() else text.lower()
            for text in re.split('([0-9]+)', filename)]

def main():
    parser = argparse.ArgumentParser(
        description='Convert multiple Excel files to a single PDF'
    )
    parser.add_argument(
        'input_dir',
        help='Directory containing Excel files (or pattern like "output/*.xlsx")'
    )
    parser.add_argument(
        '-o', '--output',
        default='merged_gradesheets.pdf',
        help='Output PDF filename (default: merged_gradesheets.pdf)'
    )
    parser.add_argument(
        '-k', '--keep-temp',
        action='store_true',
        help='Keep temporary individual PDF files'
    )
    parser.add_argument(
        '-s', '--sort',
        choices=['name', 'natural', 'time'],
        default='natural',
        help='Sort order for files (default: natural)'
    )
    
    args = parser.parse_args()
    
    # Check LibreOffice
    if not check_libreoffice():
        return 1
    
    # Find Excel files
    if '*' in args.input_dir or '?' in args.input_dir:
        # Pattern provided
        excel_files = glob.glob(args.input_dir)
    else:
        # Directory provided
        patterns = ['*.xlsx', '*.xls', '*.xlsm']
        excel_files = []
        for pattern in patterns:
            excel_files.extend(glob.glob(os.path.join(args.input_dir, pattern)))
    
    if not excel_files:
        print(f"No Excel files found in: {args.input_dir}")
        return 1
    
    # Sort files
    if args.sort == 'natural':
        excel_files.sort(key=natural_sort_key)
    elif args.sort == 'name':
        excel_files.sort()
    else:  # time
        excel_files.sort(key=os.path.getmtime)
    
    print(f"\nFound {len(excel_files)} Excel file(s)")
    print("-" * 50)
    
    # Create temporary directory for individual PDFs
    temp_dir = tempfile.mkdtemp() if not args.keep_temp else 'temp_pdfs'
    if args.keep_temp:
        os.makedirs(temp_dir, exist_ok=True)
    
    try:
        pdf_files = []
        
        # Convert each Excel to PDF
        print("\nConverting Excel files to PDF...")
        for i, excel_file in enumerate(excel_files, 1):
            print(f"[{i}/{len(excel_files)}] {os.path.basename(excel_file)}")
            pdf_file = excel_to_pdf(excel_file, temp_dir)
            if pdf_file:
                pdf_files.append(pdf_file)
        
        if not pdf_files:
            print("\n✗ No PDFs were generated successfully")
            return 1
        
        # Merge all PDFs
        print(f"\nMerging {len(pdf_files)} PDF(s)...")
        merge_pdfs(pdf_files, args.output)
        
        # Show file size
        file_size = os.path.getsize(args.output)
        size_mb = file_size / (1024 * 1024)
        print(f"   File size: {size_mb:.2f} MB")
        
    finally:
        # Cleanup temporary directory
        if not args.keep_temp and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
            print(f"\n🗑️  Cleaned up temporary files")
        elif args.keep_temp:
            print(f"\n📁 Temporary PDFs saved in: {temp_dir}")
    
    return 0

if __name__ == "__main__":
    import sys
    sys.exit(main())
