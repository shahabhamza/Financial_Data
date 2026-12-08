import os
import sys
from pathlib import Path
import openpyxl
from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch

def excel_to_pdf(excel_path, pdf_path):
    """
    Convert an Excel file to PDF format
    """
    try:
        # Load the Excel workbook
        workbook = openpyxl.load_workbook(excel_path, data_only=True)
        
        # Create PDF document
        doc = SimpleDocTemplate(pdf_path, pagesize=A4)
        elements = []
        styles = getSampleStyleSheet()
        
        # Title style
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=16,
            spaceAfter=30,
            alignment=1  # Center alignment
        )
        
        # Add document title
        title = Paragraph(f"Excel File: {Path(excel_path).stem}", title_style)
        elements.append(title)
        
        # Process each worksheet
        for sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]
            
            # Add sheet title
            sheet_title = Paragraph(f"Sheet: {sheet_name}", styles['Heading2'])
            elements.append(sheet_title)
            elements.append(Spacer(1, 12))
            
            # Get data from worksheet
            data = []
            max_row = worksheet.max_row
            max_col = worksheet.max_column
            
            if max_row == 1 and max_col == 1 and worksheet.cell(1, 1).value is None:
                # Empty sheet
                empty_msg = Paragraph("This sheet is empty.", styles['Normal'])
                elements.append(empty_msg)
                elements.append(Spacer(1, 20))
                continue
            
            # Read data from Excel
            for row in worksheet.iter_rows(min_row=1, max_row=max_row, 
                                         min_col=1, max_col=max_col, values_only=True):
                # Convert None values to empty strings and handle other data types
                row_data = []
                for cell in row:
                    if cell is None:
                        row_data.append('')
                    else:
                        row_data.append(str(cell))
                data.append(row_data)
            
            if data:
                # Create table
                table = Table(data)
                
                # Apply table style
                table_style = TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, 0), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                    ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                    ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                    ('FONTSIZE', (0, 1), (-1, -1), 8),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black)
                ])
                
                table.setStyle(table_style)
                elements.append(table)
            
            elements.append(Spacer(1, 20))
        
        # Build PDF
        doc.build(elements)
        return True
        
    except Exception as e:
        print(f"Error converting {excel_path}: {str(e)}")
        return False

def convert_excel_files_in_folder(folder_path):
    """
    Convert all Excel files in the specified folder to PDF
    """
    folder = Path(folder_path)
    
    if not folder.exists():
        print(f"Error: Folder '{folder_path}' does not exist.")
        return
    
    if not folder.is_dir():
        print(f"Error: '{folder_path}' is not a directory.")
        return
    
    # Find all Excel files
    excel_extensions = ['.xlsx', '.xls', '.xlsm']
    excel_files = []
    
    for ext in excel_extensions:
        excel_files.extend(folder.glob(f'*{ext}'))
    
    if not excel_files:
        print(f"No Excel files found in '{folder_path}'")
        return
    
    print(f"Found {len(excel_files)} Excel file(s) to convert:")
    
    converted_count = 0
    failed_count = 0
    
    for excel_file in excel_files:
        print(f"Converting: {excel_file.name}")
        
        # Create PDF filename
        pdf_filename = excel_file.stem + '.pdf'
        pdf_path = folder / pdf_filename
        
        # Convert Excel to PDF
        if excel_to_pdf(excel_file, pdf_path):
            print(f"✓ Successfully converted to: {pdf_filename}")
            converted_count += 1
        else:
            print(f"✗ Failed to convert: {excel_file.name}")
            failed_count += 1
    
    print(f"\nConversion completed:")
    print(f"- Successfully converted: {converted_count} files")
    print(f"- Failed conversions: {failed_count} files")

def main():
    """
    Main function - you can modify the folder path here
    """
    # Default folder path - modify this to your desired folder
    folder_path = input("Enter the folder path containing Excel files (or press Enter for current directory): ").strip()
    
    if not folder_path:
        folder_path = "."  # Current directory
    
    print(f"Converting Excel files in: {os.path.abspath(folder_path)}")
    convert_excel_files_in_folder(folder_path)

if __name__ == "__main__":
    # Check if required packages are installed
    try:
        import openpyxl
        import reportlab
    except ImportError as e:
        print("Error: Required packages not installed.")
        print("Please install them using:")
        print("pip install openpyxl reportlab")
        sys.exit(1)
    
    main()