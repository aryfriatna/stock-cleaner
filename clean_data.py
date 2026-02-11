#!/usr/bin/env python3
"""
Stock Balance Data Cleaner
Command line tool untuk membersihkan data Crystal Report
"""

import sys
import pandas as pd
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import subprocess
import os

def convert_xls_to_xlsx(xls_path):
    """Convert .xls to .xlsx using LibreOffice if available, otherwise use pandas"""
    if xls_path.endswith('.xlsx'):
        return xls_path
    
    xlsx_path = xls_path.replace('.xls', '_converted.xlsx')
    
    # Try LibreOffice first
    try:
        result = subprocess.run([
            'libreoffice', '--headless', '--convert-to', 'xlsx',
            '--outdir', os.path.dirname(xls_path),
            xls_path
        ], capture_output=True, timeout=30)
        
        if result.returncode == 0:
            base_name = os.path.splitext(os.path.basename(xls_path))[0]
            converted = os.path.join(os.path.dirname(xls_path), base_name + '.xlsx')
            if os.path.exists(converted):
                return converted
    except:
        pass
    
    # Fallback to pandas
    try:
        df = pd.read_excel(xls_path, engine='xlrd')
        df.to_excel(xlsx_path, index=False)
        return xlsx_path
    except:
        # If all fails, just try to open with openpyxl
        return xls_path

def clean_multi_warehouse_data(df, period_name):
    """Clean data yang include multiple warehouse"""
    print(f"\n=== Membersihkan {period_name} ===")
    print(f"Baris asli: {len(df)}")
    
    df_clean_list = []
    current_inv_code = None
    current_product_name = None
    
    for idx, row in df.iterrows():
        inv_code = row['Inv Code']
        
        # Jika ada Inv Code baru, simpan sebagai current
        if pd.notna(inv_code):
            current_inv_code = str(inv_code).strip()
            current_product_name = str(row['Name']).strip() if pd.notna(row['Name']) else ''
        
        # Skip baris yang tidak punya Division yang valid
        if pd.isna(row['Div']) or str(row['Div']).strip() in ['PCS', 'EA', 'UNIT', 'SET', '']:
            continue
        
        # Ambil data - hanya yang punya Division = PSHOP
        if str(row['Div']).strip() == 'PSHOP':
            warehouse = str(row['WH']).strip() if pd.notna(row['WH']) else ''
            
            # Hanya ambil warehouse GS atau GGS
            if warehouse in ['GS', 'GGS'] and current_inv_code:
                clean_row = {
                    'Inv_Code': current_inv_code,
                    'Product_Name': current_product_name,
                    'Division': 'PSHOP',
                    'Warehouse': warehouse,
                    'Unit': str(row['Unit']).strip() if pd.notna(row['Unit']) else '',
                    'Beginning_Qty': pd.to_numeric(row['Beg. Qty'], errors='coerce'),
                    'Beginning_Value': pd.to_numeric(row['Beg. Value'], errors='coerce'),
                    'Qty_In': pd.to_numeric(row['Qty In'], errors='coerce'),
                    'Value_In': pd.to_numeric(row['Value In'], errors='coerce'),
                    'Qty_Out': pd.to_numeric(row['Qty Out'], errors='coerce'),
                    'Value_Out': pd.to_numeric(row['Value Out'], errors='coerce'),
                    'Ending_Qty': pd.to_numeric(row['End Qty'], errors='coerce'),
                    'Ending_Value': pd.to_numeric(row['End Value.1'], errors='coerce'),
                }
                
                # Replace NaN dengan 0
                for key in ['Beginning_Qty', 'Beginning_Value', 'Qty_In', 'Value_In', 
                           'Qty_Out', 'Value_Out', 'Ending_Qty', 'Ending_Value']:
                    if pd.isna(clean_row[key]):
                        clean_row[key] = 0
                
                df_clean_list.append(clean_row)
    
    df_clean = pd.DataFrame(df_clean_list)
    print(f"Baris bersih: {len(df_clean)}")
    print(f"Produk unik: {df_clean['Inv_Code'].nunique()}")
    
    return df_clean

def calculate_metrics(df, month_count):
    """Calculate Average, Turnover, and Remarks"""
    # Average = Ending Qty / Month Count
    df['Average'] = df['Ending_Qty'] / month_count
    
    # Turnover = Qty Out / (Beginning Qty + Qty In)
    # Handle division by zero
    denominator = df['Beginning_Qty'] + df['Qty_In']
    df['Turnover'] = np.where(denominator != 0, df['Qty_Out'] / denominator, 0)
    
    # Remarks
    # If Turnover >= 30% (0.3) -> FAST MOVING, else SLOW MOVING
    df['Remarks'] = np.where(df['Turnover'] >= 0.3, 'FAST MOVING', 'SLOW MOVING')
    
    return df

def save_to_excel(df, output_path):
    """Save DataFrame to Excel with formatting"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Stock Balance Clean"
    
    # Headers
    headers = ['Inv Code', 'Product Name', 'Division', 'Warehouse', 'Unit',
               'Beginning Qty', 'Beginning Value', 'Qty In', 'Value In', 
               'Qty Out', 'Value Out', 'Ending Qty', 'Ending Value',
               'Average', 'Turnover', 'Remarks']
    
    if 'Period' in df.columns:
        headers.append('Period')
    
    # Style header
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # Write header
    for col, header in enumerate(headers, 1):
        cell = ws.cell(1, col, header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Write data
    for row_idx, row_data in df.iterrows():
        ws_row = row_idx + 2
        
        ws.cell(ws_row, 1, row_data['Inv_Code'])
        ws.cell(ws_row, 2, row_data['Product_Name'])
        ws.cell(ws_row, 3, row_data['Division'])
        ws.cell(ws_row, 4, row_data['Warehouse'])
        ws.cell(ws_row, 5, row_data['Unit'])
        ws.cell(ws_row, 6, row_data['Beginning_Qty'])
        ws.cell(ws_row, 7, row_data['Beginning_Value'])
        ws.cell(ws_row, 8, row_data['Qty_In'])
        ws.cell(ws_row, 9, row_data['Value_In'])
        ws.cell(ws_row, 10, row_data['Qty_Out'])
        ws.cell(ws_row, 11, row_data['Value_Out'])
        ws.cell(ws_row, 12, row_data['Ending_Qty'])
        ws.cell(ws_row, 13, row_data['Ending_Value'])
        
        # New columns
        ws.cell(ws_row, 14, row_data['Average'])
        ws.cell(ws_row, 15, row_data['Turnover'])
        ws.cell(ws_row, 16, row_data['Remarks'])
        
        if 'Period' in df.columns:
            ws.cell(ws_row, 17, row_data['Period'])
        
        # Format numbers
        num_cols = 17 if 'Period' in df.columns else 16
        
        # Standard number format for Qty/Value and Average
        for col in range(6, 15): # 6 to 14 (Average is 14)
            ws.cell(ws_row, col).number_format = '#,##0.00'
            
        # Percentage format for Turnover (col 15)
        ws.cell(ws_row, 15).number_format = '0.00%'
        
        # Color coding
        if row_data['Warehouse'] == 'GGS':
            bg_color = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
            for col in range(1, num_cols + 1):
                ws.cell(ws_row, col).fill = bg_color
        
        if 'Period' in df.columns:
            if 'New product' in str(row_data['Period']):
                for col in range(1, num_cols + 1):
                    ws.cell(ws_row, col).fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            elif 'No data' in str(row_data['Period']):
                for col in range(1, num_cols + 1):
                    ws.cell(ws_row, col).fill = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    
    # Set column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 8
    for col in range(6, 15):
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    ws.column_dimensions['O'].width = 12 # Turnover
    ws.column_dimensions['P'].width = 15 # Remarks
    
    if 'Period' in df.columns:
        ws.column_dimensions['Q'].width = 35
    
    # Freeze panes
    ws.freeze_panes = 'A2'
    
    # Auto filter
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(df) + 1}'
    
    wb.save(output_path)

def process_single_file(file_path, output_path, month_count):
    """Process single file"""
    # Convert if needed
    xlsx_path = convert_xls_to_xlsx(file_path)
    
    # Read and clean
    df = pd.read_excel(xlsx_path)
    df_clean = clean_multi_warehouse_data(df, "File")
    
    # Calculate metrics
    df_clean = calculate_metrics(df_clean, int(month_count))
    
    # Sort
    df_clean = df_clean.sort_values(['Warehouse', 'Inv_Code']).reset_index(drop=True)
    
    # Save
    save_to_excel(df_clean, output_path)
    
    print(f"\n[OK] Success!")
    print(f"Total record: {len(df_clean)}")
    print(f"Produk unik: {df_clean['Inv_Code'].nunique()}")
    for wh in ['GS', 'GGS']:
        count = len(df_clean[df_clean['Warehouse'] == wh])
        if count > 0:
            print(f"Warehouse {wh}: {count} record")

def process_merge_files(file1_path, file2_path, output_path, month_count):
    """Process and merge two files"""
    # Convert if needed
    xlsx1_path = convert_xls_to_xlsx(file1_path)
    xlsx2_path = convert_xls_to_xlsx(file2_path)
    
    # Read and clean
    df1 = pd.read_excel(xlsx1_path)
    df2 = pd.read_excel(xlsx2_path)
    
    df_2025 = clean_multi_warehouse_data(df1, "File 1")
    df_2026 = clean_multi_warehouse_data(df2, "File 2")
    
    # Merge
    df_2025['Key'] = df_2025['Inv_Code'] + '|' + df_2025['Warehouse']
    df_2026['Key'] = df_2026['Inv_Code'] + '|' + df_2026['Warehouse']
    
    df_2026_dict = df_2026.set_index('Key').to_dict('index')
    
    df_merged_list = []
    
    for idx, row_2025 in df_2025.iterrows():
        key = row_2025['Key']
        
        if key in df_2026_dict:
            row_2026 = df_2026_dict[key]
            merged_row = {
                'Inv_Code': row_2025['Inv_Code'],
                'Product_Name': row_2025['Product_Name'],
                'Division': row_2025['Division'],
                'Warehouse': row_2025['Warehouse'],
                'Unit': row_2025['Unit'],
                'Beginning_Qty': row_2025['Beginning_Qty'],
                'Beginning_Value': row_2025['Beginning_Value'],
                'Qty_In': row_2025['Qty_In'] + row_2026['Qty_In'],
                'Value_In': row_2025['Value_In'] + row_2026['Value_In'],
                'Qty_Out': row_2025['Qty_Out'] + row_2026['Qty_Out'],
                'Value_Out': row_2025['Value_Out'] + row_2026['Value_Out'],
                'Ending_Qty': row_2026['Ending_Qty'],
                'Ending_Value': row_2026['Ending_Value'],
                'Period': 'Merged (File 1 + File 2)'
            }
        else:
            merged_row = {
                'Inv_Code': row_2025['Inv_Code'],
                'Product_Name': row_2025['Product_Name'],
                'Division': row_2025['Division'],
                'Warehouse': row_2025['Warehouse'],
                'Unit': row_2025['Unit'],
                'Beginning_Qty': row_2025['Beginning_Qty'],
                'Beginning_Value': row_2025['Beginning_Value'],
                'Qty_In': row_2025['Qty_In'],
                'Value_In': row_2025['Value_In'],
                'Qty_Out': row_2025['Qty_Out'],
                'Value_Out': row_2025['Value_Out'],
                'Ending_Qty': row_2025['Ending_Qty'],
                'Ending_Value': row_2025['Ending_Value'],
                'Period': 'File 1 only (No data in File 2)'
            }
        
        df_merged_list.append(merged_row)
    
    # Add products only in file 2
    for key, row_2026 in df_2026_dict.items():
        if key not in df_2025['Key'].values:
            merged_row = {
                'Inv_Code': row_2026['Inv_Code'],
                'Product_Name': row_2026['Product_Name'],
                'Division': row_2026['Division'],
                'Warehouse': row_2026['Warehouse'],
                'Unit': row_2026['Unit'],
                'Beginning_Qty': row_2026['Beginning_Qty'],
                'Beginning_Value': row_2026['Beginning_Value'],
                'Qty_In': row_2026['Qty_In'],
                'Value_In': row_2026['Value_In'],
                'Qty_Out': row_2026['Qty_Out'],
                'Value_Out': row_2026['Value_Out'],
                'Ending_Qty': row_2026['Ending_Qty'],
                'Ending_Value': row_2026['Ending_Value'],
                'Period': 'File 2 only (New product)'
            }
            df_merged_list.append(merged_row)
    
    df_merged = pd.DataFrame(df_merged_list)
    
    # Calculate metrics
    df_merged = calculate_metrics(df_merged, int(month_count))
    
    df_merged = df_merged.sort_values(['Warehouse', 'Inv_Code']).reset_index(drop=True)
    
    # Save
    save_to_excel(df_merged, output_path)
    
    print(f"\n[OK] Success!")
    print(f"Total record: {len(df_merged)}")
    print(f"Produk unik: {df_merged['Inv_Code'].nunique()}")
    for wh in ['GS', 'GGS']:
        count = len(df_merged[df_merged['Warehouse'] == wh])
        if count > 0:
            print(f"Warehouse {wh}: {count} record")

if __name__ == '__main__':
    if len(sys.argv) < 5:
        print("Usage:")
        print("  Single file: python clean_data.py <input_file> <output_file> single <month_count>")
        print("  Merge files: python clean_data.py <file1> <file2> <output_file> merge <month_count>")
        sys.exit(1)
    
    try:
        if sys.argv[-2] == 'single':
            process_single_file(sys.argv[1], sys.argv[2], sys.argv[-1])
        elif sys.argv[-2] == 'merge':
            process_merge_files(sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[-1])
        else:
            print("Mode harus 'single' atau 'merge'")
            sys.exit(1)
    except Exception as e:
        print(f"Error: {str(e)}", file=sys.stderr)
        sys.exit(1)
