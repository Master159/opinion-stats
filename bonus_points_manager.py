#!/usr/bin/env python3
"""
Bonus Points Manager for Opinion.trade
Marks markets with bonus points in Excel file and extracts them to a separate sheet

Usage:
    python bonus_points_manager.py
    
Then edit the BONUS_MARKET_IDS list below with your bonus market IDs
"""

import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
import os
from typing import List


# ============================================================================
# CONFIGURATION: SPECIFY BONUS MARKET IDs HERE
# ============================================================================
BONUS_MARKET_IDS = [
    # Example: 61, 120, 219, 96, 234
    # Add your bonus market IDs here
]
# ============================================================================


class BonusPointsManager:
    """Manager for working with bonus point markets"""
    
    def __init__(self, bonus_market_ids: List[int]):
        self.bonus_market_ids = bonus_market_ids
    
    def process_file(self, excel_file: str):
        """
        Marks bonus point markets in Excel file and extracts them to a separate sheet
        
        Args:
            excel_file: path to existing Excel file
        """
        if not os.path.exists(excel_file):
            print(f"❌ File '{excel_file}' not found!")
            return None
        
        if not self.bonus_market_ids:
            print("❌ Bonus ID list is empty! Specify IDs in the script.")
            return None
        
        print(f"\n📝 Processing file '{excel_file}'...")
        print(f"🎁 Bonus point markets: {len(self.bonus_market_ids)}")
        print(f"   IDs: {self.bonus_market_ids}")
        
        wb = openpyxl.load_workbook(excel_file)
        
        # Process "Сводная информация" sheet
        if 'Сводная информация' not in wb.sheetnames:
            print("❌ Sheet 'Сводная информация' not found!")
            return None
        
        ws = wb['Сводная информация']
        
        # Find Market ID column
        headers = [cell.value for cell in ws[1]]
        if 'Market ID' not in headers:
            print("❌ Column 'Market ID' not found!")
            return None
        
        market_id_col = headers.index('Market ID')
        
        # Define styles
        bonus_fill = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')
        bonus_font = Font(bold=True)
        
        # Mark bonus markets and collect rows
        bonus_rows = []
        marked_count = 0
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=False), start=2):
            market_id = row[market_id_col].value
            
            if market_id in self.bonus_market_ids:
                # Mark row with color
                for cell in row:
                    cell.fill = bonus_fill
                    cell.font = bonus_font
                
                # Collect row data
                row_data = [cell.value for cell in row]
                bonus_rows.append(row_data)
                marked_count += 1
        
        print(f"✅ Marked {marked_count} bonus markets")
        
        # Create separate sheet for bonus markets
        if bonus_rows:
            # Delete old bonus sheet if exists
            if 'Бонусные маркеты' in wb.sheetnames:
                del wb['Бонусные маркеты']
            
            # Create new sheet
            bonus_ws = wb.create_sheet('Бонусные маркеты', 1)
            
            # Copy headers
            bonus_ws.append(headers)
            for cell in bonus_ws[1]:
                cell.fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
                cell.font = Font(bold=True, color='FFFFFF')
            
            # Add bonus market data
            for row_data in bonus_rows:
                bonus_ws.append(row_data)
            
            # Auto-adjust column widths
            for col_idx, col_name in enumerate(headers, start=1):
                column_letter = get_column_letter(col_idx)
                max_length = len(str(col_name))
                for cell in bonus_ws[column_letter]:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                bonus_ws.column_dimensions[column_letter].width = min(max_length + 2, 50)
            
            print(f"✅ Created sheet 'Бонусные маркеты' with {len(bonus_rows)} rows")
        
        # Save file
        output_file = excel_file.replace('.xlsx', '_bonus.xlsx')
        wb.save(output_file)
        print(f"✅ Saved: {output_file}")
        
        return output_file


def main():
    """Main function"""
    print("=" * 60)
    print("  Bonus Points Manager for Opinion.trade")
    print("=" * 60)
    print()
    
    # Check if bonus IDs are configured
    if not BONUS_MARKET_IDS:
        print("⚠️  No bonus market IDs configured!")
        print()
        print("Please edit this script and add market IDs to BONUS_MARKET_IDS list")
        print("Example:")
        print("  BONUS_MARKET_IDS = [61, 120, 219, 96, 234]")
        print()
        return
    
    # Find Excel files in data directory
    data_dir = 'data'
    if not os.path.exists(data_dir):
        print(f"❌ Directory '{data_dir}' not found!")
        print("Please create 'data' directory and place Excel files there")
        return
    
    excel_files = [f for f in os.listdir(data_dir) if f.endswith('.xlsx') and not f.startswith('~')]
    
    if not excel_files:
        print(f"❌ No Excel files found in '{data_dir}' directory")
        return
    
    print(f"Found {len(excel_files)} Excel file(s):")
    for idx, filename in enumerate(excel_files, 1):
        print(f"  {idx}. {filename}")
    print()
    
    # Process each file
    manager = BonusPointsManager(BONUS_MARKET_IDS)
    
    for filename in excel_files:
        filepath = os.path.join(data_dir, filename)
        result = manager.process_file(filepath)
        if result:
            print()
    
    print("=" * 60)
    print("Done!")
    print("=" * 60)


if __name__ == '__main__':
    main()
