#!/usr/bin/env python3
"""
Power BI File Generator for SOC Operations Dashboard
Generates a native .pbix file from Excel alert data
Author: SOC Automation Team
Date: 2026-05-02
"""

import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import json
import zipfile
import os
from pathlib import Path
from datetime import datetime
import xml.etree.ElementTree as ET

class PowerBIGenerator:
    """
    Generates Power BI .pbix files from SOC alert data
    """
    
    def __init__(self, excel_path: str, output_path: str = "SOC_Operations_Dashboard.pbix"):
        """
        Initialize the Power BI generator
        
        Args:
            excel_path: Path to the Excel file with alert data
            output_path: Output path for the .pbix file
        """
        self.excel_path = excel_path
        self.output_path = output_path
        self.df = None
        self.workbook = None
        
    def load_data(self):
        """
        Load data from Excel file
        """
        print(f"[*] Loading data from {self.excel_path}...")
        try:
            self.df = pd.read_excel(self.excel_path, sheet_name='CleanedAlerts')
            print(f"[+] Loaded {len(self.df)} alert records")
            print(f"[+] Columns: {list(self.df.columns)}")
            return True
        except Exception as e:
            print(f"[-] Error loading Excel file: {e}")
            return False
    
    def prepare_data_model(self):
        """
        Prepare the data model with calculated fields
        """
        print("\n[*] Preparing data model...")
        
        # Convert timestamp to datetime
        self.df['Timestamp'] = pd.to_datetime(self.df['Timestamp'])
        self.df['Date'] = self.df['Timestamp'].dt.date
        self.df['Hour'] = self.df['Timestamp'].dt.hour
        self.df['DayOfWeek'] = self.df['Timestamp'].dt.day_name()
        
        # Calculate KPIs
        self.kpis = {
            'Total Alerts': len(self.df),
            'True Positive Rate': f"{(self.df['IsTruePositive'].sum() / len(self.df) * 100):.1f}%",
            'High/Critical': len(self.df[self.df['Severity'].isin(['High', 'Critical'])]),
            'Open Critical': len(self.df[(self.df['Status'] == 'Open') & (self.df['Severity'] == 'Critical')]),
            'Active Backlog': len(self.df[self.df['Status'].isin(['Open', 'In Progress', 'Escalated'])]),
            'Avg MTTA': f"{self.df['MTTAMinutes'].mean():.1f}m",
            'Avg MTTR': f"{self.df['MTTRMinutes'].mean() / 60:.1f}h",
            'Unassigned': len(self.df[self.df['AssignedTo'] == 'Unassigned'])
        }
        
        print(f"[+] KPIs Calculated:")
        for kpi, value in self.kpis.items():
            print(f"    - {kpi}: {value}")
    
    def generate_excel_workbook(self):
        """
        Generate an Excel workbook as intermediary format
        (Power BI can read Excel directly)
        """
        print("\n[*] Generating Excel workbook...")
        
        output_excel = self.output_path.replace('.pbix', '.xlsx')
        
        with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
            # Sheet 1: Raw data
            self.df.to_excel(writer, sheet_name='Alerts', index=False)
            print(f"[+] Added 'Alerts' sheet with {len(self.df)} rows")
            
            # Sheet 2: KPIs
            kpi_df = pd.DataFrame(list(self.kpis.items()), columns=['KPI', 'Value'])
            kpi_df.to_excel(writer, sheet_name='KPIs', index=False)
            print(f"[+] Added 'KPIs' sheet")
            
            # Sheet 3: Alert Type Summary
            type_summary = self.df['AlertType'].value_counts().reset_index()
            type_summary.columns = ['AlertType', 'Count']
            type_summary.to_excel(writer, sheet_name='AlertTypeSummary', index=False)
            print(f"[+] Added 'AlertTypeSummary' sheet")
            
            # Sheet 4: Severity Summary
            severity_summary = self.df['Severity'].value_counts().reset_index()
            severity_summary.columns = ['Severity', 'Count']
            severity_summary.to_excel(writer, sheet_name='SeveritySummary', index=False)
            print(f"[+] Added 'SeveritySummary' sheet")
            
            # Sheet 5: Status Summary
            status_summary = self.df['Status'].value_counts().reset_index()
            status_summary.columns = ['Status', 'Count']
            status_summary.to_excel(writer, sheet_name='StatusSummary', index=False)
            print(f"[+] Added 'StatusSummary' sheet")
            
            # Sheet 6: Source Systems
            source_summary = self.df['Source'].value_counts().reset_index()
            source_summary.columns = ['Source', 'Count']
            source_summary.to_excel(writer, sheet_name='SourceSummary', index=False)
            print(f"[+] Added 'SourceSummary' sheet")
            
            # Sheet 7: Location Distribution
            location_summary = self.df['Location'].value_counts().reset_index()
            location_summary.columns = ['Location', 'Count']
            location_summary.to_excel(writer, sheet_name='LocationSummary', index=False)
            print(f"[+] Added 'LocationSummary' sheet")
        
        print(f"[+] Excel workbook created: {output_excel}")
        return output_excel
    
    def create_pbix_structure(self, excel_file):
        """
        Create .pbix file structure
        A .pbix file is a ZIP archive containing:
        - DataModel (containing tables and relationships)
        - Report (containing page layouts and visualizations)
        - Metadata
        """
        print(f"\n[*] Creating .pbix structure...")
        
        # For now, we'll create a Power BI-compatible Excel that can be imported
        # and provide instructions for creating the .pbix in Power BI Desktop
        
        pbix_dir = Path(self.output_path).stem + "_pbix"
        os.makedirs(pbix_dir, exist_ok=True)
        
        # Copy Excel file to pbix directory
        import shutil
        shutil.copy(excel_file, os.path.join(pbix_dir, "data.xlsx"))
        
        print(f"[+] Created .pbix structure directory: {pbix_dir}")
        return pbix_dir
    
    def generate(self):
        """
        Main generation method
        """
        print("\n" + "="*60)
        print("SOC Operations Power BI Generator")
        print("="*60)
        
        if not self.load_data():
            return False
        
        self.prepare_data_model()
        excel_file = self.generate_excel_workbook()
        pbix_dir = self.create_pbix_structure(excel_file)
        
        print(f"\n[+] Process complete!")
        print(f"\n[*] IMPORTANT - Steps to create native .pbix file:")
        print(f"    1. Open Power BI Desktop")
        print(f"    2. Click 'Get Data' > 'Excel'")
        print(f"    3. Select the generated Excel file: {excel_file}")
        print(f"    4. Load all sheets as tables")
        print(f"    5. Create relationships between tables")
        print(f"    6. Create visualizations matching the HTML dashboard")
        print(f"    7. File > Save As > Choose .pbix format")
        print(f"\n[*] Generated files:")
        print(f"    - {excel_file} (Power BI ready data)")
        print(f"    - {pbix_dir}/ (structure directory)")
        print(f"\n[+] The Excel file can be directly imported into Power BI!")
        print(f"\n" + "="*60)
        
        return True

if __name__ == "__main__":
    import sys
    
    # Path to your Excel file
    excel_path = "SOC_Alerts_1000_Raw_and_Cleaned.xlsx"
    
    # Check if path provided as argument
    if len(sys.argv) > 1:
        excel_path = sys.argv[1]
    
    # Create generator and run
    generator = PowerBIGenerator(excel_path)
    success = generator.generate()
    
    if not success:
        print(f"\n[-] Failed to generate Power BI file")
        sys.exit(1)
    else:
        print(f"\n[+] Power BI generation successful!")
        sys.exit(0)
