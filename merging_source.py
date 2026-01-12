"""
Excel Files Merger for Student Population Data
Merges all .xlsx files from a specified folder into a single Excel file with multiple sheets.
Each source file becomes a separate sheet in the output file.
Handles district population data with age-based education level classification.
"""

import pandas as pd
import os
from pathlib import Path

# Education level age ranges
LEVELS = {
    "Pre-primary": (3, 7),
    "Primary": (6, 13),
    "Lower secondary": (12, 16),
    "Upper secondary": (15, 19),
    "University": (18, 23)
}

def merge_excel_files(source_folder, output_folder, output_filename="Merged_File.xlsx"):
    """
    Merge all Excel files from source_folder into a single Excel file.
    
    Parameters:
    -----------
    source_folder : str
        Path to the folder containing Excel files to merge
    output_folder : str
        Path to the folder where the merged file will be saved
    output_filename : str
        Name of the output merged file (default: "Merged_File.xlsx")
    
    Returns:
    --------
    str : Path to the created merged file
    """
    
    # Validate source folder exists
    if not os.path.exists(source_folder):
        raise FileNotFoundError(f"Source folder not found: {source_folder}")
    
    # Create output folder if it doesn't exist
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
        print(f"📁 Created output folder: {output_folder}")
    
    # Get all Excel files in the folder
    excel_files = [f for f in os.listdir(source_folder) if f.endswith('.xlsx')]
    
    if not excel_files:
        raise ValueError(f"No Excel files found in {source_folder}")
    
    print(f"\n📁 Found {len(excel_files)} Excel file(s) to merge")
    print(f"📂 Source folder: {source_folder}")
    print(f"📂 Output folder: {output_folder}")
    
    # Create output path
    output_file = os.path.join(output_folder, output_filename)
    
    # Create a Pandas ExcelWriter object
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for file in excel_files:
            file_path = os.path.join(source_folder, file)
            
            try:
                # Read the first sheet of each file
                df = pd.read_excel(file_path)
                
                # Clean the filename: remove .xlsx and _single_age suffix
                sheet_name = os.path.splitext(file)[0]
                
                # Remove _single_age, single_age, or similar variations
                sheet_name = sheet_name.replace('_single_age', '')
                sheet_name = sheet_name.replace('_single age', '')
                sheet_name = sheet_name.replace('single_age', '')
                sheet_name = sheet_name.replace('single age', '')
                sheet_name = sheet_name.strip('_').strip()
                
                # Excel allows max 31 characters for sheet names
                sheet_name = sheet_name[:31]
                
                # Write to the merged file
                df.to_excel(writer, sheet_name=sheet_name, index=False)
                
                print(f"✅ Added: {sheet_name}")
                
            except Exception as e:
                print(f"❌ Error processing {file}: {str(e)}")
                continue
    
    print(f"\n🎉 All Excel files have been merged successfully!")
    print(f"📄 Saved to: {output_file}")
    
    return output_file


def main():
    """Main function to execute the merge operation."""
    
    # Define the source and output folder paths
    source_folder = r"C:\Users\user\OneDrive - Ministry of Education - Rwanda\Documents\GitHub\student_forecast_project\data\district_source_db"
    output_folder = r"C:\Users\user\OneDrive - Ministry of Education - Rwanda\Documents\GitHub\student_forecast_project\data"
    
    try:
        # Execute the merge
        output_file = merge_excel_files(source_folder, output_folder)
        
        # Verify the output file
        if os.path.exists(output_file):
            file_size = os.path.getsize(output_file) / (1024 * 1024)  # Convert to MB
            print(f"📊 File size: {file_size:.2f} MB")
            
            # Show sheet names
            xls = pd.ExcelFile(output_file)
            print(f"📋 Number of sheets: {len(xls.sheet_names)}")
            print(f"\n📝 Sheet names preview:")
            for i, sheet in enumerate(xls.sheet_names[:10], 1):
                print(f"   {i}. {sheet}")
            if len(xls.sheet_names) > 10:
                print(f"   ... and {len(xls.sheet_names) - 10} more sheets")
            
            print(f"\n📚 Education levels configured:")
            for level, (min_age, max_age) in LEVELS.items():
                print(f"   • {level}: Ages {min_age}-{max_age}")
        
    except Exception as e:
        print(f"\n❌ Error: {str(e)}")
        return 1
    
    return 0


if __name__ == "__main__":
    exit(main())