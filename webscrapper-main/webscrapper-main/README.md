# Student Results Processing Script

## Overview
This Python script processes multiple student result Excel files, extracts relevant data, and consolidates it into a single output Excel file. Additionally, it applies formatting to enhance readability.

## Features
- Reads multiple Excel files from a given folder.
- Extracts student names, roll numbers, and result details.
- Merges data into a single Excel file.
- Applies formatting for better presentation.

## Prerequisites
Ensure you have the following Python libraries installed:
```bash
pip install pandas openpyxl
```

## Script Breakdown
### 1. Importing Necessary Libraries
```python
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
```

### 2. Processing Student Results
```python
def process_student_results(input_folder, output_file):
    all_data = []
    headers = ["Subject Code", "UE", "IA", "Total", "Result"]
    
    for file in filter(lambda f: f.endswith(".xlsx") and not f.startswith("~$"), os.listdir(input_folder)):
        file_path = os.path.join(input_folder, file)
        df = pd.read_excel(file_path, usecols=headers, engine='openpyxl')
        student_name, roll_number = file.replace(".xlsx", "").split('_')
        df.insert(0, "Name", student_name)
        df.insert(1, "Roll Number", roll_number)
        all_data.append(df)
    
    final_df = pd.concat(all_data, ignore_index=True)
    final_df.to_excel(output_file, index=False, engine='openpyxl')
```

### 3. Applying Formatting
```python
    wb = load_workbook(output_file)
    ws = wb.active
    
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')
        cell.fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    
    wb.save(output_file)
```

## Usage
To run the script, use:
```python
process_student_results("path_to_input_folder", "output.xlsx")
```
Replace `path_to_input_folder` with the actual folder path containing student result files.

## Expected Output
The script generates a formatted Excel file containing merged student results.

## Conclusion
This script automates the processing of student result files, ensuring data consistency and improved readability.
