import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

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
    
    wb = load_workbook(output_file)
    ws = wb.active
    
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    wb.save(output_file)

def main():
    process_student_results("student_results", "all_students_results.xlsx")

if __name__ == "__main__":
    main()
