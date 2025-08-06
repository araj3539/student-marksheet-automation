import tkinter as tk
from tkinter import filedialog
from openpyxl import load_workbook
import pandas as pd
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

def get_file_path():
  """
  Opens a file dialog to allow the user to select a file in Windows Explorer.

  Returns:
      str: The selected file path.
  """
  root = tk.Tk()
  root.withdraw()  # Hide the main window
  file_path = filedialog.askopenfilename() 
  return file_path

def generate_marksheets(student_data_file, template_file, class_name, exam_type):

    #Subject Mapping
    subject_mapping = {
        "FA1": {
            "Pre N.C": ["Hindi Written", "Hindi Oral", "Maths Written", "Maths Oral", "English Written", "English Oral", "Draw"],
            "N.C": ["Hindi Written", "Hindi Oral", "Maths Written", "Maths Oral", "English Written", "English Oral", "Draw", "G.K Oral"],
            "L.K.G": ["Hindi Written", "Hindi Oral", "Maths Written", "Maths Oral", "English Written", "English Oral", "Draw", "G.K Oral"],
            "U.K.G": ["EVS", "G.K", "Hindi", "Draw", "Maths", "English", "English Writing", "Hindi Writing"],
            1: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths", "M.Maths"],
            2: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths", "M.Maths"],
            3: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths", "M.Maths"],
            4: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths", "M.Maths"],
            5: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths", "M.Maths"],
            6: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths"],
            7: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths"],
            8: ["Science", "G.K", "Hindi", "Hindi Gr.", "Computer", "S.St", "English", "English Gr.", "Maths"]
        }
    }
    student_data = pd.read_excel(student_data_file, sheet_name="FA1")
    template_workbook = load_workbook(template_file)
    template_sheet = template_workbook.active

    try:
        subjects_for_exam_class = subject_mapping["FA1"][class_name]
    except KeyError:
        print(f"Warning: No subject mapping found for {exam_type} in {class_name}. Skipping student: {student_name}")
        
    for index, row in student_data.iterrows():
        student_name = row["Name"]
        roll_no = row["Roll No."]
        father_name = row["Father's Name"]

            # Create a copy of the template workbook
        new_workbook = load_workbook(template_file)
        new_sheet = new_workbook.active

        if class_name in [1,2,3,4,5]:    
            # Fill student data in the copied sheet
            new_sheet['E16'] = student_name
            new_sheet['E17'] = father_name
            new_sheet['E18'] = class_name
            new_sheet['E19'] = roll_no


            # Fill marks data
            for subject in subjects_for_exam_class:
                try:
                    mark_value = row[subject]
                    mark_value1 = row["G"+subject]
                except KeyError:
                    mark_value = "-"
                    mark_value1 = "-"  # Or handle missing marks differently
                # Find the correct cell for the subject in the template 
                # (This part needs to be adjusted based on your template structure)
                # Example: Assuming a simple mapping where subject order matches cell order
                cell_row = 23 + subjects_for_exam_class.index(subject) 
                new_sheet.cell(row=cell_row, column=4).value = mark_value
                new_sheet.cell(row=cell_row, column=5).value = mark_value1

            # Fill total marks, percentage, and grade 
            # (Assuming these calculations are already performed in your student data)
            new_sheet['D33'] = row["Total Marks"]
            new_sheet['D34'] = row["% Marks"] / 100  
            new_sheet['D34'].number_format = '0.00%'
            new_sheet['D35'] = row["Rank"]
            new_sheet['E38'] = row["Total Working Days"]
            new_sheet['E39'] = row["Total Present Days"]

        elif class_name == "Pre N.C":    
            # Fill student data in the copied sheet
            new_sheet['E16'] = student_name
            new_sheet['E17'] = father_name
            new_sheet['E18'] = class_name
            new_sheet['E19'] = roll_no

            # Fill marks data
            for subject in subjects_for_exam_class:
                try:
                    mark_value = row[subject]
                    mark_value1 = row["G"+subject]
                except KeyError:
                    mark_value = "-"
                    mark_value1 = "-"  # Or handle missing marks differently
                # Find the correct cell for the subject in the template 
                # (This part needs to be adjusted based on your template structure)
                # Example: Assuming a simple mapping where subject order matches cell order
                cell_row = 23 + subjects_for_exam_class.index(subject) 
                new_sheet.cell(row=cell_row, column=4).value = mark_value 
                new_sheet.cell(row=cell_row, column=5).value = mark_value1 

            # Fill total marks, percentage, and grade 
            # (Assuming these calculations are already performed in your student data)
            new_sheet['D30'] = row["Total Marks"]
            new_sheet['D31'] = row["% Marks"] / 100  
            new_sheet['D31'].number_format = '0.00%'
            new_sheet['D32'] = row["Rank"]
            new_sheet['E36'] = row["Total Working Days"]
            new_sheet['E37'] = row["Total Present Days"]
        
        elif class_name in [6,7,8]:
              # Fill student data in the copied sheet
            new_sheet['E16'] = student_name
            new_sheet['E17'] = father_name
            new_sheet['E18'] = class_name
            new_sheet['E19'] = roll_no

            # Fill marks data
            for subject in subjects_for_exam_class:
                try:
                    mark_value = row[subject]
                    mark_value1 = row["G"+subject]
                except KeyError:
                    mark_value = "-"
                    mark_value1 = "-"  # Or handle missing marks differently
                # Find the correct cell for the subject in the template 
                # (This part needs to be adjusted based on your template structure)
                # Example: Assuming a simple mapping where subject order matches cell order
                cell_row = 23 + subjects_for_exam_class.index(subject) 
                new_sheet.cell(row=cell_row, column=4).value = mark_value 
                new_sheet.cell(row=cell_row, column=5).value = mark_value1 

            # Fill total marks, percentage, and grade 
            # (Assuming these calculations are already performed in your student data)
            new_sheet['D32'] = row["Total Marks"]
            new_sheet['D33'] = row["% Marks"] / 100  
            new_sheet['D33'].number_format = '0.00%'
            new_sheet['D34'] = row["Rank"]
            new_sheet['E36'] = row["Total Working Days"]
            new_sheet['E37'] = row["Total Present Days"]
        
        elif class_name in ["N.C","L.K.G"]:    
            # Fill student data in the copied sheet
            new_sheet['E16'] = student_name
            new_sheet['E17'] = father_name
            new_sheet['E18'] = class_name
            new_sheet['E19'] = roll_no

            # Fill marks data
            for subject in subjects_for_exam_class:
                try:
                    mark_value = row[subject]
                    mark_value1 = row["G"+subject]
                except KeyError:
                    mark_value = "-"
                    mark_value1 = "-"  # Or handle missing marks differently
                # Find the correct cell for the subject in the template 
                # (This part needs to be adjusted based on your template structure)
                # Example: Assuming a simple mapping where subject order matches cell order
                cell_row = 23 + subjects_for_exam_class.index(subject) 
                new_sheet.cell(row=cell_row, column=4).value = mark_value 
                new_sheet.cell(row=cell_row, column=5).value = mark_value1 

            # Fill total marks, percentage, and grade 
            # (Assuming these calculations are already performed in your student data)
            new_sheet['D31'] = row["Total Marks"]
            new_sheet['D32'] = row["% Marks"] / 100  # Converts 50 → 0.5
            new_sheet['D32'].number_format = '0.00%'
            new_sheet['D33'] = row["Rank"]
            new_sheet['E36'] = row["Total Working Days"]
            new_sheet['E37'] = row["Total Present Days"]
        
        elif class_name == "U.K.G":    
            # Fill student data in the copied sheet
            new_sheet['E16'] = student_name
            new_sheet['E17'] = father_name
            new_sheet['E18'] = class_name
            new_sheet['E19'] = roll_no

            # Fill marks data
            for subject in subjects_for_exam_class:
                try:
                    mark_value = row[subject]
                    mark_value1 = row["G"+subject]
                except KeyError:
                    mark_value = "-"
                    mark_value1 = "-"  # Or handle missing marks differently
                # Find the correct cell for the subject in the template 
                # (This part needs to be adjusted based on your template structure)
                # Example: Assuming a simple mapping where subject order matches cell order
                cell_row = 23 + subjects_for_exam_class.index(subject) 
                new_sheet.cell(row=cell_row, column=4).value = mark_value 
                new_sheet.cell(row=cell_row, column=5).value = mark_value1 

            # Fill total marks, percentage, and grade 
            # (Assuming these calculations are already performed in your student data)
            new_sheet['D31'] = row["Total Marks"]
            new_sheet['D32'] = row["% Marks"] / 100  # Converts 50 → 0.5
            new_sheet['D32'].number_format = '0.00%'
            new_sheet['D33'] = row["Rank"]
            new_sheet['E36'] = row["Total Working Days"]
            new_sheet['E37'] = row["Total Present Days"]

        new_workbook.save(f"{student_name}_marksheet.xlsx")

if __name__ == "__main__":
    print("Select Student data File: ")
    selected_path = get_file_path()
    if not selected_path:
        print("Error: File not selected.")
        exit()
    print("Select Marksheet Template: ")
    selected_path1 = get_file_path()
    if not selected_path:
        print("Error: File not selected.")
        exit()
    
    student_data_file = r"{}".format(selected_path)
    template_file = r"{}".format(selected_path1)

    print("Select Class:")
    print("1. Pre N.C")
    print("2. N.C")
    print("3. L.K.G")
    print("4. U.K.G")
    print("5. Class 1")
    print("6. Class 2")
    print("7. Class 3")
    print("8. Class 4")
    print("9. Class 5")
    print("10. Class 6")
    print("11. Class 7")
    print("12. Class 8")
    class_choice = int(input("Enter the class number: "))
    class_names = ["Pre N.C", "N.C", "L.K.G", "U.K.G", 1, 2, 3, 4, 5, 6, 7, 8]
    class_name = class_names[class_choice - 1]

    exam_type = "FA1"
    generate_marksheets(student_data_file, template_file, class_name, exam_type)