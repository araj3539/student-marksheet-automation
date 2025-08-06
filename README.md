# 📝 Student Marksheet Automation System

Easily generate personalized student marksheets from exam data using powerful Python automation—perfect for teachers, administrators, and schools looking to save time and eliminate manual errors!

---

## 🚀 Project Overview

This tool streamlines the creation of student report cards by reading exam results from Excel files, filling out a beautiful Excel template for each student, and exporting individual marksheets automatically. With support for classes from Pre N.C to Class 8, and easy customization, it’s a one-click solution for generating professional student results.

---

## ✨ Features

- **User-Friendly Interface**: Simple file selection using pop-up dialogs (Tkinter), no coding knowledge necessary.
- **Flexible Class and Exam Support**: Covers Pre N.C, N.C, L.K.G, U.K.G, and Classes 1–8, adaptable for different exams (e.g., FA1, FA2).
- **Dynamic Subject Mapping**: Automatically matches subjects to the right class and exam based on your data.
- **Excel Template Integration**: Fills in an existing marksheet template, including marks, grades, totals, ranks, attendance, and more.
- **Batch Generation**: Creates a separate, named marksheet file (Excel) for every student.
- **Error Resilience**: Graceful handling of missing or mismatched data.

---

## 📂 Files Included

| File                      | Purpose                                                     |
|---------------------------|-------------------------------------------------------------|
| `fa1.py`                  | Main Python script for marksheet generation.                |
| `Pre-N.C-data.xlsx`       | Sample student exam data (multiple exams as sheets).         |
| `Pre-N.C-FA1.xlsx`        | Excel marksheet template for Pre N.C FA1 exam.              |
| `README.md`               | This documentation.                                         |

---

## 🛠️ Tech Stack

- **Python 3.x**
- **Pandas** for data handling
- **OpenPyXL** for Excel operations
- **Tkinter** for selecting files easily

---

## 🎉 How It Works

**Step 1:** Run the script  

**Step 2:** Guided prompts will ask you to:
- Select the Excel data file (e.g., `Pre-N.C-data.xlsx`)
- Select the marksheet template (e.g., `Pre-N.C-FA1.xlsx`)
- Choose the student class

**Step 3:**  
Let the automation do the rest! The script:
- Reads student records and marks from your Excel file
- Maps subjects based on the chosen class/exam
- Fills in the template for each student
- Exports a separate marksheet named after the student (e.g., `Alok Raj_marksheet.xlsx`)

All output files appear in your working folder.

---

## 🖼️ Screenshots

- Sample marksheet template
  <img width="994" height="1408" alt="image" src="https://github.com/user-attachments/assets/be38f90f-1b4c-4e30-b50c-695d7273721f" />

- Dialog prompts for file selection
  <img width="954" height="1024" alt="Screenshot 2025-08-06 172212" src="https://github.com/user-attachments/assets/9747ffc6-e7b6-418d-98cc-3d35fc5e2d40" />

- Output marksheet preview
![Screenshot_6-8-2025_172540_](https://github.com/user-attachments/assets/734157e5-09b9-4913-80d6-1d70aae06036)

---

## 📝 Customization

- **To add/edit classes, exams, or subjects:**  
  Modify the `subject_mapping` dictionary in `fa1.py`.
- **To use a different template:**  
  Match the subject/cell mapping in the script to your template's structure.

---

## 📗 Example Data Structure

*Sample data columns for FA1:*

| Name           | Class    | Roll No. | Father's Name | Hindi Written | … | Total Marks | % Marks | Rank | ... |
|----------------|----------|----------|---------------|---------------|---|-------------|---------|------|-----|
| Alok Raj       | Pre N.C  | 1        | Sanjay Kumar  | 85            | … | 435         | 87.0    | 3    | ... |
| Abhinandan Raj | Pre N.C  | 2        | Sanjay Kumar  | 90            | … | 463         | 92.6    | 2    | ... |

---

## 📦 Installation & Requirements

- Python 3.x
- Install dependencies:
