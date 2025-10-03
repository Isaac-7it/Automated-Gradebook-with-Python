import openpyxl as xl
import termcolor

def grades_automation(file_name, new_file_name):
    total = 0
    grades = xl.load_workbook(file_name)
    grades_sheet = grades['Grades']
    # Compute average
    for row in range(2, grades_sheet.max_row + 1):
        for col in range(2, grades_sheet.max_column - 1):
            total += grades_sheet.cell(row, col).value
        avg = round(total / (grades_sheet.max_column - 3), 1)
        grades_sheet.cell(row, 5).value = avg

        # Grading System
        if 100 >= avg >= 90:
            grades_sheet.cell(row, 6).value = 'A'
        elif 90 > avg >= 80:
            grades_sheet.cell(row, 6).value = 'B'
        elif 80 > avg >= 70:
            grades_sheet.cell(row, 6).value = 'C'
        elif 70 > avg >= 60:
            grades_sheet.cell(row, 6).value = 'D'
        elif 60 > avg:
            grades_sheet.cell(row, 6).value = 'F'
        total = 0

    grades.save(new_file_name)

grades_automation('grades_before.xlsx', 'grades.xlsx')
