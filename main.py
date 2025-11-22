import json
import time
import calendar

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


def addStudent(stnd_name, roll_num, students_dict):
    """
    Adds a student to the temporary dictionary and saves to Temprory.txt
    """
    if roll_num in students_dict:
        print(f"Roll number {roll_num} already exists for student {students_dict[roll_num]}.")
    else:
        students_dict[roll_num] = stnd_name
        # Save students temporarily to a JSON file
        with open("Temprory.txt", "w") as file:
            json.dump(students_dict, file)
        print("Student Added Temporarily")


def allStudents(students_dict):
    """
    Displays all temporarily saved students.
    """
    if not students_dict:
        print("No temporary students added yet.")
        return

    print("----> Total Temporary Saved Students <----")
    for rollnum, student in students_dict.items():
        print(f"{rollnum} - {student}")


def addSubjects(subjt_name, subjects):
    """
    Adds a subject to the set of subjects.
    """
    subjects.add(subjt_name)
    if subjt_name in subjects:
        print("Subject Added Temporarily")


def allSubjects(subjects):
    """
    Displays all temporarily saved subjects.
    """
    if not subjects:
        print("No temporary subjects added yet.")
        return

    print("----> Total Temporary Saved Subjects <----")
    for subj_num, subject in enumerate(subjects, 1):
        print(f"{subj_num} - {subject}")


def createRegister(students_dict, subjects_set):
    """
    Creates an attendance register:
    1. Default register for current month
    2. Dynamic register with custom name, month, year
    """
    print("1. Create Default Register")
    print("2. Create Dynamic Register")

    try:
        userChoice = int(input("Enter your choice : "))
    except ValueError:
        print("Invalid input. Please enter a number.")
        return

    # ------------------ OPTION 1: DEFAULT REGISTER ------------------
    if userChoice == 1:
        TIME = time.localtime()
        formated_time = time.strftime("%B-%Y", TIME)
        year = int(time.strftime("%Y", TIME))
        month = int(time.strftime("%m", TIME))
        total_days = calendar.monthrange(year, month)[1]

        if len(subjects_set) == 0:
            print("Please Add Subjects First")
            return

        base_subjects = list(subjects_set)

        wb = Workbook()
        sheet = wb.active
        sheet.title = formated_time

        # First row headers
        col_headers = ['Roll no', 'Name']
        col_headers.extend([str(day) for day in range(1, total_days + 1)])

        for col_num, header in enumerate(col_headers, 1):
            sheet.cell(row=1, column=col_num, value=header)

        # Second row: Subject names repeating
        subjects_row = ['Subject', '']
        while len(subjects_row) - 2 < total_days:
            subjects_row.extend(base_subjects)
        subjects_row = subjects_row[:total_days + 2]

        for col_num, subject in enumerate(subjects_row, 1):
            sheet.cell(row=2, column=col_num, value=subject)

        # Student data from row 3
        for row_num, (roll_no, name) in enumerate(students_dict.items(), start=3):
            sheet.cell(row=row_num, column=1, value=roll_no)
            sheet.cell(row=row_num, column=2, value=name)

        file_name = "Attendence_Register.xlsx"
        wb.save(file_name)
        print(f"Register created and saved as {file_name}")

    # ------------------ OPTION 2: DYNAMIC REGISTER ------------------
    elif userChoice == 2:
        save_as = input("Enter Register Name : ").strip()
        if not save_as:
            print("Register name cannot be empty.")
            return

        Month = input("Enter a Month Name : ").strip()
        if not Month:
            print("Month name cannot be empty.")
            return

        try:
            Year = int(input("Enter Year : "))
        except ValueError:
            print("Invalid year.")
            return

        wb = Workbook()
        sheet = wb.active
        sheet.title = f"{Month}-{Year}"

        print("---> Write Data into Register <---")
        print("Default Target Cell 1 at Col-1, Row-1")
        print("Type 'exit' for Exiting")

        while True:
            print("Select a Cell Example : A1, B2, C3....Z - A,B,C for Columns, 1,2,3,4.... for Rows. "
                  "When Exceed Z then AA, AB, AC for Columns. \n")
            print("""
            +----+----+----+----+----+----+----+----+----+----+----+
            | 1  | A1 | B1 | C1 | D1 | E1 | F1 | G1 | H1 | ...| Z1 |
            +----+----+----+----+----+----+----+----+----+----+----+
            | 2  | A2 | B2 | C2 | D2 | E2 | F2 | G2 | H2 | ...| Z2 |
            +----+----+----+----+----+----+----+----+----+----+----+
            | 3  | A3 | B3 | C3 | D3 | E3 | F3 | G3 | H3 | ...| Z3 |
            +----+----+----+----+----+----+----+----+----+----+----+
            | 4  | A4 | B4 | C4 | D4 | E4 | F4 | G4 | H4 | ...| Z4 |
            +----+----+----+----+----+----+----+----+----+----+----+
            | 5  | A5 | B5 | C5 | D5 | E5 | F5 | G5 | H5 | ...| Z5 |
            +----+----+----+----+----+----+----+----+----+----+----+
            """)

            cell = input("Enter a Cell Position : ").strip()
            if cell.lower() == 'exit':
                break

            data = input("Enter your data : ")
            if data.lower() == 'exit':
                break

            try:
                sheet[cell] = data
                wb.save(f"{save_as}.xlsx")
                print("Data saved.")
            except Exception as e:
                print(f"Error writing to cell: {e}")
    else:
        print("Invalid choice.")


def readRegister():
    """
    Reads and prints the content of a register file.
    """
    rgstr_name = input("Enter your Register Name (without .xlsx): ").strip()
    if not rgstr_name:
        print("Register name cannot be empty.")
        return

    try:
        wb = load_workbook(f"{rgstr_name}.xlsx")
    except FileNotFoundError:
        print("Register not found!")
        return

    sheet = wb.active
    for values in sheet.iter_rows(values_only=True):
        print(values)


def editRegister():
    """
    Edit operations on a register:
    1. Delete rows/columns
    2. Merge/Unmerge cells
    3. Insert rows/columns
    4. Add data to specific cell
    """
    rgstr_name = input("Enter your register Name (without .xlsx): ").strip()
    if not rgstr_name:
        print("Register name cannot be empty.")
        return

    try:
        wb = load_workbook(f"./{rgstr_name}.xlsx")
    except FileNotFoundError:
        print("Register not found!")
        return

    sheet = wb.active
    print("1. Deleting Rows & Columns")
    print("2. Merging & Unmerging Cells")
    print("3. Inserting Rows & Columns")
    print("4. Add Data to Specific Cell")

    try:
        user_choice = int(input("Select one of the options (1-4) : "))
    except ValueError:
        print("Invalid input.")
        return

    # -------- CASE 1: DELETE ROW / COLUMN --------
    if user_choice == 1:
        print("1. Delete Rows")
        print("2. Delete Columns")
        try:
            select_opt = int(input("Select one of them : "))
        except ValueError:
            print("Invalid input.")
            return

        if select_opt == 1:
            try:
                del_row = int(input("Enter a row number to Delete : "))
            except ValueError:
                print("Invalid row number.")
                return

            if 1 <= del_row <= sheet.max_row:
                sheet.delete_rows(del_row)
                print("Row Deleted Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")
            else:
                print('Row not found !!!')

        elif select_opt == 2:
            try:
                del_cols = int(input("Enter a Column Position to Delete : "))
            except ValueError:
                print("Invalid column number.")
                return

            if 1 <= del_cols <= sheet.max_column:
                sheet.delete_cols(del_cols)
                print("Column Deleted Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")
            else:
                print('Column not found !!!')
        else:
            print("Option Not Exist !!!")

    # -------- CASE 2: MERGE / UNMERGE CELLS --------
    elif user_choice == 2:
        print("Cells Position Example : A1:B1 to merge & Unmerge")
        print("1. Merge Cells")
        print("2. UnMerge Cells")

        try:
            select_opt = int(input("Select option one of them : "))
        except ValueError:
            print("Invalid input.")
            return

        if select_opt == 1:
            select_cell1 = input("Select Cell 1 : ")
            select_cell2 = input("Select Cell 2 : ")

            try:
                sheet.merge_cells(f"{select_cell1}:{select_cell2}")
                print("Cells Merged Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")
            except Exception as e:
                print(f"Error merging cells: {e}")

        elif select_opt == 2:
            select_cell1 = input("Select Cell 1 : ")
            select_cell2 = input("Select Cell 2 : ")

            try:
                sheet.unmerge_cells(f"{select_cell1}:{select_cell2}")
                print("Cells Un-merged Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")
            except Exception as e:
                print(f"Error unmerging cells: {e}")
        else:
            print("Option Not Exist !!!")

    # -------- CASE 3: INSERT ROW / COLUMN --------
    elif user_choice == 3:
        print("Inserting Rows & Columns by entering positions.")
        print("1. Inserting Rows")
        print("2. Inserting Columns")

        try:
            userInput = int(input("Select option one of them : "))
        except ValueError:
            print("Invalid input.")
            return

        if userInput == 1:
            try:
                insert_row = int(input("Enter a Position to Insert Row : "))
            except ValueError:
                print("Invalid row.")
                return

            if insert_row > sheet.max_row + 1:
                print(f"Total Rows exist in Sheet is : {sheet.max_row}")
            else:
                sheet.insert_rows(insert_row)
                print("Row Inserted Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")

        elif userInput == 2:
            try:
                insert_col = int(input("Enter a Position to Insert Column : "))
            except ValueError:
                print("Invalid column.")
                return

            if insert_col > sheet.max_column + 1:
                print(f"Total Cols exist in Sheet is : {sheet.max_column}")
            else:
                sheet.insert_cols(insert_col)
                print("Column Inserted Successfully.")
                wb.save(f"./{rgstr_name}.xlsx")
        else:
            print("Option Not Exist !!!")

    # -------- CASE 4: WRITE VALUE TO CELL --------
    elif user_choice == 4:
        print("Insert Values to Specific Cell Example : A5, B5, C1...")
        input_cell = input("Enter a Cell Position : ").strip()
        input_data = input("Enter a value to Insert : ")

        try:
            sheet[input_cell] = input_data
            print("Value Inserted Successfully.")
            wb.save(f"./{rgstr_name}.xlsx")
        except Exception as e:
            print(f"Error writing to cell: {e}")

    else:
        print("Option Does not exist !!!")


def check_attendence():
    """
    Checks the attendance from a register file.
    Treats:
      'y' or 'Y' -> Present
      'a' or 'A' -> Absent
      None       -> Ignored
      Others     -> Printed as-is
    """
    print("Checking.... Total Attendence")
    register = input("Enter a name of Register (without .xlsx): ").strip()
    if not register:
        print("Register name cannot be empty.")
        return

    try:
        wb = load_workbook(f"{register}.xlsx")
    except FileNotFoundError:
        print("Register not found!")
        return

    sheet = wb.active
    attendence_data = {}

    # Start from row 3 (1: headers, 2: subjects)
    for row in sheet.iter_rows(min_row=3, values_only=True):
        roll_number = row[0]
        student_name = row[1]

        # Skip completely empty rows
        if roll_number is None and student_name is None:
            continue

        attendence_status = {}

        for idx, status in enumerate(row[2:], start=3):
            column_letter = get_column_letter(idx)
            if status in ('y', 'Y'):
                attendence_status[column_letter] = "Present"
            elif status in ('a', 'A'):
                attendence_status[column_letter] = "Absent"
            elif status is None:
                # skip empty cells
                continue
            else:
                # Some other value present (like 'L' for Late etc.)
                attendence_status[column_letter] = str(status)

        attendence_data[roll_number] = {
            "name": student_name,
            "status": attendence_status
        }

    # Print summary
    for roll_number, data in attendence_data.items():
        print(f"\nRoll No : {roll_number}, Name : {data['name']}")
        present_count = sum(1 for s in data['status'].values() if s == "Present")
        absent_count = sum(1 for s in data['status'].values() if s == "Absent")

        for date_col, status in data['status'].items():
            print(f"  Date Column {date_col}: {status}")

        print(f"  Total Present: {present_count}, Total Absent: {absent_count}")


def main():
    print("======> Welcome to Attendence Management System <======")

    students = {}
    subjects = set()
    is_running = True

    while is_running:
        print()
        print("1 - Add Students Temprory")
        print("2 - Add Subjects Temprory")
        print("3 - Show Total Temprory Students")
        print("4 - Show Total Temprory Subjects")
        print("5 - Create Attendence Register")
        print("6 - Read Class Attendence Register")
        print("7 - Edit Attendence Register")
        print("8 - Check Attedence in the end of Month")
        print("9 - Exit")
        print()

        try:
            user_selection = int(input("Enter a Number : "))
        except ValueError:
            print("Invalid Input, please enter a number.")
            continue

        if user_selection == 1:
            # Add Students
            while True:
                student_name = input("Enter a Student Name (or 'exit' to stop): ")
                if student_name.lower() == "exit":
                    break
                try:
                    roll_num = int(input("Enter Roll Number : "))
                except ValueError:
                    print("Invalid Roll Number.")
                    continue
                addStudent(student_name, roll_num, students)
                print("------------------------------")

        elif user_selection == 2:
            # Add Subjects
            while True:
                subject_name = input("Enter a Subject Name (or 'exit' to stop): ")
                if subject_name.lower() == 'exit':
                    break
                addSubjects(subject_name, subjects)
                print("------------------------------")

        elif user_selection == 3:
            allStudents(students)

        elif user_selection == 4:
            allSubjects(subjects)

        elif user_selection == 5:
            createRegister(students, subjects)

        elif user_selection == 6:
            readRegister()

        elif user_selection == 7:
            editRegister()

        elif user_selection == 8:
            check_attendence()

        elif user_selection == 9:
            is_running = False
            print("Exiting... Bye!")
        else:
            print("Invalid Input")


if __name__ == "__main__":
    main()
