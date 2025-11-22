# Attendance Management System (Python + Excel)

This is a **Console-based Attendance Management System** built using **Python** and **openpyxl**.  
It allows you to manage students, subjects, and attendance using **Excel (.xlsx) files**.

---

## ✨ Features

1. **Add Students (Temporary)**
   - Add multiple students with their roll numbers.
   - Data temporarily stored in memory and also saved to `Temprory.txt` as JSON.

2. **Add Subjects (Temporary)**
   - Add one or more subjects for the class.
   - Used while creating the default monthly attendance register.

3. **View Temporary Data**
   - View all temporarily saved **students**.
   - View all temporarily saved **subjects**.

4. **Create Attendance Register**
   - **Default Register**
     - Automatically creates an Excel register (`Attendence_Register.xlsx`) for the **current month**.
     - Adds:
       - Row 1: `Roll no`, `Name`, and dates (1...N)
       - Row 2: Repeating subjects for each date.
       - From Row 3: Students list.
   - **Dynamic Register**
     - You choose:
       - Custom file name
       - Month name
       - Year
     - Then you can manually write data into any cell (A1, B2, etc.).

5. **Read Attendance Register**
   - Opens an existing `.xlsx` register and prints its content in the console.

6. **Edit Attendance Register**
   - Delete rows and columns.
   - Insert rows and columns.
   - Merge and unmerge cells.
   - Write/Update data into a specific cell.

7. **Check Attendance**
   - Reads attendance from the register and calculates:
     - Present days (`y` / `Y`)
     - Absent days (`a` / `A`)
   - Shows per-student attendance summary with total present and absent counts.

---

## 🛠️ Tech Stack

- **Language:** Python 3.x
- **Library:** [openpyxl](https://openpyxl.readthedocs.io/) – for working with Excel files.
- **Files Used:**
  - `main.py` – main Python script (menu + logic)
  - `Temprory.txt` – temporary JSON data for students (roll no & name)
  - `Attendence_Register.xlsx` – generated attendance file

---

## 📦 Requirements

Make sure you have:

- **Python 3.x** installed on your system
- `openpyxl` Python package

Install dependencies using:

```bash
pip install openpyxl
