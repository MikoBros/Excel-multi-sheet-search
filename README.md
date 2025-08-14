# Excel Multi-Sheet Search

## Project description
A Python application with a Tkinter-based GUI for searching text across all worksheets in an Excel file.  
The program allows you to:

- Select an Excel file from your computer.
- Search for a specific string across all sheets.
- Display results in a table containing:
  - Sheet name
  - Cell address
  - Cell value
- Support for `.xlsx`, `.xlsm`, `.xltx`, and `.xltm` formats.

---

## Installation

### Requirements
- Python 3.9 or newer

### Steps
1. Clone the repository:
   ```bash
   git clone https://github.com/your-username/excel-multi-sheet-search.git
   cd excel-multi-sheet-search
   ```
2. Install dependencies:
   ```bash
   pip install openpyxl
   ```
3. Run the application:
   ```bash
   python app.py
   ```

---

## Usage
1. Click **"Choose File"** and select the Excel file.
2. Enter the text you want to search for.
3. Click **"Search"**.  
   Results will appear in a table showing the sheet name, cell address, and cell value.

---

## Technologies
- Python 3
- Tkinter (GUI)
- openpyxl (Excel file handling)

---

## License
This project is licensed under the MIT License.
