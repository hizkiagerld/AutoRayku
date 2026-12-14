![AutoRayku Banner](assets/autorayku-logo.png)

# AutoRayku: Your Monthly Media Monitoring Report Compiler

AutoRayku turns dozens of separate Word media monitoring files into one tidy monthly Excel report in seconds. Instead of copying and pasting news tables manually, you only need to run this tool once on your monthly folder. It runs on Python and handles all the sorting and table formatting automatically.

## Features

- **Finds all reports automatically:** Searches your main monthly folder and all sub-folders for Word (`.docx`) files.
- **Reads news tables:** Extracts news data directly from tables inside each Word file.
- **Groups related topics:** Combines multiple related news categories into main categories.
- **Organizes into Excel tabs:** Generates a single Excel file with a separate sheet for each main news category.
- **Formats the table neatly:** Formats headers (yellow, center-aligned) and cells (wrap text) so long titles stay easy to read.
- **Adjusts column sizes:** Sets column widths automatically so text does not look cramped or cut off.

## How to Use

Before you start, make sure **Python** is installed on your computer.

1. **Install the required helper packages (first time only):**
   If this is your first time using AutoRayku, open **Command Prompt** (Windows) or **Terminal** (Mac). Run this command:
   ```bash
   pip install pandas python-docx xlsxwriter
   ```
2. **Open the script file:**
   Open `monthly_compiler.py` using a plain text editor such as **Notepad** or **TextEdit**.
3. **Choose your monthly folder:**
   Find `root_folder_path` inside the file. Change its folder address (path) to point to the main folder of the month you want to process.
4. **Run AutoRayku:**
   In **Command Prompt** or **Terminal**, move to the folder where `monthly_compiler.py` is saved. Run this command:
   ```bash
   python monthly_compiler.py
   ```

## Acknowledgements

I developed AutoRayku to remove repetitive manual recap work and make monthly report automation easier for everyone.
