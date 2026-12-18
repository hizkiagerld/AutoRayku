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

## Open the Mac App

1. Open `dist/AutoRayku.app` in Finder.
2. Click **Choose File or Folder…**. Use **Folder** to include the Word reports in a folder and its subfolders. Use **Word Files** to choose individual reports. Hold **Command (⌘)** while clicking each `.docx` file to select several.
3. Choose an export folder and edit **File Name** if you want to change the suggested name. Click **Change…** to edit the folder or file name before creating the report.
4. Click **Create Monthly Report**. If a file with the default name already exists in the export folder, AutoRayku offers a numbered filename.
5. Review the results. Click **Open Excel Location** to select the workbook in Finder. Missing or invalid dates are left blank in Excel and listed in the app’s results.

The locally built app includes Python and its dependencies.

## Run from the Terminal

Install the Python dependencies once in your project's Python environment.

```bash
python3 -m pip install pandas python-docx xlsxwriter
```

From the project folder, run the following command. Replace `/path/to/monthly-folder` with the folder containing your reports.

```bash
python3 "Monthly Compiler Ver 1.0.py" "/path/to/monthly-folder"
```

You can also pass one or more `.docx` paths. The default workbook name is `Monthly_Report.xlsx` for individual files or the folder name followed by `_Compiled_Report.xlsx` for a folder. Use `--output` with a new `.xlsx` path if the workbook already exists or you want to save it elsewhere.

## Build the Mac App

Run this command with a relocatable, non-framework CPython installation for macOS. Install the Python dependencies above in that environment and install the Xcode Command Line Tools before building.

```bash
python3 macos/build_app.py
```

The build creates `dist/AutoRayku.app` for the Mac architecture running the build.

## Acknowledgements

I developed AutoRayku to reduce the work of combining daily reports and make monthly report automation easier for everyone.
