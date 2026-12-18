![AutoRayku Banner](assets/autorayku-logo.png)

# AutoRayku

AutoRayku combines daily media monitoring reports from Word (`.docx`) into one monthly Excel workbook (`.xlsx`). Media and PR teams can use it to gather a month’s news coverage without copying each article into Excel by hand.

## What AutoRayku does

- Reads reports from one folder, including its subfolders. You can also select individual Word files.
- Extracts headlines, dates, media outlets, journalist names, page numbers, and article links from supported Word tables.
- Groups related news topics and creates a separate Excel tab for each main category.
- Formats the workbook with yellow headers, wrapped text, and column widths adjusted to the content.
- Leaves missing or invalid dates blank in Excel and lists those rows for review.

## Use the Mac app

AutoRayku requires macOS 14 or later. If you already have a built copy, double-click `AutoRayku.app` in Finder. The app includes Python and everything it needs to run.

GitHub contains the project source. If you cloned the repository, [build the Mac app](#build-the-mac-app) to create `dist/AutoRayku.app`.

1. Click **Choose File or Folder…**.
2. Choose **Folder** to include reports in a folder and its subfolders. To pick specific reports, choose **Word Files**. Hold **Command (⌘)** while clicking the files you want.
3. Choose where to save the Excel file. Edit **File Name** if you want a different name.
4. Click **Create Monthly Report**. If the filename already exists in that folder, AutoRayku offers a numbered name.
5. Click **Open Excel Location** to find the finished report in Finder.

## Prepare your Word reports

Choose the `.docx` files you want to include in the monthly workbook. AutoRayku reads tables with a supported category in the first cell, such as **Client News**, **Corporate News**, or **Industry & Regulatory News**.

Put the article number in the first column and the article details in the second. Separate the headline, outlet, journalist, and date with underscores. Use an eight-digit date in the `YYYYMMDD` format before the article link.

A typical article cell looks like this.

```text
City opens a new bus route_Daily News_Rina Putri_20250602 https://example.com/news
```

## Run from Terminal

Install Python 3. In your Python project environment, install the packages AutoRayku uses.

```bash
python3 -m pip install pandas python-docx xlsxwriter
```

Run the command from the AutoRayku project folder. Replace `/path/to/monthly-folder` with the path to your reports.

```bash
python3 "Monthly Compiler Ver 1.0.py" "/path/to/monthly-folder"
```

You can pass one or more `.docx` paths instead of a folder. The default filename is `Monthly_Report.xlsx` for individual files. For a folder, AutoRayku adds `_Compiled_Report.xlsx` to the folder name. Use `--output` to choose a different workbook path.

## Build the Mac app

You need the Xcode Command Line Tools and a relocatable, non-framework CPython installation for macOS. Install the packages from the Terminal section in that Python environment.

Run the following command from the AutoRayku project folder.

```bash
python3 macos/build_app.py
```

The build creates `dist/AutoRayku.app` for the Mac architecture running the build.

## Acknowledgements

I developed AutoRayku to reduce the work of combining daily reports and make monthly report automation easier for everyone.
