# -*- coding: utf-8 -*-
"""
================================================================================
AutoRayku, Monthly Media Monitoring Report Compiler
================================================================================
* Author      : Hizkia Gerald Garibaldi
* Email       : hgeraldgaribaldi@gmail.com
* Version     : 1.0.0
* Last Update : 8 September 2025
* Description : Script to compile media monitoring daily reports from 
* Word file into one monthly report Excel File.
*
*
* This software is licensed under the MIT License.
* Copyright (c) [2025] Hizkia Gerald Garibaldi
================================================================================
"""


import argparse
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile

import pandas as pd
from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from lxml.etree import XMLSyntaxError
from xlsxwriter.exceptions import XlsxWriterException


def extract_data_from_docx(docx_path, source, issues):
    try:
        doc = Document(docx_path)
    except (OSError, ValueError, KeyError, BadZipFile, PackageNotFoundError, XMLSyntaxError) as error:
        issues.append(f"{source} — Could not open the document ({error}).")
        return None

    data = {
        'Category': [], 'Date': [], 'Title': [], 'Media': [],
        'Journalist': [], 'Page Number': [], 'Link': []
    }

    category_map = {
        "Client News": "Client News", "Corporate News": "Corporate News",
        "Industry & Regulatory News": "Industry & Regulatory News",
        "Rental & Autopool Industry": "Industry & Regulatory News",
        "Logistic & Express Courier Industry": "Industry & Regulatory News",
        "Car Auction & Selling Industry": "Industry & Regulatory News",
        "Ammonia News": "Industry & Regulatory News",
        "LPG News": "Industry & Regulatory News"
    }

    def get_text_from_element(element):
        text = ''
        for t in element.iter():
            if t.tag == qn('w:t') and t.text:
                text += t.text
        return text.strip()

    for table_number, table in enumerate(doc.tables, start=1):
        if not table.rows or not table.rows[0].cells:
            continue
        first_cell_text = get_text_from_element(table.rows[0].cells[0]._element)
        current_category = category_map.get(first_cell_text)
        if current_category is None:
            category = first_cell_text or "(blank)"
            issues.append(f'{source} — Skipped table {table_number}. Category "{category}" is not recognized.')
            continue

        for row_number, row in enumerate(table.rows[1:], start=2):
            cells_text = [get_text_from_element(cell._element) for cell in row.cells]
            if len(cells_text) < 2 or cells_text[0] == "No." or cells_text[0] == "":
                continue

            # Parse the article fields.
            title, media, journalist, date, link, page_number = "", "-", "-", None, "-", "-"
            combined_text = cells_text[1].strip()

            content_string, separator, url_suffix = combined_text.partition("http")
            if separator:
                link = separator + url_suffix
            content_string = content_string.rstrip()

            extracted_date = content_string[-8:]
            if len(extracted_date) == 8 and extracted_date.isdigit():
                content_string = content_string[:-8]
                try:
                    date = datetime.strptime(extracted_date, "%Y%m%d").date()
                except ValueError:
                    date_issue = f'invalid date "{extracted_date}"'
            else:
                date_issue = "missing date"

            if date is None:
                issues.append(f"{source} — table {table_number}, row {row_number}: {date_issue}.")

            if content_string.endswith('_'):
                content_string = content_string[:-1]

            if content_string:
                content_parts = []
                parts = content_string.split('_')
                for part in parts:
                    if part.lower().startswith("page"):
                        page_number = part.split(" ")[-1]
                    else:
                        content_parts.append(part)

                if content_parts:
                    title = content_parts[0]
                    if len(content_parts) > 1:
                        media = content_parts[1]
                    if len(content_parts) > 2:
                        journalist = content_parts[2]

            if not title:
                title = combined_text


            data['Category'].append(current_category)
            data['Date'].append(date)
            data['Title'].append(title)
            data['Media'].append(media.title())
            data['Journalist'].append(journalist)
            data['Page Number'].append(page_number)
            data['Link'].append(link)

    return pd.DataFrame(data)


def write_excel(master_df, output):
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book

        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'align': 'center',
            'valign': 'vcenter',
            'fg_color': '#FFFF00',
            'border': 1
        })

        date_format = workbook.add_format({'num_format': 'yyyy/mm/dd', 'border': 1, 'valign': 'vcenter'})

        cell_format = workbook.add_format({'border': 1, 'text_wrap': True, 'valign': 'vcenter'})

        client_news_columns = [
            'Tanggal', 'Judul', 'Media', 'Page Number', 'Journalist',
            'Narsum', 'Jabatan', 'Narsum 2', 'Jabatan 2', 'Link'
        ]
        default_columns = [
            'Tanggal', 'Judul', 'Media', 'Page Number', 'Journalist', 'Link'
        ]

        master_df.rename(columns={'Date': 'Tanggal', 'Title': 'Judul'}, inplace=True)

        grouped_by_category = master_df.groupby('Category')

        for category_name, group_data in grouped_by_category:
            safe_sheet_name = re.sub(r'[\\/*?:"<>|]', '', category_name)
            safe_sheet_name = safe_sheet_name[:31]

            if category_name == 'Client News':
                final_columns = client_news_columns
            else:
                final_columns = default_columns

            sheet_data = group_data.reindex(columns=final_columns)

            sheet_data.to_excel(writer, sheet_name=safe_sheet_name, index=False, header=False, startrow=1)

            worksheet = writer.sheets[safe_sheet_name]

            for col_num, value in enumerate(sheet_data.columns.values):
                worksheet.write(0, col_num, value, header_format)

            for idx, col_name in enumerate(sheet_data.columns):
                if col_name == 'Tanggal':
                    col_format = date_format
                else:
                    col_format = cell_format

                series = sheet_data[col_name]
                max_len = max((
                    series.astype(str).map(len).max(),
                    len(str(series.name))
                )) + 2
                final_width = max(min(max_len, 50), 10)
                worksheet.set_column(idx, idx, final_width, col_format)


def is_word_report(path):
    return path.suffix.lower() == ".docx" and not path.name.startswith("~$")


def find_folder_reports(folder, issues):
    def record_walk_error(error):
        issues.append(f"Could not read the folder ({error}).")

    for current, subfolders, filenames in os.walk(folder, onerror=record_walk_error):
        subfolders[:] = sorted(name for name in subfolders if not name.lower().endswith(".app"))
        for filename in sorted(filenames):
            path = Path(current) / filename
            if is_word_report(path):
                yield path, str(path.relative_to(folder))


def compile_reports(paths, output_path=None):
    paths = [path.expanduser().absolute() for path in paths]
    issues = []
    first = paths[0]

    if len(paths) == 1 and first.is_dir():
        folder = first.resolve(strict=True)
        reports = find_folder_reports(folder, issues)
        default_output = folder / f"{folder.name}_Compiled_Report.xlsx"
    else:
        if any(path.is_dir() or not is_word_report(path) for path in paths):
            raise ValueError("Choose one folder or select only Word files (.docx).")
        unique_files = {path.resolve(): path for path in paths}
        reports = (
            (path, path.name if path.parent == first.parent else str(path))
            for path in unique_files.values()
        )
        default_output = first.parent / "Monthly_Report.xlsx"

    output_path = (output_path or default_output).expanduser().absolute()
    report = {"files_found": 0, "files_used": 0, "rows": 0, "output": None, "issues": issues}
    dataframes = []
    for path, source in reports:
        report["files_found"] += 1
        previous_issue_count = len(issues)
        data = extract_data_from_docx(path, source, issues)
        if data is not None and not data.empty:
            dataframes.append(data)
        elif len(issues) == previous_issue_count:
            issues.append(f"{source} — No article rows were found.")

    if dataframes:
        master_df = pd.concat(dataframes, ignore_index=True)
        master_df["Date"] = pd.to_datetime(master_df["Date"], errors="coerce").dt.date
        # Exclusive creation protects existing workbooks, even if two runs target the same file.
        output = output_path.open("xb")
        try:
            with output:
                write_excel(master_df, output)
        except BaseException:
            output_path.unlink(missing_ok=True)
            raise
        report.update(files_used=len(dataframes), rows=len(master_df), output=str(output_path))
    return report


def main():
    parser = argparse.ArgumentParser(description="Combine daily Word reports into a monthly Excel report.")
    parser.add_argument("paths", nargs="+", type=Path, help="One folder or one or more Word reports (.docx)")
    parser.add_argument("--output", type=Path, help="Path for the Excel report")
    parser.add_argument("--json", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()

    try:
        report = compile_reports(args.paths, args.output)
    except FileExistsError:
        report = {"error": "An Excel file with that name already exists. Choose a different name."}
    except (OSError, RuntimeError, ValueError, XlsxWriterException) as error:
        report = {"error": f"Could not create the report. {error}"}

    if args.json:
        print(json.dumps(report, ensure_ascii=False))
    elif "error" in report:
        print(report["error"], file=sys.stderr)
    else:
        print(f"{report['files_used']} of {report['files_found']} files contained articles. Articles included: {report['rows']}.")
        if report["output"]:
            print(f"Report saved to {report['output']}")
        elif not report["files_found"]:
            print("This folder contains no Word reports (.docx).")
        else:
            print("No articles were found to include in the report.")
        for issue in report["issues"]:
            print(f"- {issue}")

    return 1 if "error" in report else 0


if __name__ == "__main__":
    raise SystemExit(main())
