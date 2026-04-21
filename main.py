import argparse
import csv
import datetime
import os

from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def main():
    parser = argparse.ArgumentParser(description="Simple Excel validator")
    parser.add_argument("workbook", help="Path to Excel file")
    args = parser.parse_args()

    if not os.path.exists(args.workbook):
        print(f"File not found: {args.workbook}")
        return

    error_fill = PatternFill(start_color="FFC0CB", end_color="FFC0CB", fill_type="solid")
    duplicate_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    workbook = load_workbook(args.workbook)

    changes = []
    summary = [["Sheet", "Checked", "Errors(<1)", "Duplicates", "Valid"]]

    for sheet in workbook.worksheets:
        print(f"Processing sheet: {sheet.title}")

        checked = 0
        errors = 0
        duplicates = 0

        seen_values = set()
        duplicate_cells = set()

        # Detect duplicates in column A
        for row in sheet.iter_rows(min_col=1, max_col=1):
            cell = row[0]
            value = cell.value

            if value is None:
                continue
            if isinstance(value, (str, datetime.datetime, datetime.time, bool)):
                continue
            if not isinstance(value, (int, float)):
                continue

            if value in seen_values:
                duplicate_cells.add(cell.coordinate)
            else:
                seen_values.add(value)

        # Validate all numeric cells
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value

                if value is None:
                    continue
                if isinstance(value, (str, datetime.datetime, datetime.time, bool)):
                    continue
                if not isinstance(value, (int, float)):
                    continue

                checked += 1
                was_changed = False

                if value < 1:
                    cell.fill = error_fill
                    errors += 1
                    was_changed = True

                if cell.coordinate in duplicate_cells:
                    cell.fill = duplicate_fill
                    duplicates += 1
                    was_changed = True

                if was_changed:
                    changes.append([sheet.title, cell.coordinate, value, "formatted"])

        valid = checked - errors - duplicates
        if valid < 0:
            valid = 0

        summary.append([sheet.title, checked, errors, duplicates, valid])

    file_name, file_extension = os.path.splitext(args.workbook)
    output_file = f"{file_name}.result{file_extension}"
    workbook.save(output_file)
    print(f"Processed workbook saved: {output_file}")

    with open("changes.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(["Sheet", "Cell", "Value", "Change"])
        writer.writerows(changes)

    print("Changes exported to changes.csv")

    with open("summary.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerows(summary)

    print("Summary exported to summary.csv")


if __name__ == "__main__":
    main()