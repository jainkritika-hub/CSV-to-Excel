import pandas as pd
import os
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

input_file = "input"
output_file = "output"

os.makedirs("output",exist_ok=True)
newfile = os.path.join(output_file,f"salexReport.xlsx")

for file in os.listdir(input_file):
    if file:
        filePath = os.path.join(input_file, file)

        df = pd.read_csv(filePath)

        df["Total"] = df["price"] * df["quantity"]

        summary = df.groupby("product")["Total"].sum().reset_index()
        grand_total = summary["Total"].sum()
        summary.loc[len(summary)] = ["Grand Total", grand_total]

        # df.to_excel(newfile,index=False)

        with pd.ExcelWriter(newfile, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Sales Data", index=False)
            summary.to_excel(writer, sheet_name="Summary", index=False)

            # Access workbook & worksheet for formatting
        workbook = writer.book
        summary_sheet = writer.sheets["Summary"]

        # Bold headers
        for cell in summary_sheet[1]:  # first row
            cell.font = Font(bold=True)

        # Highlight Grand Total row (last row)
        last_row = summary_sheet.max_row
        for cell in summary_sheet[last_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

        # Auto-adjust column widths
        for col in summary_sheet.columns:
            max_length = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            summary_sheet.column_dimensions[col_letter].width = max_length + 2


print("Sales data generated")