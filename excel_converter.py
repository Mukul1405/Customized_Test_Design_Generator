import openpyxl

def replace_br_with_newline(file_path, output_path):
    wb = openpyxl.load_workbook(file_path)

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "<br>" in cell.value:
                    cell.value = cell.value.replace("<br>", "\n")

    wb.save(output_path)


# Example usage
input_file = "test_designs_SI.xlsx"
output_file = "output.xlsx"
replace_br_with_newline(input_file, output_file)
