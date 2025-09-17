import openpyxl
from datetime import date, timedelta
import time

def run_charge_entry(readpath, writepath):
    start_time = time.time()

    read_workbook = openpyxl.load_workbook(readpath)
    read_worksheet = read_workbook['scw items']
    write_workbook = openpyxl.load_workbook(writepath)
    write_worksheet = write_workbook['in']

    entry_row = 2
    possible_item = 0
    subitem = 0
    item_name = None

    # Get the current date
    today = date.today()

    # Find the last day of the current month
    # Step to next month, then subtract one day to get the last day of the current month
    last_day_of_month = date(today.year, today.month + 1, 1) - timedelta(days=1) if today.month < 12 else date(today.year + 1, 1, 1) - timedelta(days=1)

    # Iterate backward to find the last Friday
    while last_day_of_month.weekday() != 4:
        last_day_of_month -= timedelta(days=1)

    # Format the date
    formatted_date = last_day_of_month.strftime("%m/%d/%y")

    row_index = 1
    for row in read_worksheet.iter_rows(min_row=1, max_col=20, values_only=True):
        if row[0] != 'Subitems' and row[0] != '' and row[0] is not None:
            item_name = f'({row[0]})'

        if subitem == 1:
            if row[0] == '' or row[0] is None:
                if row[1] != '' and row[1] is not None:
                    write_worksheet.cell(row=entry_row, column=1, value=512869)
                    write_worksheet.cell(row=entry_row, column=2, value=f"{row[1]}{item_name}")

                    if row[16] == '' or row[16] is None:
                        write_worksheet.cell(row=entry_row, column=3, value=0)
                    else:
                        write_worksheet.cell(row=entry_row, column=3, value=row[16] / 7)

                    write_worksheet.cell(row=entry_row, column=5, value=formatted_date)
                    write_worksheet.cell(row=entry_row, column=7, value=row[8])

                    if row[15] == '' or row[15] is None:
                        write_worksheet.cell(row=entry_row, column=9, value='PG101184')
                    else:
                        write_worksheet.cell(row=entry_row, column=9, value=row[15])

                    entry_row += 1
            else:
                possible_item += 1
                subitem -= 1

        elif possible_item == 1:
            if row[0] == 'Subitems':
                subitem += 1
                possible_item -= 1
            elif row[0] == '':
                possible_item -= 1

        elif row[0] != '':
            possible_item += 1

        row_index += 1

    write_workbook.save(writepath)

    end_time = time.time()

    print("Process finished.")

    # Calculate and display the total time taken
    total_time = end_time - start_time
    print(f"Total time taken: {total_time} seconds.")
