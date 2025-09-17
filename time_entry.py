import logging
from tkinter import messagebox
import time
from selenium import webdriver
from selenium.webdriver import Keys
from ilab_utils import (
    configure_logging,
    get_excel_range,
    get_column_values,
    navigate_to_url,
    find_by_xpath,
    find_by_css,
    wait_until_clickable,
    sign_in
)


# Time-Entry Automation for iLab
#
# Author: Onur Onal


# Calls the time entry automation
def run_time_entry(excel_file_path):
    configure_logging('time_entry_automation.log')  # Initialize logging
    error_flag = {'error': False}  # Error flag

    # Selects the current staff member from the dropdown and clicks the "Add New Row" button
    def add_new_row(driver, row):
        # Waits for the time entry page to load and stores the initial selected staff member in the dropdown.
        wait_until_clickable(driver, 30, "//*[@id='main_page_content']/div[2]/div/div[2]/div[1]/div", error_flag, True, "Failed to load Time Entry page")
        selected = find_by_xpath(driver, "//div[@class='text']").text

        # Selects the staff member from the dropdown if not initially selected.
        if selected and selected != row[0]:
            dropdown = wait_until_clickable(driver, 10, "//*[@id='coreAssociateSelect']/input")
            if dropdown:
                dropdown.click()
                time.sleep(0.1)
                option = wait_until_clickable(driver, 10, f"//div[normalize-space()='{row[0]}']")
                if option:
                    option.click()
                    time.sleep(1.5)
                
        time.sleep(1)
        # Clicks the "Add New Row" button.
        button = find_by_xpath(driver, "//*[@id='timesheets-table']/thead[1]/tr[1]/th[2]/div/button", error_flag, True, "'Add New Row' button not found")
        if button:
            button.click()
            
            # Unchecks "Select all"
            checkbox = find_by_xpath(driver, ".//*[contains(text(), 'Select all')]")
            if checkbox:
                checkbox.click()

    # Enters each job into the "Job" text box
    def enter_jobs(driver, row):
        jobs = str(row[1]).split(", ") if row[1] else []
        service_num = len(row[2].split(", ")) if row[2] else 0
        days = populate_days(row)
        existing_jobs = []
        text = find_by_css(driver, "ul.select2-choices input.select2-input")
        
        for i in range(len(jobs)):
            if text:
                text.send_keys(jobs[i])
                option = wait_until_clickable(driver, 3, f"//div[contains(@class, 'result')]/span[text()='{jobs[i]}']/../..")
                if option:
                    option.click()
                    
                    # Only add jobs that exist
                    existing_jobs.append(jobs[i])
                else:
                    text.clear()
                    
                    # Delete day entries for invalid jobs
                    for j in range(len(days)):
                        for _ in range(service_num):
                            del days[j][service_num * i]
        
        text.send_keys(Keys.TAB)
        
        # Update jobs
        row[1] = ", ".join(existing_jobs)
        
        # Update days
        for i in range(len(days)):
            row[i + 4] = days[i]
            
    # Enters each service into the "Service" text box
    def enter_services(driver, row):
        services = str(row[2]).split(", ") if row[2] else []
        dropdown = find_by_xpath(driver, "//div[@role='combobox']//i[@class='dropdown icon']")

        # Finds and selects each service from the "Service" dropdown.
        for service in services:
            option = find_by_xpath(driver, f"//span[normalize-space()='{service}']")
            if option:
                option.click()

        if dropdown:
            dropdown.click()

    # Finds and clicks on the "Add" button
    def save_new_row(driver):
        button = find_by_xpath(driver, "//button[@class='ui primary button']", error_flag, True, "'Add' button not found")
        if button:
            button.click()

    # Returns a dictionary consisting of each job-service pair in the correct ordering
    def populate_entries(row):
        # Dictionary that stores each job-service pair in the correct order.
        # Key: Job-Service concatenation.
        # Value: Order of the job-service pair.
        entries = {}

        jobs = str(row[1]).split(", ") if row[1] else []
        services = str(row[2]).split(", ") if row[2] else []
        
        # Populates the dictionary, key being the job-service pair and value being its order.
        for i in range(len(jobs)):
            for j in range(len(services)):
                key = f"{jobs[i]}, {services[j]}"  # Concatenates the job and services.
                value = i * len(services) + j  # Calculates the order of the pair being processed.
                entries[key] = value  # Creates the key-value pair.

        return entries

    # Returns a 2D list containing of all the time entries made for each day
    def populate_days(row):
        days = []  # 2D list that stores each entry for each day in the worksheet

        # Populates the 2D list by splitting the values for each day
        for i in range(4, 11):
            day_str = str(row[i]).strip()
            
            # If it starts with "[" and ends with "]", remove them
            if day_str.startswith("[") and day_str.endswith("]"):
                day_str = day_str[1:-1].strip()
            
            # Split by comma and convert each piece to float
            if day_str:
                day_values = [float(x) for x in day_str.split(",")]
            else:
                day_values = []
            
            days.append(day_values)
        
        return days

    # Navigates to the correct week which the time entry will be made
    def find_week(driver, row):
        k = 0

        # Clicks the next week button until the desired week is reached.
        while k < row[3]:
            index = 3 if k == 0 else 4
            button = wait_until_clickable(driver, 10, f"//*[@id='timesheets-table']/thead[1]/tr[1]/th[3]/i[{index}]")
            time.sleep(1)
            if button:
                button.click()
                k += 1

        time.sleep(3)

    # Fills time entry lines for a given staff member
    def update_lines(driver, row, lines, entries):
        i = 1
        j = max(entries.values())

        # Sets the current staff member as an outer key in the "lines" dictionary
        lines[row[0]] = {}
        
        # Adds the rows that are in "entries"
        while j > -1:
            line = find_by_xpath(driver, f"//*[@id='timesheets-table']/tbody[{i}]/tr[1]")
            i += 1
            current_job = find_by_xpath(line, ".//td[1]/a").text
            current_service = find_by_xpath(line, ".//td[3]").text
            if current_job and current_service:
                current_entry = f"{current_job}, {current_service}"
                if current_entry in entries.keys():
                    lines[row[0]][line] = current_entry
                    j -= 1

    # Carries out time entry for each row in the table
    def time_entry(lines, row, entries, days):
        for line, current in lines[row[0]].items():
            boxes = []  # The seven boxes that are present in the current row.

            # The box corresponding to each day of the week is found and added to the list.
            for i in range(4, 11):
                box = find_by_xpath(line, f".//td[{i}]/div/span/b[1]")
                if box:
                    boxes.append(box)
            
            # Adds time for each day in the current row.
            for box, day in zip(boxes, days):
                if current in entries.keys():
                    box_val = day[entries[current]]  # Retrieves a value from each day's list.
                    clicks = int(float(box_val) / 0.25)  # Calculates the amount of arrow clicks needed to reach the value.
                    
                    # Enacts the clicks for each box in the row.
                    for _ in range(clicks):
                        box.click()

    # Save time-entry and navigates back to the current week
    def save_time_entry(driver, row):
        time.sleep(2)
        button = find_by_xpath(driver, "//*[@id='timesheets-action-bar']/a[2]", error_flag, True, "Failed to save time entry")
        if button:
            button.click()
        wait = 6

        # Returns to the current week if time was entered in a future week.
        if row[3] > 0:
            time.sleep(6)
            button = wait_until_clickable(driver, 10, "//*[@id='timesheets-table']/thead[1]/tr[1]/th[3]/i[2]")
            if button:
                button.click()
            wait = 2

        time.sleep(wait)
    
    # noinspection PyUnreachableCode
    def main():
        nonlocal error_flag
        driver = None
        start_time = time.time()
        try:
            data = get_excel_range(excel_file_path, 'Single Time Entry Items', error_flag)
            logging.info("Excel range retrieved.")
            rows = []
    
            # Populates the list with the column values of each row.
            for row in data:
                column_value = get_column_values(row, error_flag)
                if column_value:
                    rows.append(column_value)
                    
            logging.info("Column values retrieved for all rows.")
    
            # Instantiates a web driver object and navigates to the URL of the time entry page in iLab.
            driver = webdriver.Chrome()
            driver.maximize_window()  # Maximizes the browser window.
            navigate_to_url(driver, "https://iastate.ilab.agilent.com/service_centers/5171/timesheets", error_flag)
    
            sign_in(driver, error_flag)
            logging.info("Sign-in successful.")

            # Nested dictionary that will store the rows for each staff member.
            # Outer key: Staff member name.
            # Inner key: Time entry row.
            # Value: Job-Service concatenation.
            lines = {}

            # Repeats time-entry process for each row of the Excel worksheet.
            for row in rows:
                add_new_row(driver, row)
                logging.info("Staff member selected and 'Add New Row' button clicked.")
                enter_jobs(driver, row)
                logging.info("Jobs entered.")
                enter_services(driver, row)
                logging.info("Services entered.")
                save_new_row(driver)
                logging.info("New rows saved.")
                entries = populate_entries(row)  # Dictionary of all the current job-service pairs with their correct order.
                logging.info("Entries dictionary populated.")
                days = populate_days(row)  # 2D list of all the time entries for each day.
                logging.info("Days list populated.")
                find_week(driver, row)  # Navigates to the appropriate week.
                logging.info("Navigated to selected week.")
                update_lines(driver, row, lines, entries)  # Updates the "lines" dictionary.
                logging.info("Lines dictionary updated.")
                time_entry(lines, row, entries, days)  # Carries out the time entry for each row in the table.
                logging.info("Time entered.")
                save_time_entry(driver, row)  # Saves the time entry and resets.
                logging.info("Time entry saved.")
                
        except Exception as e:
            if not error_flag['error']:
                logging.error(f"An error occurred: {e}.")
                messagebox.showerror("Error", "An error occurred.")
                error_flag['error'] = True
        finally:
            # Display completion message, closes browser window, and ends WebDriver Session, and ends WebDriver Session
            if driver:
                driver.quit()
            if not error_flag['error']:
                logging.info("All time entries have been processed successfully.")
                messagebox.showinfo("Automation Complete", "All time entries have been processed successfully.")
            end_time = time.time()
            elapsed_time = end_time - start_time
            minutes = int(elapsed_time // 60)
            seconds = elapsed_time % 60
            logging.info(f"Automation duration: {minutes} min {seconds:.2f} sec")
    
        return not error_flag['error']

    success = main()
    return success
