import time
from tkinter import messagebox
import logging
from selenium import webdriver
from selenium.common import ElementNotInteractableException
from selenium.webdriver import ActionChains
from selenium.webdriver.common.alert import Alert
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.select import Select
from ilab_utils import (
    configure_logging,
    get_excel_range,
    get_column_values,
    navigate_to_url,
    find_by_xpath,
    find_elements_by_xpath,
    wait_until_clickable,
    scroll_into_view,
    toggle_switch,
    sign_in
)


# Service Entry Automation for iLab
#
# Author: Onur Onal


# Calls the service automation.
def run_service(excel_file_path):
    configure_logging('service_automation.log')  # Initialize logging
    error_flag = {'error': False}  # Error flag
    invisible = False  # Checked state for visibility
    
    # Click the button to create a new service, or find the service to be edited.
    def create_or_edit(driver, row):
        nonlocal error_flag
        time.sleep(3)
        
        if row[0] == 'A':
            button = wait_until_clickable(driver, 20, "//a[normalize-space()='Add a Service Template']", error_flag, True,
                                          "Service create button not found")
            if button:
                button.click()
        elif row[0] == 'B' or row[0] == 'C':
            text = wait_until_clickable(driver, 20, "//*[@id='live_search_services_input']", error_flag, True,
                                        "Service search bar not found")
            if text:
                text.send_keys(row[1].strip())
            time.sleep(1)
            button = find_by_xpath(driver, "//*[@id='service_templates_list']/a/img", error_flag, True, "Search button not found")
            if button:
                button.click()
            time.sleep(3)
            dropdown = find_by_xpath(driver, "//*[contains(@id, 'live_search_cat_table_head_')]/tr/td/strong/a", error_flag, True,
                                     "Service not found")
            if dropdown:
                dropdown.click()
            index = ord(row[0]) - ord('A')
            link = find_by_xpath(driver,
                                 f"//*[contains(@id, 'live_search_cat_table_body_')]/tr/td[2]/span/span[1]/a[{index}]/img", error_flag,
                                 True, "Service edit or delete button not found")
            if link:
                link.click()
            
            if row[0] == 'C':
                alert = Alert(driver)
                alert.accept()
                logging.info(f"Service '{row[1]}' successfully deleted.")
                text.clear()
                time.sleep(1)
        else:
            logging.error(f"Invalid service operation: {row[0]}.")
            messagebox.showerror("Error", "Invalid service operation")
            error_flag['error'] = True
            raise ValueError("Invalid service operation")
    
    # Populates the fields in the overview section
    def enter_overview(driver, row):
        description = wait_until_clickable(driver, 10, "//*[@id='asset_description_ifr']")
        
        # Clear the description box if editing a service
        if row[0] == 'B':
            if row[2] and description:
                try:
                    driver.switch_to.frame(description)
                    paragraphs = driver.find_elements(By.TAG_NAME, "p")
                    if paragraphs:
                        for paragraph in paragraphs:
                            paragraph.clear()
                            paragraph.send_keys(row[2])
                    driver.switch_to.default_content()
                except Exception as e:
                    logging.warning(f"Failed to modify service description. Error: {e}")
        else:
            name = find_by_xpath(driver, "//*[@id='asset_name']", error_flag, True, "Service name field not found")
            if name:
                name.send_keys(row[1])
        
        if row[2] and description:
            description.send_keys(row[2][0] + row[2])
        
        dropdown = find_by_xpath(driver, "//*[@id='s2id_asset_category_id']/a/span[2]/b")
        if dropdown:
            dropdown.click()
            
            # Construct the selector for dynamically changing element
            for i in range(1, 10):
                try:
                    text = find_by_xpath(driver, f"//*[@id='s2id_autogen{i}_search']")
                    if text:
                        text.send_keys(row[3])
                        text.send_keys(Keys.ENTER)
                        break
                    else:
                        continue
                except ElementNotInteractableException:
                    continue
        
        text = find_by_xpath(driver, "//*[@id='asset_manufacturer_catalog_number']")
        if text:
            text.clear()
            text.send_keys(row[4])
        
        # Delete classifications
        deleted_classifications = str(row[5]).split(", ") if row[5] else []
        
        # Find all classification elements and their corresponding texts
        classifications_list = find_elements_by_xpath(driver, "//ul[@class='select2-choices']/li[@class='select2-search-choice']", error_flag)
        classifications_text = [element.find_element(By.TAG_NAME, "div").text for element in classifications_list]
        
        for c in deleted_classifications:
            c = c.strip()
            if c in classifications_text:
                index = classifications_text.index(c)
                try:
                    delete = classifications_list[index].find_element(By.TAG_NAME, "a")
                    delete.click()
                except Exception as e:
                    logging.warning(f"Failed to delete classification '{c}'. Error: {e}")
            else:
                logging.warning(f"Classification to delete '{c}' not found.")
        
        # Enter classifications
        classifications = str(row[6]).split(", ") if row[6] else []
        
        div = find_by_xpath(driver, "//*[@id='s2id_classification_search']")
        if div:
            for i in range(2, 12, 2):
                text = find_by_xpath(div, f".//input[@id='s2id_autogen{i}']")
                if text:
                    for c in classifications:
                        text.send_keys(c)
                        time.sleep(3)
                        text.send_keys(Keys.ENTER)
                    break
            
        label_xpath = "//*[@id='overview-section']/div[6]/div"
        checkbox_xpath = "//*[@id='asset_require_payment_info_on_initiate']"
        toggle_switch(driver, row[7], label_xpath, checkbox_xpath)
        
        label_xpath = "//*[@id='overview-section']/div[7]/div"
        checkbox_xpath = "//*[@id='asset_timesheet_enabled']"
        toggle_switch(driver, row[8], label_xpath, checkbox_xpath)
    
    # Populates the fields in the visibility section
    def enter_visibility(driver, row):
        nonlocal invisible
        invisible_radio = find_by_xpath(driver, "//*[@id='asset_public_permission_0']")
        if row[0] != 'A':
            invisible = invisible_radio.is_selected()
        index = 68 - ord(row[9])
        radio_button = find_by_xpath(driver, f"//*[@id='visibility-section']/div[1]/div[{index}]/div/label")
        if radio_button:
            radio_button.click()
        
        label_xpath = "//*[@id='visibility-section']/div[2]/div"
        checkbox_xpath = "//*[@id='asset_public_visibility']"
        toggle_switch(driver, row[10], label_xpath, checkbox_xpath)
    
    # Populates the fields in the prices section
    def enter_prices(driver, row):
        deleted_prices = row[11].split(", ") if row[11] else []
        prices = str(row[12]).split(", ") if row[12] else []
        units = row[13].split(", ") if row[13] else []
        quantities = str(row[14]).split(", ") if row[14] else []
        visibilities = row[15].split(", ") if row[15] else []
        start_dates = row[16].split(", ") if row[16] else []
        end_dates = row[17].split(", ") if row[17] else []
        
        price_rows = find_elements_by_xpath(driver, "//*[contains(@id, 'price_row_')]", error_flag)
        price_rows_map = {}
        
        # Create dictionary for price rows to be found by their letters
        for i in range(len(price_rows)):
            price_type = find_by_xpath(price_rows[i], ".//span[contains(@class, 'select2-chosen')]").text
            
            # Stores the text box index for price units along with the price row
            if price_type == "Internal":
                price_rows_map['A'] = [price_rows[i], (i + 1) * 2]
            elif price_type == "External":
                price_rows_map['B'] = [price_rows[i], (i + 1) * 2]
            elif price_type == "Corporate":
                price_rows_map['C'] = [price_rows[i], (i + 1) * 2]
        
        # Delete prices and removes them from the dictionary
        for price in deleted_prices:
            if price in price_rows_map:
                delete_button = wait_until_clickable(price_rows_map[price][0], 10,
                                                     ".//i[@class='ui icon remove red large']")
                if delete_button:
                    try:
                        delete_button.click()
                        del price_rows_map[price]
                        time.sleep(0.5)
                    except Exception as e:
                        logging.warning(f"Failed to delete '{price}' price row. Error: {e}")
                else:
                    logging.warning(f"Delete button for '{price}' price row not found or not clickable.")
        
        price_row_keys = list(price_rows_map)  # Make dictionary keys iterable
        
        # Enter components of remaining price rows
        for i in range(len(price_row_keys)):
            text = find_by_xpath(price_rows_map[price_row_keys[i]][0],
                                 ".//input[contains(@id, 'price_') and contains(@id, '_price')]")
            if text:
                text.clear()
                text.send_keys(prices[i])
            
            dropdown = find_by_xpath(driver, f"//*[@id='select2-chosen-{price_rows_map[price_row_keys[i]][1]}']")
            if dropdown:
                dropdown.click()
            
            text = find_by_xpath(driver, f"//*[@id='s2id_autogen{price_rows_map[price_row_keys[i]][1]}_search']")
            if text:
                text.send_keys(units[i])
            
            time.sleep(0.5)
            option = find_by_xpath(driver, "//*[contains(@id, 'select2-result-label-')]/span")
            if option:
                option.click()
            
            text = find_by_xpath(price_rows_map[price_row_keys[i]][0], ".//input[contains(@id, '_quantity')]")
            if text:
                text.clear()
                text.send_keys(quantities[i])
            
            radio = find_by_xpath(driver, "//*[@id='asset_public_permission_0']")
            if radio and not invisible:
                select_element = wait_until_clickable(price_rows_map[price_row_keys[i]][0], 10,
                                                      ".//select[contains(@id, 'public_permission')]")
                if select_element:
                    try:
                        select = Select(select_element)
                        selected_option = select.first_selected_option
                        # Set visibility for prices
                        if selected_option.text == "No" and visibilities[i] == 'y':
                            select.select_by_value("1")
                        elif selected_option.text == "Yes" and visibilities[i] == 'n':
                            select.select_by_value("0")
                    except Exception as e:
                        logging.warning(f"Failed to select visibility for price. Error: {e}")
            
            # Enter starting dates of prices
            date = wait_until_clickable(price_rows_map[price_row_keys[i]][0], 10,
                                        ".//input[contains(@id, '_start_date')]")
            if date and start_dates[i].lower() != "always":
                date.clear()
                date.send_keys(start_dates[i])
            
            # Enter end date of prices
            date = wait_until_clickable(price_rows_map[price_row_keys[i]][0], 10,
                                        ".//input[contains(@id, '_end_date')]")
            if date and end_dates[i].lower() != "never":
                date.clear()
                date.send_keys(end_dates[i])
            
            time.sleep(0.5)
            try:
                actions = ActionChains(driver)
                actions.move_by_offset(0, 0).click().perform()
            except Exception as e:
                logging.warning(f"Failed to perform action chain click. Error: {e}")
    
    # Populates the fields in the protocol information section
    def enter_protocol_information(driver, row):
        label_xpath = "//*[@id='protocols-section']/div/div/label"
        checkbox_xpath = "//*[@id='asset_protocol_required']"
        toggle_switch(driver, row[18], label_xpath, checkbox_xpath)
    
    # Populates the fields in the recurring settings section
    def enter_recurring_settings(driver, row):
        label_xpath = "//*[@id='recurring-section']/div[1]/div/label"
        checkbox_xpath = "//*[@id='asset_recurrable']"
        if toggle_switch(driver, row[19], label_xpath, checkbox_xpath):
            label_xpath = "//*[@id='recurring-settings']/div[1]/div/label"
            checkbox_xpath = "//*[@id='asset_recurrence_forced']"
            if toggle_switch(driver, row[20], label_xpath, checkbox_xpath):
                dropdown = find_by_xpath(driver, "//*[@id='s2id_asset_recurrence_pattern']/a/span[2]/b")
                if dropdown:
                    dropdown.click()
                    option = wait_until_clickable(driver, 10,
                                                  f"//div[@id='select2-drop']//div[contains(text(), '{row[21]}')]")
                    if option:
                        option.click()
            
            label_xpath = "//*[@id='recurring-settings']/div[3]/div/label"
            checkbox_xpath = "//*[@id='asset_recurrence_indefinite']"
            if toggle_switch(driver, row[22], label_xpath, checkbox_xpath):
                text = find_by_xpath(driver, "//*[@id='asset_recurrence_indefinite_count']")
                if text:
                    text.clear()
                    text.send_keys(row[23])
            
            if row[24]:
                title = find_by_xpath(driver, "//*[@id='visibility-section']/h2")
                if title:
                    scroll_into_view(driver, title)
                    radio = wait_until_clickable(driver, 10,
                                                 f"//*[@id='recurring-settings']/div[5]/table/tbody/tr[{ord(row[24].lower()) - 96}]/td[1]/div")
                    if radio:
                        radio.click()
    
    # Populates the fields in the custom billing fields section
    def enter_custom_billing_fields(driver, row):
        asphalt_billing_fields = ["|PG101103|||", "ISU|1325|C Williams Fee for Service"]
        geoteaching_billing_fields = ["|PG102457|||", "ISU|1522|Geo Teaching Labs"]
        geoconstruction_billing_fields = ["|PG102459| | |", "ISU|1522|Geoconstruction Lab"]
        structures_billing_fields = ["|PG104658|||", "ISU|9611| Structural Lab Fac"]
        environmental_billing_fields = ["|PG101184|||", "ISU|1519|Cce/Environmental Lab"]
        sensors_billing_fields = ["|PG104658|||DD15721", "ISU|9611|Structural Lab Fac"]
        surveying_billing_fields = ["|PG111481|||", "ISU|1524|CCEE Surveying"]
        
        # Enter custom billing fields according to lab
        for i in range(1, 4):
            custom_field = wait_until_clickable(driver, 10, f"//*[@id='asset_custom_field_{i}']")
            
            if custom_field:
                if i == 1:
                    custom_field.send_keys("SC10088|RC10037|6600")
                else:
                    if "asphalt" in row[3].lower():
                        custom_field.send_keys(asphalt_billing_fields[i - 2])
                    elif "teaching" in row[3].lower():
                        custom_field.send_keys(geoteaching_billing_fields[i - 2])
                    elif "research" in row[3].lower():
                        custom_field.send_keys(geoconstruction_billing_fields[i - 2])
                    elif "structur" in row[3].lower():
                        custom_field.send_keys(structures_billing_fields[i - 2])
                    elif "environment" in row[3].lower():
                        custom_field.send_keys(environmental_billing_fields[i - 2])
                    elif "sensor" in row[3].lower():
                        custom_field.send_keys(sensors_billing_fields[i - 2])
                    elif "survey" in row[3].lower():
                        custom_field.send_keys(surveying_billing_fields[i - 2])
    
    # Populates the fields in the custom forms to include section
    def enter_custom_forms_to_include(driver, row):
        removed_custom_forms = row[25].split(", ") if row[25] else []
        
        for form in removed_custom_forms:
            tr = find_by_xpath(driver, f"//tr[td//label[text()='{form}']]")
            if tr:
                checkbox = find_by_xpath(tr, ".//input[@type='checkbox']")
                if checkbox:
                    try:
                        is_checked = driver.execute_script("return arguments[0].checked;", checkbox)
                        
                        # Click the checkbox only if it's checked
                        if is_checked:
                            scroll_into_view(driver, checkbox)
                            try:
                                driver.execute_script("arguments[0].click();", checkbox)
                            except Exception as e:
                                logging.warning(f"Failed to click checkbox. Error: {e}")
                    
                    except Exception as e:
                        logging.warning(f"Failed to retrieve 'checked' state for checkbox. Error: {e}")
        
        custom_forms = row[26].split(", ") if row[26] else []
        
        for form in custom_forms:
            tr = find_by_xpath(driver, f"//tr[td//label[text()='{form}']]")
            if tr:
                checkbox = find_by_xpath(tr, ".//input[@type='checkbox']")
                if checkbox:
                    try:
                        is_checked = driver.execute_script("return arguments[0].checked;", checkbox)
                        
                        # Click the checkbox only if it's not checked
                        if not is_checked:
                            scroll_into_view(driver, checkbox)
                            try:
                                driver.execute_script("arguments[0].click();", checkbox)
                            except Exception as e:
                                logging.warning(f"Failed to click checkbox. Error: {e}")
                    except Exception as e:
                        logging.warning(f"Failed to retrieve 'checked' state for checkbox. Error: {e}")
    
    # Populates the fields in the service assignees section
    def enter_service_assignees(driver, row):
        unassigned = row[27].split(", ") if row[27] else []
        table = find_by_xpath(driver, "//*[@id='subscribed_table']")
        
        if table:
            for user in unassigned:
                time.sleep(1)
                table_row = find_by_xpath(table, f".//tr[td[normalize-space(text())='{user}']]")
                if table_row:
                    unsubscribe = find_by_xpath(table_row, "./td[4]/a[1]")
                    if unsubscribe:
                        try:
                            driver.execute_script("arguments[0].click();", unsubscribe)
                        except Exception as e:
                            logging.warning(f"Failed to click unsubscribe button. Error: {e}")
        
        assigned = row[28].split(", ") if row[28] else []
        table = find_by_xpath(driver, "//*[@id='unsubscribed_table']")
        
        if table:
            for user in assigned:
                table_row = find_by_xpath(table, f".//tr[td[normalize-space(text())='{user}']]")
                if table_row:
                    subscribe = find_by_xpath(table_row, "./td[4]/a[2]")
                    if subscribe:
                        try:
                            driver.execute_script("arguments[0].click();", subscribe)
                        except Exception as e:
                            logging.warning(f"Failed to click subscribe button. Error: {e}")
    
    # Clicks the button that saves the service
    def save_service(driver):
        button = find_by_xpath(driver, "//*[@id='new_service_save']", error_flag, True, "Service save button not found")
        if button:
            button.click()
    
    # noinspection PyUnreachableCode
    def main():
        nonlocal error_flag
        driver = None
        start_time = time.time()
        try:
            data = get_excel_range(excel_file_path, 'Single Service Items', error_flag)
            logging.info("Excel range retrieved.")
            rows = []
            
            # Populate the list with the column values of each row
            for row in data:
                column_value = get_column_values(row, error_flag)
                if column_value:
                    rows.append(column_value)
            
            logging.info("Column values retrieved for all rows.")
            
            # Instantiate a web driver object and navigates to the URL of the time entry page in iLab
            driver = webdriver.Chrome()
            driver.maximize_window()  # Maximizes the browser window.
            navigate_to_url(driver, "https://iastate.ilab.agilent.com/service_center/5171?tab=services", error_flag)
            
            sign_in(driver, error_flag)
            logging.info("Sign-in successful.")
            
            # Repeat service creation/update process for each row of the Excel worksheet
            for row in rows:
                create_or_edit(driver, row)
                logging.info("Create or edit successfully specified.")
                
                if row[0] == 'C':
                    continue
                
                enter_overview(driver, row)
                logging.info("Overview entered.")
                enter_visibility(driver, row)
                logging.info("Visibility entered.")
                enter_prices(driver, row)
                logging.info("Prices entered.")
                enter_protocol_information(driver, row)
                logging.info("Protocol information entered.")
                enter_recurring_settings(driver, row)
                logging.info("Recurring settings entered.")
                enter_custom_billing_fields(driver, row)
                logging.info("Custom billing fields entered.")
                enter_custom_forms_to_include(driver, row)
                logging.info("Custom forms to include entered.")
                enter_service_assignees(driver, row)
                logging.info("Service assignees entered.")
                save_service(driver)
                logging.info("Service saved successfully.")
        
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
                logging.info("All services have been processed successfully.")
                messagebox.showinfo("Automation Complete", "All services have been processed successfully.")
            end_time = time.time()
            elapsed_time = end_time - start_time
            minutes = int(elapsed_time // 60)
            seconds = elapsed_time % 60
            logging.info(f"Automation duration: {minutes} min {seconds:.2f} sec")
        
        return not error_flag['error']
    
    success = main()
    return success
