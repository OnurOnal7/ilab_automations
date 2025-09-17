import time
import unicodedata
from tkinter import messagebox
import logging
import re
from selenium import webdriver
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
    sign_in
)


# Service Project Automation for iLab
#
# Author: Onur Onal

# Cals the service project automation
def run_service_project(excel_file_path):
    configure_logging('service_project_automation.log')  # Initialize logging
    error_flag = {'error': False}  # Error flag
    
    # Click the button to create a new service project, or find the service project to be edited.
    def create_or_edit(driver, row):
        nonlocal error_flag
        button = wait_until_clickable(driver, 30, "//*[@id='project_templates_list']/table/tbody/tr/td[2]/span[1]/a", error_flag, True, "Service project create button not found")
        
        if row[0] == 'A':
            if button:
                button.click()
        elif row[0] == 'B' or row[0] == 'C':
            lab_tbody_elements = find_elements_by_xpath(driver, "//table[@id='service_project_templates_list']/tbody", error_flag)
            found = paginated = False
            i = 1
            # Find service project iteratively
            while i < len(lab_tbody_elements):
                tr_elements = find_elements_by_xpath(lab_tbody_elements[i], ".//tr", error_flag)
                # Filter out empty elements
                tr_elements = [tr for tr in tr_elements if tr.get_attribute("id") and tr.get_attribute("id").strip()]
                for idx, tr in enumerate(tr_elements):
                    # Get and normalize the raw text from the span element
                    span_element = find_by_xpath(tr, ".//span[@class='product_title']")
                    raw_text = span_element.get_attribute("textContent")
                    raw_text = unicodedata.normalize("NFKC", raw_text)
                    raw_text = re.sub(r"\s+", " ", raw_text).strip()
                    expected_text = unicodedata.normalize("NFKC", row[1]).strip()
                    if raw_text and expected_text.lower() in raw_text.lower():
                        logging.info(f"Found match for '{row[1]}'")
                        try:
                            lab_tbody_id = lab_tbody_elements[i - 1].get_attribute("id")
                        except Exception as e:
                            logging.warning(f"Failed to get 'id' attribute of lab tbody. Error: {e}")
                            lab_tbody_id = None
                        anchor = find_by_xpath(driver, f"//*[@id='{lab_tbody_id}']/tr/td/strong/a")
                        if anchor:
                            anchor.click()
                            time.sleep(2)
                            index = ord(row[0]) - ord('A')
                            link = find_by_xpath(tr, f".//td[2]//a[{index}]", error_flag, True, "Service project edit or delete button not found")
                            if link:
                                link.click()
                                found = True
                                if row[0] == 'C':
                                    alert = Alert(driver)
                                    alert.accept()
                                    logging.info(f"Service project '{row[1]}' successfully deleted.")
                                    time.sleep(1)
                                break
                if found:
                    break
                if i == 11 and not paginated:
                    # Move to second tab of labs
                    next_button = find_by_xpath(driver, "//*[@id='service_project_templates_content']/div/a[2]")
                    if next_button:
                        next_button.click()
                        time.sleep(3)
                        lab_tbody_elements = find_elements_by_xpath(driver, "//table[@id='service_project_templates_list']/tbody", error_flag)
                        i = 1
                        paginated = True
                    else:
                        break
                else:
                    # Continue iterating over labs
                    i += 2
            if not found:
                # Move back to the previous tab or refresh page if service project is not found
                logging.warning(f"Failed to locate service project '{row[1]}'")
                previous_button = find_by_xpath(driver, "//*[@id='service_project_templates_content']/div/a[1]")
                if previous_button:
                    previous_button.click()
                    time.sleep(3)
                else:
                    driver.refresh()
                row[0] = 'N/A'
        else:
            logging.error(f"Invalid service project operation: {row[0]}.")
            messagebox.showerror("Error", "Invalid service project operation")
            error_flag['error'] = True
            raise ValueError("Invalid service project operation")
        
    # Populate the fields in the overview section
    def enter_overview(driver, row):
        description = wait_until_clickable(driver, 10, "//*[@id='service_project_template_description_ifr']")
        
        # Close the iLab alert if present
        close_button = find_by_xpath(driver, "//i[@class='close icon']")
        if close_button:
            close_button.click()
        
        # Clear the description box if editing a service project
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
                    logging.warning(f"Failed to modify service project description. Error: {e}")
        else:
            name = find_by_xpath(driver, "//*[@id='service_project_template_name']")
            if name:
                name.send_keys(row[1])
             
        # Enter description
        if row[2] and description:
            description.send_keys(row[2][0] + row[2])
            
        # Enter category
        category_dropdown = find_by_xpath(driver, "//*[@id='service_project_template_category_id']")
        if category_dropdown:
            dropdown = Select(category_dropdown)
            if row[3] == 'n' or row[3] == 'N':
                all_options = dropdown.options
                target_text = row[4].strip().lower()
                for option in all_options:
                    if option.text.strip().lower() == target_text:
                        option.click()
                        break
            elif row[3] == 'y' or row[3] == 'Y':
                dropdown.select_by_visible_text("Add new category")
                new_lab_text = find_by_xpath(driver, "//*[@id='new_service_category']")
                if new_lab_text:
                    new_lab_text.send_keys(row[4])
                    
        # Enter summary
        summary = find_by_xpath(driver, "//*[@id='service_project_template_description_field_name']")
        if summary and row[5]:
            summary.clear()
            summary.send_keys(row[5])
        
        # Delete classifications
        deleted_classifications = str(row[6]).split(", ") if row[6] else []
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
        classifications = str(row[7]).split(", ") if row[7] else []
        div = find_by_xpath(driver, "//*[@id='s2id_classification_search']")
        if div:
            text = find_by_xpath(div, f".//input[@id='s2id_autogen1']")
            if text:
                for c in classifications:
                    text.send_keys(c)
                    time.sleep(1.5)
                    text.send_keys(Keys.ENTER)
        
        # Enter time entry
        time_entry_dropdown = find_by_xpath(driver, "//*[@id='service_project_template_timesheet_enabled']")
        if time_entry_dropdown:
            dropdown = Select(time_entry_dropdown)
            if row[8] == 'y' or row[8] == 'Y':
                dropdown.select_by_value("true")
            elif row[8] == 'n' or row[8] == 'N':
                dropdown.select_by_value("false")
            
    # Populate the fields in the visibility section
    def enter_visibility(driver, row):
        # Enter core customer visibility
        internal_visibility_dropdown = find_by_xpath(driver, "//*[@id='service_project_template_internal_permission']")
        if internal_visibility_dropdown:
            dropdown = Select(internal_visibility_dropdown)
            if row[9] == 'A':
                dropdown.select_by_visible_text("Do not allow customer to initiate")
            elif row[9] == 'B':
                dropdown.select_by_visible_text("Allow Customers to Initiate")
                
        # Enter public visibility
        public_visibility_dropdown = find_by_xpath(driver, "//*[@id='service_project_template_public_permission']")
        if public_visibility_dropdown:
            dropdown = Select(public_visibility_dropdown)
            if row[10] == 'y' or row[10] == 'Y':
                dropdown.select_by_value("1")
            elif row[10] == 'n' or row[10] == 'N':
                dropdown.select_by_value("0")
                
    # Populate the fields in the protocol information section
    def enter_protocol_information(driver, row):
        # Enter protocol required
        protocol_required_dropdown = find_by_xpath(driver, "//*[@id='service_project_template_protocol_required']")
        if protocol_required_dropdown:
            dropdown = Select(protocol_required_dropdown)
            if row[11] == 'y' or row[11] == 'Y':
                dropdown.select_by_value("true")
            elif row[11] == 'n' or row[11] == 'N':
                dropdown.select_by_value("false")
        
    # Populate the fields in the ordering and payment information section
    def enter_ordering_and_payment_information(driver, row):
        # Check require quote checkbox
        require_quote_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_require_a_quote']")
        if require_quote_checkbox and row[12]:
            if row[12].lower() == 'y' and not require_quote_checkbox.is_selected():
                require_quote_checkbox.click()
            elif row[12].lower() == 'n' and require_quote_checkbox.is_selected():
                require_quote_checkbox.click()
        
        # Check require payment information checkbox
        require_payment_info_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_require_payment_info_on_initiate']")
        if require_payment_info_checkbox and row[13]:
            if row[13].lower() == 'y' and not require_payment_info_checkbox.is_selected():
                require_payment_info_checkbox.click()
            elif row[13].lower() == 'n' and require_payment_info_checkbox.is_selected():
                require_payment_info_checkbox.click()
        
        # Check accessible through study interface checkbox
        study_interface_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_accessible_through_study_only']")
        if study_interface_checkbox and row[14]:
            if row[14].lower() == 'y' and not study_interface_checkbox.is_selected():
                study_interface_checkbox.click()
            elif row[14].lower() == 'n' and study_interface_checkbox.is_selected():
                study_interface_checkbox.click()
        
    # Populate the fields in the track work options section
    def enter_track_work_options(driver, row):
        # Check assign work to staff checkbox
        assign_work_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_track_assigned_to']")
        if assign_work_checkbox and row[15]:
            if row[15].lower() == 'y' and not assign_work_checkbox.is_selected():
                assign_work_checkbox.click()
            elif row[15].lower() == 'n' and assign_work_checkbox.is_selected():
                assign_work_checkbox.click()
        
        # Check assign a start date checkbox
        start_date_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_track_start_on']")
        if start_date_checkbox and row[16]:
            if row[16].lower() == 'y' and not start_date_checkbox.is_selected():
                start_date_checkbox.click()
            elif row[16].lower() == 'n' and start_date_checkbox.is_selected():
                start_date_checkbox.click()
        
        # Check assign a target end date checkbox
        end_date_checkbox = find_by_xpath(driver, "//*[@id='service_project_template_track_end_on']")
        if end_date_checkbox and row[17]:
            if row[17].lower() == 'y' and not end_date_checkbox.is_selected():
                end_date_checkbox.click()
            elif row[17].lower() == 'n' and end_date_checkbox.is_selected():
                end_date_checkbox.click()
    
    def enter_milestones(driver, row):
        # Collect existing milestones
        existing_milestones = {}
        milestone_items = find_elements_by_xpath(driver, "//li[contains(@class, 'service_row_milestone')]", error_flag)
        for li in milestone_items:
            name_text = find_by_xpath(li, ".//strong//input")
            if name_text:
                input_value = name_text.get_attribute("value").strip().lower()
                existing_milestones[input_value] = li
                
        # Delete milestones
        deleted_milestones = str(row[18]).split(", ") if row[18] else []
        remove_row_helper(existing_milestones, deleted_milestones, "Milestone")
        
        # Enter milestones
        milestones = str(row[19]).split(", ") if row[19] else []
        days = str(row[20]).split(", ") if row[20] else []
        descriptions = str(row[21]).split(", ") if row[21] else []
        for i in range(len(milestones)):
            time.sleep(1)
            save_button = name_text = duration_text = description_text = close_button = None
            if milestones[i].strip().lower() in existing_milestones:
                # Edit existing milestone
                li = existing_milestones.get(milestones[i].strip().lower())
                edit_button = find_by_xpath(li, ".//a[@class='magnific_popup_link' and contains(@href, '/service_project_template/edit_milestone/')]")
                if edit_button:
                    edit_button.click()
                    close_button = wait_until_clickable(driver, 5, "//button[@class='mfp-close' and @title='Close (Esc)']", error_flag, True, "Edit milestone close button not found.")
                    save_button = find_by_xpath(driver, "//*[contains(@id, 'edit_service_project_stage_')]/table/tbody/tr[7]/td/div[2]/a")
                    name_text = find_by_xpath(driver, "//*[@id='service_project_stage_name']")
                    duration_text = find_by_xpath(driver, "//*[@id='service_project_stage_duration']")
                    description_text = find_by_xpath(driver, "//*[@id='service_project_stage_description']")
            else:
                # Add new milestone
                add_button = find_by_xpath(driver, "//*[contains(@id, 'add-milestone-')]")
                if add_button:
                    add_button.click()
                    save_button = find_by_xpath(driver, "//*[contains(@id, 'new_milestone_for_spt_')]/table/tbody/tr[4]/td[2]/span/a[1]")
                    name_text = find_by_xpath(driver, "//*[contains(@id, 'new_milestone_for_spt_')]/table/tbody/tr[1]/td[2]/input")
                    duration_text = find_by_xpath(driver, "//*[contains(@id, 'new_milestone_for_spt_')]/table/tbody/tr[2]/td[2]/input")
                    description_text = find_by_xpath(driver, "//*[contains(@id, 'new_milestone_for_spt_')]/table/tbody/tr[3]/td[2]/textarea")
            if name_text:
                name_text.clear()
                name_text.send_keys(milestones[i])
            if duration_text:
                duration_text.clear()
                duration_text.send_keys(days[i])
            if description_text:
                description_text.clear()
                description_text.send_keys(descriptions[i])
            if save_button:
                save_button.click()
                if close_button:
                    time.sleep(1)
                    close_button.click()
            else:
                logging.warning(f"Failed to save milestone '{milestones[i]}'")
                
    def enter_services(driver, row):
        # Collect existing services
        existing_services = {}
        service_items = find_elements_by_xpath(driver, "//li[contains(@class, 'service_row_service')]", error_flag)
        for li in service_items:
            li_text = li.text.strip().lower()
            li_text = li_text.replace("\n  qty:", "")
            existing_services[li_text] = li
            
        # Delete services
        deleted_services = str(row[22]).split(", ") if row[22] else []
        remove_row_helper(existing_services, deleted_services, "Service")
        
        # Enter services
        services = str(row[23]).split(", ") if row[23] else []
        quantities = str(row[24]).split(", ") if row[24] else []
        for i in range(len(services)):
            time.sleep(1)
            if services[i].strip().lower() not in existing_services:
                # Add new service
                add_button = find_by_xpath(driver, "//*[contains(@id, 'add-service-')]")
                if add_button:
                    add_button.click()
                    service_trs = find_elements_by_xpath(driver, "//div[contains(@id, 'list_of_services_for_spt_')]/table[@class='azlist_table']/tbody/tr", error_flag)
                    for tr in service_trs:
                        tr_text = tr.text.strip().lower()
                        if tr_text == services[i].strip().lower():
                            quantity_text = find_by_xpath(tr, ".//td//input[contains(@name, 'service_project_template[services]')]")
                            if quantity_text:
                                quantity_text.clear()
                                quantity_text.send_keys(quantities[i])
                            submit_button = find_by_xpath(tr, ".//a[@class='spinnable' and contains(@href, '/service_project_template/add_item')]")
                            if submit_button:
                                submit_button.click()
                            break
                    else:
                        logging.warning(f"Service '{services[i]}' not found")
            else:
                # Edit existing service
                li = existing_services.get(services[i].strip().lower())
                quantity_text = find_by_xpath(li, ".//input[@class='spt_service_quantity_input']")
                if quantity_text:
                    quantity_text.clear()
                    quantity_text.send_keys(quantities[i])
         
        # Close service menu if present
        close_button = find_by_xpath(driver, "(//div[@class='t_CloseButtonShift'])[2]")
        if close_button:
            close_button.click()
            
    def enter_forms(driver, row):
        # Collect existing forms
        existing_forms = {}
        form_items = find_elements_by_xpath(driver, "//li[contains(@class, 'service_row_custom_form')]", error_flag)
        for li in form_items:
            li_text = li.text.strip().lower()
            li_text = li_text.replace("\n  qty:", "")
            existing_forms[li_text] = li
            
        # Update existing_rows dictionary keys to remove newline and additional text
        for key in list(existing_forms.keys()):
            new_key = key.split("\n")[0]
            if new_key != key:
                existing_forms[new_key] = existing_forms.pop(key)
        # Delete forms
        deleted_forms = str(row[25]).split(", ") if row[25] else []
        remove_row_helper(existing_forms, deleted_forms, "Form")
        
        # Enter forms
        forms = str(row[26]).split(", ") if row[26] else []
        visibilities = str(row[27]).split(", ") if row[27] else []
        for i in range(len(forms)):
            time.sleep(1)
            # Add new form
            add_button = find_by_xpath(driver, "//*[contains(@id, 'add-form-')]")
            if add_button:
                add_button.click()
                form_trs = find_elements_by_xpath(driver, "//div[contains(@id, 'list_of_custom_forms_for_spt_')]/table[@class='azlist_table']/tbody/tr", error_flag)
                for tr in form_trs:
                    td = find_by_xpath(tr, ".//td[1]")
                    td_text = td.text.strip().lower()
                    if td_text == forms[i].strip().lower():
                        visibility_dropdown = find_by_xpath(tr, ".//select[contains(@class, 'add_custom_form_visibility')]")
                        if visibility_dropdown:
                            dropdown = Select(visibility_dropdown)
                            if visibilities[i] == 'A':
                                dropdown.select_by_value("1")
                            elif visibilities[i] == 'B':
                                dropdown.select_by_value("0")
                        submit_button = find_by_xpath(tr, ".//a[@class='spinnable' and contains(@href, '/service_project_template/add_custom_form')]")
                        if submit_button:
                            submit_button.click()
                        break
                else:
                    logging.warning(f"Form '{forms[i]}' not found")
        
        # Close form menu if present
        close_button = find_by_xpath(driver, "(//div[@class='t_CloseButtonShift'])[3]")
        if close_button:
            close_button.click()
         
    # Helper function to remove forms, milestones and services
    def remove_row_helper(existing_rows, deleted_rows, row_type):
        for r in deleted_rows:
            if r.strip().lower() in existing_rows:
                li = existing_rows.get(r.strip().lower())
                delete_button = find_by_xpath(li, ".//a[@class='spinnable' and contains(@href, '/service_project_template/remove_row/')]")
                if delete_button:
                    delete_button.click()
                    del existing_rows[r.strip().lower()]
            else:
                logging.warning(f"{row_type} to delete '{r}' not found")
        
    # Populates the fields in the service project assignees section
    def enter_project_assignees(driver, row):
        # Remove assignees
        deleted_members = str(row[28]).split(", ") if row[28] else []
        subscribed_table = find_by_xpath(driver, "//*[@id='subscribed_table']")
        if subscribed_table:
            for member in deleted_members:
                time.sleep(1)
                tr = find_by_xpath(subscribed_table, f".//tr[td[normalize-space(text())='{member}']]")
                if tr:
                    delete_button = find_by_xpath(tr, ".//a[contains(@class, 'remove_subscriber')]")
                    if delete_button:
                        try:
                            driver.execute_script("arguments[0].click();", delete_button)
                        except Exception as e:
                            logging.warning(f"Failed to click unsubscribe button. Error: {e}")
                else:
                    logging.warning(f"Member to unsubscribe '{member}' not found")
        
        # Add assignees
        new_members = str(row[29]).split(", ") if row[29] else []
        unsubscribed_table = find_by_xpath(driver, "//*[@id='unsubscribed_table']")
        if unsubscribed_table:
            for member in new_members:
                time.sleep(1)
                tr = find_by_xpath(unsubscribed_table, f".//tr[td[normalize-space(text())='{member}']]")
                if tr:
                    assign_button = find_by_xpath(tr, ".//a[contains(@class, 'add_subscriber')]")
                    if assign_button:
                        try:
                            driver.execute_script("arguments[0].click();", assign_button)
                        except Exception as e:
                            logging.warning(f"Failed to click subscribe button. Error: {e}")
                else:
                    logging.warning(f"Member to subscribe '{member}' not found")

    # Populates the fields in the estimated cost section
    def enter_estimated_cost(driver, row):
        select_elem = find_by_xpath(driver, "//*[@id='select_retainer_type']")
        if select_elem:
            select = Select(select_elem)
            if row[30] == 'A':
                select.select_by_value("1")
            elif row[30] == 'B':
                select.select_by_value("0")
            else:
                logging.warning(f"Unexpected cost buffer: {row[30]}")
        
        amount_text = find_by_xpath(driver, "//*[@id='other_costs']")
        if amount_text:
            amount_text.clear()
            amount_text.send_keys(row[31])
            
        price_notes = find_by_xpath(driver, "//*[@id='service_project_template_price_notes']")
        if price_notes:
            price_notes.clear()
            price_notes.send_keys(row[32])

    # Click the button that saves the service
    def save_service_project(driver):
        button = find_by_xpath(driver, "//*[@id='create_service_project_template_save']", error_flag, True, "Service project save button not found")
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
                
                if row[0] == 'C' or row[0] == 'N/A':
                    continue
                
                enter_overview(driver, row)
                logging.info("Overview entered.")
                enter_visibility(driver, row)
                logging.info("Visibility entered.")
                enter_protocol_information(driver, row)
                logging.info("Protocol information entered.")
                enter_ordering_and_payment_information(driver, row)
                logging.info("Ordering and payment information entered.")
                enter_track_work_options(driver, row)
                logging.info("Track work options entered.")
                enter_milestones(driver, row)
                logging.info("Milestones entered.")
                enter_services(driver, row)
                logging.info("Services entered.")
                enter_forms(driver, row)
                logging.info("Forms entered.")
                enter_project_assignees(driver, row)
                logging.info("Service project assignees entered.")
                enter_estimated_cost(driver, row)
                logging.info("Estimated cost entered.")
                save_service_project(driver)
                logging.info("Service project saved successfully.")
                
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
                logging.info("All service projects have been processed successfully.")
                messagebox.showinfo("Automation Complete", "All service projects have been processed successfully.")
            end_time = time.time()
            elapsed_time = end_time - start_time
            minutes = int(elapsed_time // 60)
            seconds = elapsed_time % 60
            logging.info(f"Automation duration: {minutes} min {seconds:.2f} sec")
        
        return not error_flag['error']
    
    success = main()
    return success
