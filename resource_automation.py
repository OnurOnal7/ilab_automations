import time
from tkinter import messagebox
import logging
from selenium import webdriver
from selenium.common import StaleElementReferenceException
from selenium.webdriver import ActionChains
from selenium.webdriver.common.alert import Alert
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.select import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from ilab_utils import (
    configure_logging,
    get_excel_range,
    get_column_values,
    navigate_to_url,
    find_by_xpath,
    find_elements_by_xpath,
    wait_until_clickable,
    wait_until_visible,
    search_until_success,
    scroll_into_view,
    toggle_switch,
    sign_in,
    toggle_switch_js, delete_popup_announcement
)


# Resource Entry Automation for iLab
#
# Author: Onur Onal


# Calls the resource automation
def run_resource(excel_file_path):
    configure_logging('resource_automation.log')  # Initialize logging
    error_flag = {'error': False}  # Error flag
    
    # Clicks the button to create a new resource or finds the resource to be edited
    def create_or_edit(driver, row):
        nonlocal error_flag
        time.sleep(10)
        
        if row[0] == 'A':
            button = wait_until_clickable(driver, 30, "//*[@id='equipment-more-actions']", error_flag, True,
                                          "'More' dropdown not found")
            if button:
                time.sleep(3)
                button.click()
            link = find_by_xpath(driver, "//*[@id='equipment-actions-menu']/div/a[2]", error_flag, True,
                                 "Add schedule button not found")
            if link:
                link.click()
        elif row[0] == 'B' or row[0] == 'C':
            text = wait_until_clickable(driver, 60, "//*[@id='equipment_search']/div[1]/div/input", error_flag, True,
                                        "Resource search bar not found")
            if text:
                time.sleep(3)
                text.send_keys(row[1])
            button = find_by_xpath(driver, "//*[@id='equipment_search']/div[1]/button", error_flag, True,
                                   "Search button not found")
            if button:
                button.click()
            filtered_resource = wait_until_clickable(driver, 10, f"//tr[@data-name='{row[1]}']")
            if filtered_resource:
                link = find_by_xpath(filtered_resource,
                                     ".//a[contains(@class, 'tipsy_tip') and contains(@href, '/equipment_settings/')]",
                                     error_flag,
                                     True, "Resource edit button not found")
                if link:
                    link.click()
            
            if row[0] == 'C':
                time.sleep(5)
                button = find_by_xpath(driver, "//*[@id='remove-schedule-button']", error_flag, True,
                                       'Remove schedule button not found')
                if button:
                    button.click()
                alert_button = find_by_xpath(driver, "//*[@id='remove-prompt-modal']/div[4]/div/div[2]", error_flag,
                                             True,
                                             'Remove confirm button not found')
                if alert_button:
                    try:
                        alert_button.click()
                        WebDriverWait(driver, 10).until(EC.alert_is_present())
                        alert = Alert(driver)
                        alert.accept()
                        logging.info(f"Resource '{row[1]}' successfully deleted.")
                        time.sleep(1)
                    except Exception as e:
                        logging.warning(f"Failed to accept alert. Error: {e}")
        else:
            logging.error(f"Invalid resource operation: {row[0]}.")
            messagebox.showerror("Error", "Invalid resource operation")
            error_flag['error'] = True
            raise ValueError("Invalid resource operation")
    
    # Populates all sections in the General Settings tab
    def enter_general_settings(driver, row):
        def enter_basic_information():
            description = wait_until_clickable(driver, 10,
                                               "//*[contains(@id, 'description_equipment_settings_') and contains(@id, '_ifr')]")
            # Clears the description box if editing a resource
            if row[0] == 'B':
                if row[3] and description:
                    try:
                        driver.switch_to.frame(description)
                        paragraphs = driver.find_elements(By.TAG_NAME, "p")
                        if paragraphs:
                            for paragraph in paragraphs:
                                paragraph.clear()
                                paragraph.send_keys(row[3])
                        driver.switch_to.default_content()
                    except Exception as e:
                        logging.warning(f"Failed to modify resource description. Error: {e}")
            else:
                name = find_by_xpath(driver, "//*[@id='equipment_settings_name']", error_flag, True,
                                     "Resource name field not found")
                if name:
                    name.clear()
                    name.send_keys(row[1])
            
            if row[3] and description:
                description.send_keys(row[3][0] + row[3])
            
            dropdown = find_by_xpath(driver, "//*[@id='basic-information']/div[3]/div/div/div/input")
            if dropdown:
                dropdown.click()
                
                # Creates a new lab
                if row[13] == 'y' or row[13] == 'Y':
                    option = wait_until_clickable(driver, 10,
                                                  "//div[@class='menu transition visible']//div[text()='Add new category']")
                    if option:
                        option.click()
                        dropdown = wait_until_clickable(driver, 10, "//*[@id='equipment_settings_new_category']")
                
                lab = row[14]
                
                # Set lab as geotechnical if "teaching" or "research" is inputted
                if "geotechnical" in row[14].lower():
                    lab = "Geotechnical"
                
                dropdown.send_keys(lab)
                time.sleep(0.5)
                dropdown.send_keys(Keys.ENTER)
            
            # Delete classifications
            deleted_classifications = str(row[16]).split(", ") if row[16] else []
            
            # Find all classification elements and their corresponding texts
            classifications_list = find_elements_by_xpath(driver,
                                                          "//ul[@class='select2-choices']/li[@class='select2-search-choice']",
                                                          error_flag)
            classifications_text = [element.find_element(By.TAG_NAME, "div").text for element in
                                    classifications_list]
            
            for c in deleted_classifications:
                c = c.strip()
                if c in classifications_text:
                    index = classifications_text.index(c)
                    try:
                        delete = classifications_list[index].find_element(By.TAG_NAME, "a")
                        delete.click()
                    except Exception as e:
                        logging.warning(f"Failed to delete classification. Error: {e}")
                else:
                    logging.warning(f"Classification to delete '{c}' not found.")
            
            # Enter classifications
            classifications = str(row[17]).split(", ") if row[17] else []
            text = find_by_xpath(driver, "//*[@id='s2id_autogen1']")
            
            if text:
                for c in classifications:
                    text.send_keys(c)
                    time.sleep(1)
                    text.send_keys(Keys.ENTER)
            
            while True:
                try:
                    calendar_notes = find_by_xpath(driver,
                                                   "//*[contains(@id, 'schedule_description_equipment_settings_') and contains(@id, '_ifr')]")
                    if calendar_notes:
                        break
                except StaleElementReferenceException:
                    pass
            
            if row[0] == 'B':
                if row[19] and calendar_notes:
                    try:
                        driver.switch_to.frame(calendar_notes)
                        paragraphs = driver.find_elements(By.TAG_NAME, "p")
                        if paragraphs:
                            for paragraph in paragraphs:
                                paragraph.clear()
                                paragraph.send_keys(row[19])
                        driver.switch_to.default_content()
                    except Exception as e:
                        logging.warning(f"Failed to modify calendar notes. Error: {e}")
            
            if row[19] and calendar_notes:
                calendar_notes.send_keys(row[19][0] + row[19])
            
            while True:
                try:
                    customer_instructions = find_by_xpath(driver,
                                                          "//*[contains(@id, 'customer_instructions_equipment_settings') and contains(@id, '_ifr')]")
                    if customer_instructions:
                        break
                except StaleElementReferenceException:
                    pass
            
            if row[0] == 'B':
                if row[22] and customer_instructions:
                    try:
                        driver.switch_to.frame(customer_instructions)
                        paragraphs = driver.find_elements(By.TAG_NAME, "p")
                        if paragraphs:
                            for paragraph in paragraphs:
                                paragraph.clear()
                                paragraph.send_keys(row[22])
                        driver.switch_to.default_content()
                    except Exception as e:
                        logging.warning(f"Failed to modify customer instructions. Error: {e}")
            
            if row[22] and customer_instructions:
                customer_instructions.send_keys(row[22][0] + row[22])
            
            save = find_by_xpath(driver, "//*[@id='basic-information']/div[9]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for basic information section not found.")
        
        def configure_instances():
            # Deletes instances.
            deleted_instances = str(row[24]).split(", ") if row[24] else []
            
            for i in deleted_instances:
                time.sleep(1)
                instance_delete = find_by_xpath(driver,
                                                f"//div[@id='instance_inputs']//div[contains(@id, 'row_equipment_')]//input[@placeholder='Input Instance name' and @value='{i}']/ancestor::div[contains(@id, 'row_equipment_')]")
                if instance_delete:
                    delete_button = find_by_xpath(instance_delete, ".//a[contains(@id, 'delete_button_')]/i")
                    if delete_button:
                        delete_button.click()
                        confirm = wait_until_clickable(driver, 10,
                                                       "//*[starts-with(@id, 'delete_') and contains(@id, '_fields')]/div/a[1]")
                        if confirm:
                            confirm.click()
            
            # Adds instances
            time.sleep(1)
            instances = str(row[25]).split(", ") if row[25] else []
            button = find_by_xpath(driver, "//*[@id='add_instance']")
            
            if button:
                for i in range(len(instances)):
                    if row[0] == 'A':
                        text = wait_until_clickable(driver, 10,
                                                    f"(//*[contains(@id, 'equipment_settings_new_instances_') and contains(@id, '_name')])[{i + 1}]")
                        if text:
                            text.clear()
                            text.send_keys(instances[i])
                            button.click()
                    elif row[0] == 'B':
                        time.sleep(1)
                        button.click()
                        time.sleep(1)
                        instance_text_boxes = find_elements_by_xpath(driver,
                                                                     "//*[contains(@id, 'equipment_settings_new_instances_') and contains(@id, '_name')]",
                                                                     error_flag)
                        if instance_text_boxes:
                            text = instance_text_boxes[len(instance_text_boxes) - 1]
                            time.sleep(1)
                            text.clear()
                            text.send_keys(instances[i])
            
            save = find_by_xpath(driver, "//*[@id='instances']/div[3]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for configure instances section not found.")
        
        def display_custom_form():
            label_xpath = "//*[@id='custom-forms']/div[1]/div[1]/label"
            checkbox_xpath = "//*[@id='include_custom_form_id']"
            if row[27] and row[27] != '':
                if toggle_switch(driver, row[26], label_xpath, checkbox_xpath):
                    dropdown = wait_until_clickable(driver, 5, "//*[@id='custom-forms']/div[1]/div[2]/div/div/i")
                    if dropdown:
                        dropdown.click()
                        text = find_by_xpath(driver, "//*[@id='custom-forms']/div[1]/div[2]/div/div/input")
                        if text:
                            text.send_keys(row[27])
                            time.sleep(0.3)
                            text.send_keys(Keys.ENTER)
            
            label_xpath = "//*[@id='custom-forms']/div[2]/div[1]/label"
            checkbox_xpath = "//*[@id='include_maintenance_custom_form_id']"
            if row[29] and row[29] != '':
                if toggle_switch(driver, row[28], label_xpath, checkbox_xpath):
                    dropdown = wait_until_clickable(driver, 5, "//*[@id='custom-forms']/div[2]/div[2]/div/div/i")
                    if dropdown:
                        dropdown.click()
                        text = find_by_xpath(driver, "//*[@id='custom-forms']/div[2]/div[2]/div/div/input")
                        if text:
                            text.send_keys(row[29])
                            time.sleep(0.3)
                            text.send_keys(Keys.ENTER)
            
            save = find_by_xpath(driver, "//*[@id='custom-forms']/div[3]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for display custom form section not found.")
        
        def notifications():
            if row[30] and row[30] != '':
                for attempt in range(3):
                    try:
                        dropdown = wait_until_clickable(driver, 10, "//*[@id='notifications']/div[1]/div/div/div/i")
                        dropdown.click()
                        break
                    except StaleElementReferenceException:
                        time.sleep(0.5)
                else:
                    logging.warning("Failed to click notifications dropdown.")
                
                option = None
                if row[30] == 'A':
                    option = wait_until_clickable(driver, 10,
                                                  "//div[@class='menu transition visible']//div[text()='Do not send']")
                elif row[30] == 'B':
                    option = wait_until_clickable(driver, 10,
                                                  "//div[@class='menu transition visible']//div[text()='24 hours before']")
                
                if option:
                    option.click()
            
            unsubscribed = row[31].split(", ") if row[31] else []
            table = wait_until_clickable(driver, 10, "//*[@id='notifications']/table[1]")
            
            if table:
                for user in unsubscribed:
                    table_row = wait_until_clickable(table, 10, f".//tr[td[text()='{user}']]")
                    if table_row:
                        unsubscribe = wait_until_clickable(table_row, 10, "./td[4]/a")
                        if unsubscribe:
                            unsubscribe.click()
            
            subscribed = row[32].split(", ") if row[32] else []
            table = wait_until_clickable(driver, 10, "//*[@id='unsubscribed_list']")
            
            if table:
                for user in subscribed:
                    table_row = wait_until_clickable(table, 10, f".//tr[td[1][text()='{user}']]")
                    if table_row:
                        subscribe = wait_until_clickable(table_row, 10, ".//td[4]/a")
                        if subscribe:
                            subscribe.click()
            
            save = find_by_xpath(driver, "//*[@id='notifications']/div[3]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for notifications section not found.")
        
        enter_basic_information()
        logging.info("Basic information entered")
        configure_instances()
        logging.info("Instances entered")
        display_custom_form()
        logging.info("Custom forms entered")
        notifications()
        logging.info("Notifications entered")
    
    # Populates all sections in the Calendar Display tab
    def enter_calendar_display(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[4]")
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Calendar Display tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click calendar display tab.")
        
        def enter_calendar_display_section():
            label_xpath = "//*[@id='calendar_display']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_display_availabilities_text']"
            toggle_switch(driver, row[34], label_xpath, checkbox_xpath)
            
            label_xpath = "//*[@id='calendar_display']/div[4]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_users_can_view_reservation_owners']"
            toggle_switch(driver, row[36], label_xpath, checkbox_xpath)
            
            save = find_by_xpath(driver, "//*[@id='calendar_display']/div[5]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for calendar display section not found.")
        
        def enter_public_visibility():
            if row[37] and row[37] != '':
                for attmpt in range(3):
                    try:
                        dropdown = wait_until_clickable(driver, 10,
                                                        "//*[@id='public_visibility']/div[1]/div/div/div/div/i")
                        if dropdown:
                            dropdown.click()
                            option = wait_until_clickable(driver, 10,
                                                          f"//*[@id='public_visibility']/div[1]/div/div/div/div/div[2]/div[{68 - ord(row[37])}]")
                            if option:
                                option.click()
                                break
                    except StaleElementReferenceException:
                        time.sleep(0.5)
                else:
                    logging.warning("Failed to click public visibility.")
            
            label_xpath = "//*[@id='public_visibility']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_public_can_view_reservation_owners']"
            toggle_switch(driver, row[38], label_xpath, checkbox_xpath)
            
            save = find_by_xpath(driver, "//*[@id='public_visibility']/div[3]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for public visibility section not found.")
        
        if tab:
            enter_calendar_display_section()
            logging.info("Calendar display entered")
            time.sleep(1)
            enter_public_visibility()
            logging.info("Public visibility entered")
    
    # Populates all sections in the Restrictions tab
    def enter_restrictions(driver, row):
        time.sleep(1)
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[5]")
                if tab:
                    time.sleep(1)
                    tab.click()
                    break
                else:
                    logging.warning("Restrictions tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click restrictions tab.")
        
        delete_popup_announcement(driver)
        
        def enter_time_settings():
            time.sleep(1)
            if row[39] and row[39] != '':
                text = wait_until_clickable(driver, 1, "//*[@id='equipment_settings_minimum_time']")
                if text:
                    text.clear()
                    text.send_keys(row[39])
            
            if row[40] and row[40] != '':
                text = wait_until_clickable(driver, 1, "//*[@id='equipment_settings_maximum_time']")
                if text:
                    text.clear()
                    text.send_keys(row[40])
            
            if row[41] and row[41] != '':
                text = wait_until_clickable(driver, 1, "//*[@id='equipment_settings_time_step']")
                if text:
                    text.clear()
                    text.send_keys(row[41])
            
            save = find_by_xpath(driver, "//*[@id='time-settings']/div[3]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for time settings section not found.")
        
        def enter_user_access():
            time.sleep(1)
            label_xpath = "//*[@id='user-access']/div[1]//label"
            checkbox_xpath = "//*[@id='equipment_settings_users_can_create_reservations' and @type='checkbox']"
            if toggle_switch(driver, row[44], label_xpath, checkbox_xpath):
                label_xpath = "//*[@id='user-access']/div[6]//label"
                checkbox_xpath = "//*[@id='equipment_settings_users_can_assign_service_project' and @type='checkbox']"
                if toggle_switch(driver, row[45], label_xpath, checkbox_xpath):
                    label_xpath = "//*[@id='user-access']/div[7]//label"
                    checkbox_xpath = "//*[@id='equipment_settings_require_event_to_be_linked_to_a_project_request' and @type='checkbox']"
                    toggle_switch(driver, row[46], label_xpath, checkbox_xpath)
            
            label_xpath = "//*[@id='user-access']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_track_trained_users']"
            if toggle_switch(driver, row[47], label_xpath, checkbox_xpath):
                if row[48] and row[48] != '':
                    radio = None
                    if row[48] == 'A':
                        radio = find_by_xpath(driver, "//*[@id='permission_select_no']")
                    elif row[48] == 'B':
                        radio = find_by_xpath(driver, "//*[@id='permission_select_all']")
                    elif row[48] == 'C':
                        radio = find_by_xpath(driver, "//*[@id='permission_select_specific']")
                    
                    if radio:
                        radio.click()
                    
                    if row[48] == 'C':
                        checkbox = find_by_xpath(driver, "//input[contains(@id, 'permission_level_')]")
                        if checkbox:
                            time.sleep(1)
                            checkbox.click()
                
                if row[49] and row[49] != '':
                    dropdown = find_by_xpath(driver, "//*[@id='user-access']/div[4]/div/div/div/div/i")
                    if dropdown:
                        dropdown.click()
                        text = wait_until_clickable(driver, 10, "//*[@id='user-access']/div[4]/div/div/div/div/input")
                        if text:
                            text.send_keys(row[49])
                
                time.sleep(0.5)
                label_xpath = "//*[@id='user-access']/div[5]/div/div/div/label"
                checkbox_xpath = "//*[@id='equipment_settings_allow_view_without_availability']"
                toggle_switch(driver, row[50], label_xpath, checkbox_xpath)
            
            if row[51] and row[51] != '':
                dropdown = wait_until_clickable(driver, 10, "//*[@id='user-access']/div[8]/div/div/div/div/i")
                if dropdown:
                    dropdown.click()
                    time.sleep(0.5)
                    option = wait_until_clickable(driver, 10,
                                                  f"//*[@id='user-access']/div[8]/div/div/div/div/div[2]/div[{ord(row[51]) - 64}]")
                    if option:
                        option.click()
            
            save = find_by_xpath(driver, "//*[@id='user-access']/div[9]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for user access section not found.")
        
        def enter_cancellation_policy():
            if row[52] and row[52] != '':
                for attmpt in range(3):
                    try:
                        text = wait_until_clickable(driver, 10, "//*[@id='equipment_settings_new_lockout']")
                        if text:
                            text.clear()
                            text.send_keys(row[52])
                            break
                    except StaleElementReferenceException:
                        time.sleep(0.5)
                else:
                    logging.warning("Failed to enter hours in advance.")
            
            if row[53] and row[53] != '':
                text = find_by_xpath(driver, "//*[@id='equipment_settings_edit_lockout']")
                if text:
                    text.clear()
                    text.send_keys(row[53])
            
            if row[54] and row[54] != '':
                text = find_by_xpath(driver, "//*[@id='equipment_settings_future_lockout']")
                if text:
                    text.clear()
                    text.send_keys(row[54])
            
            label_xpath = "//*[@id='lockout-rules']/div[4]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_allow_cancel_in_lockout']"
            toggle_switch(driver, row[55], label_xpath, checkbox_xpath)
            
            label_xpath = "//*[@id='lockout-rules']/div[5]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_allow_cancel_approved']"
            toggle_switch(driver, row[56], label_xpath, checkbox_xpath)
            
            label_xpath = "//*[@id='lockout-rules']/div[6]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_allow_cancellation_fees']"
            if toggle_switch(driver, row[57], label_xpath, checkbox_xpath):
                if row[58] and row[58] != '':
                    dropdown = find_by_xpath(driver, "//*[@id='lockout-rules']/div[7]/div/div/div/div/i")
                    if dropdown:
                        dropdown.click()
                        option = wait_until_clickable(driver, 10,
                                                      f"//*[@id='lockout-rules']/div[7]/div/div/div/div/div[2]/div[{ord(row[58]) - 64}]")
                        if option:
                            time.sleep(0.5)
                            option.click()
                
                if row[59] and row[59] != '':
                    text = find_by_xpath(driver, "//*[@id='equipment_settings_cancellation_fees']")
                    if text:
                        text.clear()
                        text.send_keys(row[59])
            
            save = find_by_xpath(driver, "//*[@id='lockout-rules']/div[10]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for cancellation and edit policy section not found.")
        
        if tab:
            enter_time_settings()
            logging.info("Time settings entered.")
            enter_user_access()
            logging.info("User access entered.")
            enter_cancellation_policy()
            logging.info("Cancellation policy entered.")
    
    # Populates all sections in the Usage Types & Pricing tab
    def enter_usage_types(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[7]")
                if tab:
                    scroll_into_view(driver, tab)
                    time.sleep(1)
                    tab.click()
                    break
                else:
                    logging.warning("Usage Types & Pricing tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to enter usage types tab.")
        
        delete_popup_announcement(driver)
        
        def enter_usage_types_section():
            deleted = str(row[65]).split(", ") if row[65] else []
            
            # Deletes usage types
            for name in deleted:
                time.sleep(2)
                selected_usage_type = wait_until_clickable(driver, 10,
                                                           f"//input[@value='{name}']/ancestor::div[contains(@class, 'ui segment form')]")
                if selected_usage_type:
                    scroll_into_view(driver, selected_usage_type)
                    delete = wait_until_clickable(selected_usage_type, 10,
                                                  ".//a[contains(@class, 'ui gray button')][contains(text(), 'Delete')]")
                    if delete:
                        delete.click()
            
            if row[66] == 'y' or row[66] == 'Y':
                days_list = ["su", "mo", "tu", "we", "th", "fr", "sa"]
                names = str(row[67]).split(", ") if row[67] else []
                days = str(row[68]).split(", ") if row[68] else []
                from_hour = str(row[69]).split(", ") if row[69] else []
                from_min = str(row[70]).split(", ") if row[70] else []
                to_hour = str(row[71]).split(", ") if row[71] else []
                to_min = str(row[72]).split(", ") if row[72] else []
                permissions = str(row[73]).split(", ") if row[73] else []
                approvals = str(row[74]).split(", ") if row[74] else []
                prices = [str(row[c]).split(", ") if row[c] else [] for c in [75, 79, 83]]
                is_public = [str(row[c]).split(", ") if row[c] else [] for c in [76, 80, 84]]
                start_dates = [str(row[c]).split(", ") if row[c] else [] for c in [77, 81, 85]]
                end_dates = [str(row[c]).split(", ") if row[c] else [] for c in [78, 82, 86]]
                usage_type = None
                table = None
                
                for i in range(len(names)):
                    if row[0] == 'A':
                        create = wait_until_clickable(driver, 10, "//*[@id='usage_types']/div[3]/a")
                        if create:
                            create.click()
                            time.sleep(3)
                            usage_types = wait_until_clickable(driver, 10, "//div[@id='usage_types']")
                            if usage_types:
                                usage_types_list = find_elements_by_xpath(usage_types,
                                                                          ".//div[contains(@class, 'ui segment form') and starts-with(@id, 'orderable_item_')]",
                                                                          error_flag)
                                if usage_types_list:
                                    usage_type = usage_types_list[len(usage_types_list) - 1]
                                    tables = find_elements_by_xpath(driver,
                                                                    "//table[@class='ui compact table']/tbody[@class='prices_list']",
                                                                    error_flag)
                                    if tables:
                                        table = tables[len(tables) - 1]
                    elif row[0] == 'B':
                        time.sleep(5)
                        found = False
                        usage_types = find_by_xpath(driver, "//div[@id='usage_types']")
                        if usage_types:
                            usage_types_list = find_elements_by_xpath(usage_types,
                                                                      ".//div[contains(@class, 'ui segment form') and starts-with(@id, 'orderable_item_')]",
                                                                      error_flag)
                            if usage_types_list:
                                tables = find_elements_by_xpath(driver,
                                                                "//table[@class='ui compact table']/tbody[@class='prices_list']",
                                                                error_flag)
                                for j in range(len(usage_types_list)):
                                    time.sleep(2)
                                    try:
                                        text = find_by_xpath(usage_types_list[j],
                                                             ".//input[@id='orderable_item_supplier_catalog_number']").get_attribute(
                                            "value")
                                    except Exception as e:
                                        logging.error(f"Failed to get 'value' attribute of usage type name. Error: {e}")
                                        text = None
                                    if text and text.lower() == names[i].lower():
                                        usage_type = usage_types_list[j]
                                        if tables:
                                            table = tables[j]
                                        found = True
                                        break
                        
                        if not found:
                            create = wait_until_clickable(driver, 10, "//*[@id='usage_types']/div[3]/a")
                            if create:
                                create.click()
                                time.sleep(3)
                                usage_types = wait_until_clickable(driver, 10, "//div[@id='usage_types']")
                                if usage_types:
                                    usage_types_list = find_elements_by_xpath(usage_types,
                                                                              ".//div[contains(@class, 'ui segment form') and starts-with(@id, 'orderable_item_')]",
                                                                              error_flag)
                                    if usage_types_list:
                                        usage_type = usage_types_list[len(usage_types_list) - 1]
                                        tables = find_elements_by_xpath(driver,
                                                                        "//table[@class='ui compact table']/tbody[@class='prices_list']",
                                                                        error_flag)
                                        if tables:
                                            table = tables[len(tables) - 1]
                    
                    if usage_type:
                        text = find_by_xpath(usage_type, ".//input[@id='orderable_item_supplier_catalog_number']")
                        if text:
                            scroll_into_view(driver, text)
                            text.clear()
                            text.send_keys(names[i])
                        button = wait_until_clickable(usage_type, 10,
                                                      ".//div[@class='row']//a[contains(@href, 'availabilities/new')]")
                        if button:
                            button.click()
                            checkboxes = wait_until_clickable(driver, 10, "//div[@class='fields inline fluid']")
                            if checkboxes:
                                checkboxes_list = find_elements_by_xpath(checkboxes,
                                                                         ".//div[@class='field']//input[@type='checkbox']",
                                                                         error_flag)
                                if checkboxes_list:
                                    # Mark days
                                    for j in range(len(checkboxes_list)):
                                        try:
                                            is_checked = checkboxes_list[j].get_attribute('checked')
                                        except Exception as e:
                                            logging.warning(
                                                f"Failed to get 'checked' attribute of usage schedule checkbox. Error: {e}")
                                            is_checked = None
                                        if is_checked:
                                            checkboxes_list[j].click()
                                        if days_list[j] in days[i].lower():
                                            checkboxes_list[j].click()
                            
                            # Preset "to" times to max amounts, allowing "from" times to be set at any hour
                            time.sleep(0.1)
                            to_hour_dropdown = find_by_xpath(driver, "//select[@id='accessability_event_to_hour']")
                            if to_hour_dropdown:
                                try:
                                    select = Select(to_hour_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text("12 AM")
                                except Exception as e:
                                    logging.warning(f"Failed to preset 'to' hour. Error: {e}")
                            
                            time.sleep(0.1)
                            to_min_dropdown = find_by_xpath(driver, "//select[@id='accessability_event_to_minute']")
                            if to_min_dropdown:
                                try:
                                    select = Select(to_min_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text("30")
                                except Exception as e:
                                    logging.warning(f"Failed to preset 'to' minute. Error: {e}")
                            
                            # Select schedule times
                            time.sleep(0.1)
                            from_hour_dropdown = find_by_xpath(driver, "//select[@id='accessability_event_from_hour']")
                            if from_hour_dropdown:
                                try:
                                    select = Select(from_hour_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text(from_hour[i])
                                except Exception as e:
                                    logging.warning(f"Failed to select 'from' hour. Error: {e}")
                            
                            time.sleep(0.1)
                            from_min_dropdown = find_by_xpath(driver, "//select[@id='accessability_event_from_minute']")
                            if from_min_dropdown:
                                try:
                                    select = Select(from_min_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text(from_min[i])
                                except Exception as e:
                                    logging.warning(f"Failed to select 'from' minute. Error: {e}")
                            
                            if to_hour_dropdown:
                                time.sleep(0.1)
                                try:
                                    select = Select(to_hour_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text(to_hour[i])
                                except Exception as e:
                                    logging.warning(f"Failed to select 'to' hour. Error: {e}")
                            
                            if to_min_dropdown:
                                time.sleep(0.1)
                                try:
                                    select = Select(to_min_dropdown)
                                    time.sleep(0.1)
                                    select.select_by_visible_text(to_min[i])
                                except Exception as e:
                                    logging.warning(f"Failed to select 'to' minute. Error: {e}")
                            
                            # Select restrictions
                            if row[51] == 'B':
                                time.sleep(0.1)
                                label_xpath = "//*[@id='new_accessability_event']/div[6]/div/label"
                                checkbox_xpath = "//*[@id='accessability_event_needs_confirmation']"
                                toggle_switch(driver, approvals[i], label_xpath, checkbox_xpath)
                            
                            # Select permissions
                            if row[47] == 'y' or row[47] == 'Y':
                                time.sleep(0.1)
                                if permissions[i] == 'A':
                                    radio = find_by_xpath(driver, "//*[@id='accessability_event_permission_type_all']")
                                    if radio:
                                        radio.click()
                                elif permissions[i] == 'B':
                                    radio = find_by_xpath(driver,
                                                          "//*[@id='accessability_event_permission_type_selected']")
                                    if radio:
                                        radio.click()
                                        checkbox = find_by_xpath(driver, "//*[contains(@id, 'permission_level_')]")
                                        if checkbox:
                                            checkbox.click()
                            
                            save = search_until_success(driver,
                                                        "//a[contains(@class, 'ui primary button submit_accessability_event_form')]",
                                                        error_flag, True, "Cannot find save schedule button")
                            if save:
                                save.click()
                            else:
                                try:
                                    actions = ActionChains(driver)
                                    actions.move_by_offset(1120, 710).click().perform()
                                except Exception as e:
                                    logging.warning(f"Failed to perform action chain click. Error: {e}")
                            time.sleep(3)
                        
                        time.sleep(2)
                        rows = find_elements_by_xpath(table, ".//tr", error_flag)
                        
                        # JavaScript to select price elements
                        price_script = """
                        return arguments[0].querySelector("input[id^='price_price']");
                        """
                        start_script = """
                        return arguments[0].querySelector("input[id^='orderable_item_prices_attributes_'][id$='_start_date']");
                        """
                        end_script = """
                        return arguments[0].querySelector("input[id^='orderable_item_prices_attributes_'][id$='_end_date']");
                        """
                        
                        if rows:
                            # Enter price rows
                            for j in range(len(rows)):
                                # References the price rows with j index
                                if j < len(prices) and i < len(prices[j]) and prices[j][i] != "":
                                    try:
                                        price = driver.execute_script(price_script, rows[j])
                                        price.clear()
                                        price.send_keys(prices[j][i])
                                    except Exception as e:
                                        logging.warning(f"Failed to execute price script. Error: {e}")
                                if j < len(start_dates) and i < len(start_dates[j]) and start_dates[j][i].lower() != "always":
                                    time.sleep(0.5)
                                    try:
                                        start_input = driver.execute_script(start_script, rows[j])
                                        start_input.clear()
                                        start_input.send_keys(start_dates[j][i])
                                        start_input.click()
                                    except Exception as e:
                                        logging.warning(f"Failed to execute start date script. Error: {e}")
                                if j < len(end_dates) and i < len(end_dates[j]) and end_dates[j][i].lower() != "never":
                                    time.sleep(0.5)
                                    try:
                                        end_input = driver.execute_script(end_script, rows[j])
                                        end_input.clear()
                                        end_input.send_keys(end_dates[j][i])
                                        end_input.click()
                                    except Exception as e:
                                        logging.warning(f"Failed to execute end date script. Error: {e}")
                                
                                time.sleep(0.5)
                                try:
                                    actions = ActionChains(driver)
                                    actions.move_by_offset(0, 0).click().perform()
                                except Exception as e:
                                    logging.warning(f"Failed to perform action chain click. Error: {e}")
                                try:
                                    label_script = (
                                        "return arguments[0]"
                                        f".querySelector("
                                        f"'#price_accordion > div > table > tbody > tr:nth-child({j + 1}) "
                                        "> td:nth-child(5) > div > label');"
                                    )
                                    checkbox_script = (
                                        "return arguments[0]"
                                        ".querySelector(\"input[id^='orderable_item_prices_attributes_'][id$='_public_permission']\");"
                                    )
                                    
                                    toggle_switch_js(driver, is_public[j][i], rows[j], label_script, checkbox_script)
                                except Exception as e:
                                    logging.warning(f"Failed to execute label or checkbox script. Error: {e}")
                        
                        cbf_table = wait_until_clickable(usage_type, 10,
                                                         ".//table[.//th[contains(text(), 'Custom Fields')]]")
                        asphalt_billing_fields = ["|PG101103|||", "ISU|1325|C Williams Fee for Service"]
                        geoteaching_billing_fields = ["|PG102457|||", "ISU|1522|Geo Teaching Labs"]
                        geoconstruction_billing_fields = ["|PG102459| | |", "ISU|1522|Geoconstruction Lab"]
                        structures_billing_fields = ["|PG104658|||", "ISU|9611| Structural Lab Fac"]
                        environmental_billing_fields = ["|PG101184|||", "ISU|1519|Cce/Environmental Lab"]
                        sensors_billing_fields = ["|PG104658|||DD15721", "ISU|9611|Structural Lab Fac"]
                        surveying_billing_fields = ["|PG111481|||", "ISU|1524|CCEE Surveying"]
                        
                        # Enter custom billing fields according to lab
                        for j in range(1, 4):
                            if cbf_table:
                                custom_field = wait_until_clickable(cbf_table, 10,
                                                                    f".//input[@name='orderable_item[custom_field_{j}]']")
                                if custom_field:
                                    if j == 1:
                                        custom_field.send_keys("SC10088|RC10037|6600")
                                    else:
                                        if "asphalt" in row[14].lower():
                                            custom_field.send_keys(asphalt_billing_fields[j - 2])
                                        elif "teaching" in row[14].lower():
                                            custom_field.send_keys(geoteaching_billing_fields[j - 2])
                                        elif "research" in row[14].lower():
                                            custom_field.send_keys(geoconstruction_billing_fields[j - 2])
                                        elif "structur" in row[14].lower():
                                            custom_field.send_keys(structures_billing_fields[j - 2])
                                        elif "environment" in row[14].lower():
                                            custom_field.send_keys(environmental_billing_fields[j - 2])
                                        elif "sensor" in row[14].lower():
                                            custom_field.send_keys(sensors_billing_fields[j - 2])
                                        elif "survey" in row[14].lower():
                                            custom_field.send_keys(surveying_billing_fields[j - 2])
                        
                        save = search_until_success(usage_type,
                                                    ".//a[contains(@class, 'ui button blue false_form_submit') and contains(text(), 'Save usage type')]")
                        if save:
                            scroll_into_view(driver, save)
                            save.click()
                        else:
                            logging.warning("Save button for usage type not found.")
                    else:
                        logging.warning("Usage type not created or found")
        
        if tab:
            enter_usage_types_section()
    
    # Populates all sections in the Availability Settings tab
    def enter_availability_settings(driver, row):
        time.sleep(1)
        try:
            driver.execute_script("window.scrollTo(0, 0);")
        except Exception as e:
            logging.warning(f"Failed to execute scroll. Error: {e}")
        
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[6]")
                time.sleep(1)
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Availability Settings tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click availability settings tab.")
        
        def enter_default_usage_type():
            for i in range(2):
                time.sleep(1)
                option_text = row[i + 87]
                if option_text:
                    dropdown = wait_until_clickable(driver, 10,
                                                    f"//*[@id='availabilities']/div[1]/div[{i + 1}]/div/div/i")
                    if dropdown:
                        dropdown.click()
                        menu = f"//*[@id='availabilities']/div[1]/div[{i + 1}]/div/div/div[@class='menu transition visible']"
                        wait_until_visible(driver, 10, menu)
                        option = wait_until_clickable(driver, 10,
                                                      f"{menu}/div[@class='item' and contains(text(), '{option_text}')]")
                        if option:
                            option.click()
            
            label_xpath = "//*[@id='availabilities']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_allow_spanning_availabilities']"
            toggle_switch(driver, row[89], label_xpath, checkbox_xpath)
            
            event_availability_instructions = wait_until_clickable(driver, 10,
                                                                   "//*[contains(@id, 'instructions_for_event_availability_equipment_settings_') and contains(@id, '_ifr')]")
            if row[0] == 'B':
                if row[90] and event_availability_instructions:
                    try:
                        driver.switch_to.frame(event_availability_instructions)
                        paragraphs = driver.find_elements(By.TAG_NAME, "p")
                        for paragraph in paragraphs:
                            paragraph.clear()
                            paragraph.send_keys(row[90])
                        driver.switch_to.default_content()
                    except Exception as error:
                        logging.warning(f"Failed to modify availability instructions. Error: {error}")
            
            if row[90] and event_availability_instructions:
                event_availability_instructions.send_keys(row[90][0] + row[90])
            
            label_xpath = "//*[@id='availabilities']/div[4]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_use_custom_availabilities']"
            toggle_switch(driver, row[91], label_xpath, checkbox_xpath)
            
            save = find_by_xpath(driver, "//*[@id='availabilities']/div[5]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for availability settings section not found.")
        
        if tab:
            enter_default_usage_type()
            logging.info("Default usage types entered.")
    
    # Populates all sections in the Permissions tab
    def enter_permissions(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[8]")
                time.sleep(1)
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Permissions tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click permissions tab.")
        
        def add_users_and_groups():
            deleted_users = str(row[92]).split(", ") if row[92] else []
            
            # Delete users and groups
            for user in deleted_users:
                tr = find_by_xpath(driver, f"//tr[td[@data-tooltip='{user}']]")
                if tr:
                    delete = find_by_xpath(tr, ".//td[6]/a")
                    if delete:
                        delete.click()
            
            users = str(row[93]).split(", ") if row[93] else []
            dropdown = wait_until_clickable(driver, 10, "//*[@id='s2id_trained_user_id']/a/span[2]/b")
            text = find_by_xpath(driver, "//*[@id='s2id_autogen1_search']")
            
            # Enter users and groups
            if dropdown and text:
                for user in users:
                    dropdown.click()
                    text.send_keys(user)
                    match = wait_until_clickable(driver, 30, f"//span[@class='select2-match' and text()='{user}']")
                    if match:
                        option = find_by_xpath(match, "./ancestor::li")
                        if option:
                            option.click()
                            save = wait_until_clickable(driver, 10,
                                                        "//*[contains(@id, 'edit_equipment_settings_')]/div/div[2]/div/div[3]/div")
                            if save:
                                save.click()
                        else:
                            dropdown.click()
                    else:
                        logging.warning(f"User {user} not found.")
                        dropdown.click()
        
        if tab:
            add_users_and_groups()
            logging.info("Permissioned users entered.")
    
    # Populates all sections in the Recurring Events tab
    def enter_recurring_events(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[9]")
                time.sleep(1)
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Recurring Events tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click recurring events tab.")
        
        def add_recurrent_users():
            deleted_users = str(row[94]).split(", ") if row[94] else []
            
            # Delete users
            for user in deleted_users:
                tr = find_by_xpath(driver, f"//tr[td[text()='{user}']]")
                if tr:
                    delete = find_by_xpath(tr, ".//td[4]/a/i")
                    if delete:
                        delete.click()
            
            users = str(row[95]).split(", ") if row[95] else []
            dropdown = wait_until_clickable(driver, 10, "//*[@id='s2id_recurrent_user_id']/a/span[2]/b")
            text = find_by_xpath(driver, "//*[@id='s2id_autogen1_search']")
            
            # Enter users
            if dropdown and text:
                for user in users:
                    dropdown.click()
                    text.send_keys(user)
                    match = wait_until_clickable(driver, 30, f"//span[@class='select2-match' and text()='{user}']")
                    if match:
                        option = find_by_xpath(match, "./ancestor::li")
                        if option:
                            option.click()
                            save = wait_until_clickable(driver, 10, "//*[@id='add_recurrent_user']")
                            if save:
                                save.click()
                        else:
                            dropdown.click()
                    else:
                        logging.warning(f"User {user} not found.")
                        dropdown.click()
        
        if tab:
            add_recurrent_users()
            logging.info("Recurrent users entered.")
    
    # Populates all sections in the Add-on Charges tab
    def enter_addon_charges(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[11]")
                time.sleep(1)
                if tab:
                    scroll_into_view(driver, tab)
                    time.sleep(3)
                    tab.click()
                    break
                else:
                    logging.warning("Add-on Charges tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click add-on charges tab.")
        
        def enter_addon_charges_section():
            addon_charge_instructions = wait_until_clickable(driver, 10,
                                                             "//*[contains(@id, 'instructions_for_event_add_on_charges_equipment_settings_') and contains(@id, '_ifr')]")
            if row[0] == 'B':
                if row[100] and addon_charge_instructions:
                    try:
                        driver.switch_to.frame(addon_charge_instructions)
                        paragraphs = driver.find_elements(By.TAG_NAME, "p")
                        for paragraph in paragraphs:
                            paragraph.clear()
                            paragraph.send_keys(row[100])
                        driver.switch_to.default_content()
                    except Exception as e:
                        logging.warning(f"Failed to modify add-on charge instructions. Error: {e}")
            if row[100] and addon_charge_instructions:
                addon_charge_instructions.send_keys(row[100][0] + row[100])
            
            label = find_by_xpath(driver, "//*[@id='add_on_charges']/div[2]/div/div/div/label")
            if label: scroll_into_view(driver, label)
            selected = False
            
            button = wait_until_clickable(driver, 1,
                                          "//div[contains(@class, 'clear-all') and contains(text(), 'Clear All')]")
            if button:
                selected = True
                if row[101] == 'n' and label:
                    label.click()
                    selected = False
            else:
                if row[101] == 'y' and label:
                    label.click()
                    selected = True
            
            if selected:
                deleted_addons = str(row[102]).split(", ") if row[102] else []
                
                # Delete add-ons
                for addon in deleted_addons:
                    time.sleep(1)
                    delete = find_by_xpath(driver, f"//a[contains(text(), '{addon}')]/i[@class='delete icon']")
                    if delete:
                        delete.click()
                
                addons = str(row[103]).split(", ") if row[103] else []
                
                # Enter add-ons
                dropdown = wait_until_clickable(driver, 10, "//*[@id='add_on_charges']/div[3]/div/div/div[1]/div/i")
                if dropdown:
                    dropdown.click()
                    for addon in addons:
                        option = wait_until_clickable(driver, 10,
                                                      f"//div[@class='menu transition visible']//div[text()='{addon}']")
                        if option:
                            option.click()
                    dropdown.click()
            
            label_xpath = "//*[@id='add_on_charges']/div[4]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_users_can_add_charges']"
            toggle_switch(driver, row[104], label_xpath, checkbox_xpath)
            
            save = find_by_xpath(driver, "//*[@id='add_on_charges']/div[5]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for add-on charges section not found.")
        
        def enter_default_addon_charges():
            deleted_charges = str(row[105]).split(", ") if row[105] else []
            
            # Delete charges
            for charge in deleted_charges:
                tr = find_by_xpath(driver, f"//tr[td[contains(., '{charge.strip()}')]]")
                if tr:
                    time.sleep(2)
                    delete = wait_until_clickable(tr, 10, ".//a[@class='negative-link']")
                    if delete:
                        time.sleep(1)
                        delete.click()
                        try:
                            WebDriverWait(driver, 10).until(EC.alert_is_present())
                            alert = driver.switch_to.alert
                            alert.accept()
                        except Exception as e:
                            logging.warning(f"Failed to accept charge remove alert. Error: {e}")
                        time.sleep(3)
            
            charges = str(row[106]).split(", ") if row[106] else []
            quantities = str(row[107]).split(", ") if row[107] else []
            is_public = str(row[108]).split(", ") if row[108] else []
            default_addons = str(row[109]).split(", ") if row[109] else []
            
            for i in range(len(charges)):
                for attmpt in range(3):
                    try:
                        time.sleep(2)
                        create = wait_until_clickable(driver, 10, "//a[@class='ui primary right floated button']")
                        if create:
                            scroll_into_view(driver, create)
                            create.click()
                            time.sleep(2)
                            break
                        else:
                            logging.warning("Add charge button not found.")
                    except StaleElementReferenceException:
                        time.sleep(0.5)
                else:
                    logging.warning("Failed to click add charge button.")
                    continue
                
                charge_rows = find_elements_by_xpath(driver, "//*[@id='default_charges']/tbody/tr", error_flag)
                
                if charge_rows:
                    charge_row = charge_rows[len(charge_rows) - 1]
                    dropdown = find_by_xpath(charge_row,
                                             ".//td[1]//div[contains(@class,'dropdown')]/input")
                    if dropdown:
                        scroll_into_view(driver, dropdown)
                        try:
                            driver.execute_script("arguments[0].click();", dropdown)
                            dropdown.send_keys(charges[i], Keys.ENTER)
                        except Exception as e:
                            logging.warning(f"Failed select add-on charge. Error: {e}")
                    else:
                        logging.warning(f"Charge dropdown not found.")
                    
                    qty_input = find_by_xpath(charge_row, ".//input[contains(@id,'_quantity')]")
                    if qty_input:
                        qty_input.clear()
                        qty_input.send_keys(quantities[i])
                    
                    label_xpath = ".//td[4]//div[contains(@class,'ui toggle checkbox')]//label"
                    checkbox_xpath = ".//td[4]//input[@type='checkbox']"
                    if find_by_xpath(charge_row, label_xpath):
                        toggle_switch(charge_row, is_public[i], label_xpath, checkbox_xpath)
                    
                    label_xpath = ".//td[5]//div[contains(@class,'ui toggle checkbox')]//label"
                    checkbox_xpath = ".//td[5]//input[@type='checkbox']"
                    if find_by_xpath(charge_row, label_xpath):
                        toggle_switch(charge_row, default_addons[i], label_xpath, checkbox_xpath)
            
            if charges or deleted_charges:
                empty = find_by_xpath(driver, "//tbody/tr[@class='empty']/td")
                if not empty:
                    save = find_by_xpath(driver, "//*[@id='default_charges']/tfoot/tr/th[3]/a[1]")
                    save.click()
        
        if tab:
            enter_addon_charges_section()
            logging.info("Add-on charges entered.")
            enter_default_addon_charges()
            logging.info("Default add-on charges entered.")
    
    # Populates all sections in the Billing tab
    def enter_billing(driver, row):
        try:
            driver.execute_script("window.scrollTo(0, 0);")
        except Exception as e:
            logging.warning(f"Failed to execute scroll. Error: {e}")
        
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[12]")
                time.sleep(1)
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Billing tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click billing tab.")
        
        def enter_billing_section():
            label_xpath = "//*[@id='billing']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_never_charge']"
            toggle_switch(driver, row[111], label_xpath, checkbox_xpath)
            
            for i in range(1, 7):
                # Skip i = 2 because no dropdown with index 2 exists
                if i == 2: continue
                row_index = i + 109
                
                # Iteratively select all selected dropdown options in billing section
                if row[row_index]:
                    dropdown = wait_until_clickable(driver, 10, f"//*[@id='billing']/div[{i}]/div/div/div/div/i")
                    if dropdown:
                        dropdown.click()
                        option = wait_until_clickable(driver, 10,
                                                      f"//*[@id='billing']/div[{i}]/div/div/div/div/div[2]/div[{ord(row[row_index].lower()) - 96}]")
                        if option:
                            option.click()
            
            save = find_by_xpath(driver, "//*[@id='billing']/div[7]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for billing section not found.")
        
        if tab:
            enter_billing_section()
    
    # Populates all sections in the Usage Tracking tab
    def enter_usage_tracking(driver, row):
        tab = None
        for attempt in range(3):
            try:
                tab = wait_until_clickable(driver, 10, "//*[@id='left_sticky_wrapper']/div/div[13]")
                time.sleep(1)
                if tab:
                    tab.click()
                    break
                else:
                    logging.warning("Usage Tracking tab not found.")
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.warning("Failed to click usage tracking tab.")
        
        def enter_usage_tracker():
            label_xpath = "//*[@id='usage-tracker']/div[1]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_allow_merge_logged_time']"
            toggle_switch(driver, row[116], label_xpath, checkbox_xpath)
            label_xpath = "//*[@id='usage-tracker']/div[2]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_ilab_authentication']"
            toggle_switch(driver, row[117], label_xpath, checkbox_xpath)
            label_xpath = "//*[@id='usage-tracker']/div[3]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_user_managed_authentication']"
            toggle_switch(driver, row[118], label_xpath, checkbox_xpath)
            label_xpath = "//*[@id='usage-tracker']/div[4]/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_actual_time_tracking_methods']"
            if toggle_switch(driver, row[119], label_xpath, checkbox_xpath):
                label_xpath = "//*[@id='usage-tracker']/div[5]/div/div/div/label"
                checkbox_xpath = "//*[@id='equipment_settings_send_reminder_to_update_usage']"
                if toggle_switch(driver, row[120], label_xpath, checkbox_xpath):
                    text = wait_until_clickable(driver, 10,
                                                "//*[@id='equipment_settings_reminder_to_update_usage_number']")
                    if text:
                        text.clear()
                        text.send_keys(row[121])
                    dropdown = wait_until_clickable(driver, 10, "//*[@id='usage-tracker']/div[7]/div/div/div/div/i")
                    if dropdown:
                        dropdown.click()
                        option = wait_until_clickable(driver, 10,
                                                      f"//*[@id='usage-tracker']/div[7]/div/div/div/div/div[2]/div[{ord(row[122].lower()) - 96}]")
                        if option:
                            option.click()
            
            save = find_by_xpath(driver, "//*[@id='usage-tracker']/div[8]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for usage tracker section not found.")
        
        def enter_kiosk():
            time.sleep(1)
            label_xpath = "//*[@id='kiosk']/div[1]/div/div/div/label"
            checkbox_xpath = "//*[@id='equipment_settings_kiosk_enable']"
            if toggle_switch(driver, row[123], label_xpath, checkbox_xpath):
                label_xpath = "//*[@id='kiosk']/div[2]/div/div/div/label"
                checkbox_xpath = "//*[@id='equipment_settings_allow_walk_ups']"
                toggle_switch(driver, row[124], label_xpath, checkbox_xpath)
                text = find_by_xpath(driver, "//*[@id='equipment_settings_walk_out_notification_time']")
                if text:
                    text.clear()
                    text.send_keys(row[125])
                label_xpath = "//*[@id='kiosk']/div[4]/div/div/div/label"
                checkbox_xpath = "//*[@id='equipment_settings_terminate_walk_outs']"
                toggle_switch(driver, row[126], label_xpath, checkbox_xpath)
                text = find_by_xpath(driver, "//*[@id='equipment_settings_abandoned_time']")
                if text:
                    text.clear()
                    text.send_keys(row[127])
                text = find_by_xpath(driver, "//*[@id='equipment_settings_in_advance_period']")
                if text:
                    text.clear()
                    text.send_keys(row[128])
                text = find_by_xpath(driver, "//*[@id='equipment_settings_walk_out_period']")
                if text:
                    text.clear()
                    text.send_keys(row[129])
            
            save = find_by_xpath(driver, "//*[@id='kiosk']/div[8]/input[1]")
            if save:
                save.click()
            else:
                logging.warning("Save button for kiosk section not found.")
        
        if tab:
            enter_usage_tracker()
            logging.info("Usage tracker entered.")
            enter_kiosk()
            logging.info("Kiosk entered.")
    
    # Clicks the link that returns to the core
    def return_to_core(driver):
        try:
            actions = ActionChains(driver)
            actions.move_by_offset(0, 0).click().perform()
        except Exception as e:
            logging.warning(f"Failed to perform action chain click. Error: {e}")
        
        for attempt in range(3):
            try:
                link = wait_until_clickable(driver, 10, "//*[@id='main_page_content']/div/div/div[2]/div[1]/a[2]")
                link.click()
                break
            except StaleElementReferenceException:
                time.sleep(0.5)
        else:
            logging.error("Return to core link not found")
    
    # noinspection PyUnreachableCode
    def main():
        nonlocal error_flag
        driver = None
        start_time = time.time()
        try:
            data = get_excel_range(excel_file_path, 'Single Resource Items', error_flag)
            logging.info("Excel range retrieved.")
            rows = []
            
            # Populate the list with the column values of each row
            for row in data:
                column_values = get_column_values(row, error_flag)
                if column_values:
                    rows.append(column_values)
            
            logging.info("Column values retrieved for all rows.")
            
            # Instantiate a web driver object and navigates to the URL of the time entry page in iLab
            driver = webdriver.Chrome()
            driver.maximize_window()  # Maximizes the browser window.
            navigate_to_url(driver, "https://iastate.ilab.agilent.com/service_center/5171?tab=equipment", error_flag)
            
            sign_in(driver, error_flag)
            logging.info("Sign-in successful.")
            
            # Repeat resource creation/update process for each row of the Excel worksheet
            for row in rows:
                create_or_edit(driver, row)
                logging.info("Create or edit successfully specified.")
                
                if row[0] == 'C':
                    continue
                
                enter_general_settings(driver, row)
                logging.info("General settings entered.")
                enter_calendar_display(driver, row)
                logging.info("Calendar display entered.")
                enter_restrictions(driver, row)
                logging.info("Restrictions entered.")
                enter_usage_types(driver, row)
                logging.info("Usage types entered.")
                enter_availability_settings(driver, row)
                logging.info("Availability settings entered.")
                enter_permissions(driver, row)
                logging.info("Permissions entered.")
                enter_recurring_events(driver, row)
                logging.info("Recurring events entered.")
                enter_addon_charges(driver, row)
                logging.info("Add-on charges entered.")
                enter_billing(driver, row)
                logging.info("Billing entered.")
                enter_usage_tracking(driver, row)
                logging.info("Usage tracking entered.")
                return_to_core(driver)
                logging.info("Returned to core successfully.")
        except Exception as e:
            if not error_flag['error']:
                logging.error(f"An error occurred: {e}.")
                messagebox.showerror("Error", "An error occurred.")
                error_flag['error'] = True
        finally:
            # Display completion message, closes browser window, and ends WebDriver Session
            if driver:
                driver.quit()
            if not error_flag['error']:
                logging.info("All resources have been processed successfully.")
                messagebox.showinfo("Automation Complete", "All resources have been processed successfully.")
            end_time = time.time()
            elapsed_time = end_time - start_time
            minutes = int(elapsed_time // 60)
            seconds = elapsed_time % 60
            logging.info(f"Duration: {minutes} min {seconds:.2f} sec")
        
        return not error_flag['error']
    
    success = main()
    return success
