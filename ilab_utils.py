import logging
import os
import sys
import time
from tkinter import messagebox
import openpyxl
from selenium.common import NoSuchElementException, TimeoutException, ElementClickInterceptedException, StaleElementReferenceException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# Utility Function Library for iLab Automations


# Determine the application's running directory.
def get_app_directory():
    if getattr(sys, 'frozen', False):
        # Running as a packaged app
        home_dir = os.path.expanduser('~')
        logs_dir = os.path.join(home_dir, 'iLab_automation_logs')
    else:
        # Running from source
        app_path = os.path.abspath(__file__)
        current_dir = os.path.dirname(app_path)
        logs_dir = os.path.join(current_dir, 'logs')
    
    os.makedirs(logs_dir, exist_ok=True)
    return logs_dir

# Set up logging configuration
def configure_logging(file_name):
    app_dir = get_app_directory()
    log_file = os.path.join(app_dir, file_name)
    
    try:
        # Clear existing logging handlers to prevent duplication
        for handler in logging.root.handlers[:]:
            logging.root.removeHandler(handler)
        
        # Configure logging to file
        logging.basicConfig(
            filename=log_file,
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            filemode='w'
        )
        logger = logging.getLogger()
        logger.info("Logging initialized successfully.")
    except Exception as error:
        messagebox.showerror("Logging Error", f"Failed to initialize logging: {error}")
        sys.exit(1)
    
# Retrieves the range of Excel data from a filepath
def get_excel_range(file_path, worksheet_name, error_flag):
    try:
        workbook = openpyxl.load_workbook(file_path)
        logging.info(f"Workbook loaded successfully from {file_path}.")
        
        if worksheet_name not in workbook.sheetnames:
            raise ValueError(f"Worksheet {worksheet_name} not found in {file_path}")
        
        worksheet = workbook[worksheet_name]
        return worksheet.iter_rows(min_row=5, max_row=worksheet.max_row, min_col=1, max_col=149)
    except FileNotFoundError:
        logging.error(f"Workbook file not found at {file_path}.")
        messagebox.showerror("Error", "Workbook file is missing.")
        error_flag['error'] = True
        raise FileNotFoundError("Workbook file is missing.")
    except ValueError as e:
        logging.error(e)
        messagebox.showerror("Error", "Required worksheet not found.")
        error_flag['error'] = True
        raise ValueError("Required worksheet not found.")

# Retrieves column values of a given row
def get_column_values(row, error_flag):
    try:
        if row[0].value:
            return [cell.value for cell in row]
        else:
            return None
    except Exception as e:
        logging.error(f"Error processing row: {row}. Error: {e}")
        messagebox.showerror("Error", "Unexpected error processing worksheet row.")
        error_flag['error'] = True
        raise Exception("Unexpected error processing worksheet row.")

# Navigates to the given url
def navigate_to_url(driver, url, error_flag):
    try:
        driver.get(url)
        logging.info(f"Navigated to {url} successfully.")
    except Exception as e:
        logging.error(f"Failed to access {url}. Error: {e}")
        messagebox.showerror("Error", "Failed to access page.")
        error_flag['error'] = True
        raise Exception("Failed to access page.")

# Finds an elements by its XPATH
def find_by_xpath(source, xpath, error_flag=None, critical=False, message=""):
    try:
        element = source.find_element(By.XPATH, xpath)
        return element
    except NoSuchElementException:
        logging.warning(f"Element not found for XPath: {xpath}")
        if critical:
            logging.error(f"{message}.")
            messagebox.showerror("Error", f"{message}.")
            error_flag['error'] = True
            raise Exception(message)
        return None
    except Exception as e:
        logging.error(f"Unexpected error finding element by XPath: {xpath}. Error: {e}")
        messagebox.showerror("Error", "Unexpected error finding element.")
        error_flag['error'] = True
        raise Exception("Unexpected error finding element.")
    
# Finds an elements by its CSS.
def find_by_css(source, css, error_flag=None, critical=False, message=""):
    try:
        element = source.find_element(By.CSS_SELECTOR, css)
        return element
    except NoSuchElementException:
        logging.warning(f"Element not found for XPath: {css}")
        if critical:
            logging.error(f"{message}.")
            messagebox.showerror("Error", f"{message}.")
            error_flag['error'] = True
            raise Exception(message)
        return None
    except Exception as e:
        logging.error(f"Unexpected error finding element by XPath: {css}. Error: {e}")
        messagebox.showerror("Error", "Unexpected error finding element.")
        error_flag['error'] = True
        raise Exception("Unexpected error finding element.")

# Finds elements by their XPATH
def find_elements_by_xpath(source, xpath, error_flag):
    try:
        elements = source.find_elements(By.XPATH, xpath)
        return elements
    except Exception as e:
        logging.error(f"Unexpected error finding elements by XPath: {xpath}. Error: {e}")
        messagebox.showerror("Error", "Unexpected error finding elements.")
        error_flag['error'] = True
        raise Exception("Unexpected error finding elements.")

# Creates a wait until an element becomes clickable
def wait_until_clickable(source, timeout, xpath, error_flag=None, critical=False, message="", retries=3, retry_delay=0.5):
    for attempt in range(1, retries + 1):
        try:
            element = WebDriverWait(source, timeout).until(EC.element_to_be_clickable((By.XPATH, xpath)))
            return element
        except StaleElementReferenceException as e:
            logging.warning(f"StaleElementReferenceException (attempt {attempt}/{retries}) for {xpath}: {e}")
            time.sleep(retry_delay)
        except TimeoutException:
            logging.warning(f"Timeout after {timeout}s waiting for clickable: {xpath}")
            break

    if critical:
        logging.error(f"{message or 'Element not clickable'} — XPath: {xpath}")
        if error_flag is not None:
            error_flag['error'] = True
            messagebox.showerror("Error", message or "Element not clickable")
        raise TimeoutException(message or "Element not clickable")

    logging.warning(f"Could not find clickable element after {retries} attempts: {xpath}")
    return None

# Creates a wait until an element is visible
def wait_until_visible(driver, timeout, xpath, error_flag=None, critical=False, message=""):
    try:
        element = WebDriverWait(driver, timeout).until(EC.visibility_of_element_located((By.XPATH, xpath)))
        return element
    except TimeoutException:
        logging.warning(f"Timeout: Element not visible for XPath: {xpath} within {timeout} seconds.")
        if critical:
            logging.error(f"{message}.")
            messagebox.showerror("Error", f"{message}.")
            error_flag['error'] = True
            raise TimeoutException(message)
        return None
    except NoSuchElementException:
        logging.warning(f"Error: Element not visible for XPath: {xpath}")
        if critical:
            logging.error(f"{message}.")
            messagebox.showerror("Error", f"{message}.")
            error_flag['error'] = True
            raise Exception(message)
        return None
    except Exception as e:
        logging.error(f"Unexpected error for XPath: {xpath}. Error: {e}")
        messagebox.showerror("Error", "Unexpected error waiting for element.")
        error_flag['error'] = True
        raise Exception("Unexpected error waiting for element.")

# Attempts to find an element until success
def search_until_success(driver, xpath, error_flag=None, critical=False, message="", timeout=1, max_retries=10):
    retries = 0
    while retries < max_retries:
        try:
            element = wait_until_clickable(driver, timeout, xpath)
            if element:
                return element
            else:
                time.sleep(timeout)
                retries += 1
        except ElementClickInterceptedException:
            time.sleep(timeout)
            retries += 1
    logging.warning(f"Timeout: Search for element with XPath: {xpath} unsuccessful within {timeout} seconds.")
    if critical:
        logging.error(f"{message}.")
        messagebox.showerror("Error", f"{message}.")
        error_flag['error'] = True
        raise Exception(message)
    return None

# Scrolls an element into view with some extra scrolling using JavaScript
def scroll_into_view(driver, element, extra_scroll=500):
    try:
        driver.execute_script("arguments[0].scrollIntoView();", element)
        driver.execute_script("window.scrollBy(0, arguments[0]);", extra_scroll)
    except Exception as e:
        logging.warning(f"Failed to scroll element into view. Error: {e}")

# Toggles a switch in the webpage
def toggle_switch(driver, val, label_xpath, checkbox_xpath, retries=3, delay=0.5):
    for attempt in range(retries):
        try:
            checkbox = find_by_xpath(driver, checkbox_xpath)
            label = find_by_xpath(driver, label_xpath)
            is_checked = checkbox.is_selected()

            if val == 'y' and not is_checked:
                label.click()
                return True
            elif val == 'n' and is_checked:
                label.click()
                return False
            return is_checked

        except StaleElementReferenceException as e:
            logging.warning(f"Stale element on toggle (attempt {attempt+1}/{retries}): {e}")
            time.sleep(delay)

    logging.warning(f"Giving up toggling after {retries} retries")
    return None
    
# Toggles a switch in the webpage using JavaScript
def toggle_switch_js(driver, val, row_elem, label_script, checkbox_script, retries=3, delay=0.5):
    for attempt in range(retries):
        try:
            label = driver.execute_script(label_script, row_elem)
            checkbox = driver.execute_script(checkbox_script, row_elem)
            is_checked = checkbox.is_selected()

            if val == 'y' and not is_checked:
                label.click()
                return True
            elif val == 'n' and is_checked:
                label.click()
                return False
            return is_checked

        except StaleElementReferenceException as e:
            logging.warning(f"toggle_switch_js stale (attempt {attempt+1}): {e}")
            time.sleep(delay)

    logging.warning("toggle_switch_js giving up after retries")
    return False
    
# Click the sign-in button and wait for the user to enter login credentials.
def sign_in(driver, error_flag):
    link = find_by_xpath(driver, "//*[@id='integration_login']/div[1]/p/a", error_flag, True, "Sign-in button not found")
    if link:
        link.click()
    wait_until_clickable(driver, 3600, "//*[@id='logo_link']/div", error_flag, True, "Session timed out during sign-in")

# Deletes popup announcements if present
def delete_popup_announcement(driver):
    popup_close = find_by_xpath(driver, "/html/body/div[1]/div/i")
    if popup_close: popup_close.click()
    announcement = find_by_xpath(driver, "//*[@id='top_nav']/div[2]/span[2]")
    if announcement: announcement.click()
