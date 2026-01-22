from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
import sys
import os
import time

# Setup Selenium
options = Options()
options.add_experimental_option("detach", True)  
options.add_argument("--start-maximized")  
options.add_argument("--disable-blink-features=AutomationControlled")
options.add_experimental_option("excludeSwitches", ["enable-automation"])
options.add_experimental_option("useAutomationExtension", False)

download_folder = r"<FILE PATH>"  # Save location for the combined file


# Prevent "multiple downloads" pop-up
prefs = {
    "profile.default_content_settings.popups": 0,
    "download.default_directory": download_folder,  
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "profile.content_settings.exceptions.automatic_downloads.*.setting": 1
}
options.add_experimental_option("prefs", prefs)


# Initialize Chrome WebDriver
service = Service(ChromeDriverManager().install())
driver = webdriver.Chrome(service=service, options=options)
wait = WebDriverWait(driver, 20)

# Navigate to the dashboard
dashboard_url = "https://a810-dobnow.nyc.gov/Publish/Index.html#!/maindashBoard?AuthToken=<AUTHTOKEN>"
driver.execute_script(f"window.location.href = '{dashboard_url}';")
time.sleep(2)

from selenium.common.exceptions import NoAlertPresentException, UnexpectedAlertPresentException, ElementClickInterceptedException

def dismiss_any_alert_or_modal():
    # Handle JS Alerts (native browser alerts)
    try:
        alert = driver.switch_to.alert
        print("⚠️ Detected browser alert, dismissing it...")
        alert.dismiss()
        time.sleep(1)
        return
    except NoAlertPresentException:
        pass
    except UnexpectedAlertPresentException:
        try:
            alert = driver.switch_to.alert
            alert.dismiss()
            print("⚠️ Unexpected alert dismissed.")
        except:
            pass

    # Handle common HTML modals (Bootstrap, Angular, etc.)
    try:
        modals = driver.find_elements(By.XPATH, "//div[contains(@class, 'modal') and contains(@class, 'show') and not(contains(@style, 'display: none'))]")
        for modal in modals:
            if modal.is_displayed():
                print("⚠️ Found visible HTML modal, trying to close it...")
                # Try clicking close button inside modal
                close_buttons = modal.find_elements(By.XPATH, ".//button[contains(text(),'Close') or contains(@class,'close')]")
                for btn in close_buttons:
                    if btn.is_displayed() and btn.is_enabled():
                        driver.execute_script("arguments[0].click();", btn)
                        print("✅ Modal closed.")
                        time.sleep(1)
                        return
                print("❌ Couldn't find close button, continuing anyway.")
    except Exception as e:
        print(f"⚠️ Error while handling modals: {e}")

    # Optional: handle overlays
    try:
        overlay = driver.find_element(By.XPATH, "//div[contains(@class, 'veil') or contains(@class, 'overlay')]")
        if overlay.is_displayed():
            print("⚠️ Found overlay, trying to hide it...")
            driver.execute_script("arguments[0].style.display='none';", overlay)
            time.sleep(1)
    except:
        pass  # No overlay found = OK



#Function to clear existing Excel files before downloading new ones
def clear_existing_files(directory):
    for file in os.listdir(directory):
        if file.endswith(".xlsx") or file.endswith(".xls"):
            file_path = os.path.join(directory, file)
            try:
                os.remove(file_path)
                print(f"Deleted old file: {file_path}")
            except Exception as e:
                print(f"Error deleting {file}: {e}")

#Clicks an element using JavaScript to prevent click interception issues.
def click_element_safe(element):
    driver.execute_script("arguments[0].click();", element)
    time.sleep(1)  # Allow UI update

#Finds and selects 'All' in dropdowns dynamically.
def select_dropdown_all():
    dropdowns = driver.find_elements(By.XPATH, "//select[contains(@id, 'reportYear') and not(contains(@style, 'display: none'))]")  # Ignore hidden dropdowns
    
    for dropdown in dropdowns:
        dropdown_id = dropdown.get_attribute("id")
        print(f"Setting dropdown {dropdown_id} to 'ALL'...")

        driver.execute_script("""
            var select = arguments[0];
            for (var i = 0; i < select.options.length; i++) {
                if (select.options[i].text === "All") {
                    select.selectedIndex = i;
                    select.dispatchEvent(new Event('change'));
                    break;
                }
            }
        """, dropdown)
        time.sleep(2)  # Allow UI update

#Finds the grid menu and clicks the export button.
def export_data(context_name):
    print(f"Searching for grid menu button in {context_name}...")

    grid_containers = driver.find_elements(By.XPATH, "//div[contains(@class, 'dashboardGrid')]")
    if not grid_containers:
        print(f"No grid found in {context_name}. Skipping export...")
        return

    for grid in grid_containers:
        try:
            grid_menu_button = grid.find_element(By.CLASS_NAME, "ui-grid-icon-menu")
            click_element_safe(grid_menu_button)
            print(f"Grid menu opened in {context_name}")

            export_button = wait.until(EC.visibility_of_element_located((By.XPATH, "//button[contains(text(), 'Export all data as Excel')]")))
            driver.execute_script("arguments[0].scrollIntoView({block: 'start'});", export_button)
            time.sleep(1)
            click_element_safe(export_button)
            print(f"Clicked 'Export all data as Excel' button in {context_name}.")

            time.sleep(2)  # Wait for download to start
            break  # Stop after one successful export

        except Exception as e:
            print(f"Export failed in {context_name}: {e}")

try:
    # Clear existing files before downloading
    clear_existing_files(download_folder)

    wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
    print("Dashboard page fully loaded.")

    print("Waiting for the 'Elevator' link...")
    elevator_link = wait.until(EC.presence_of_element_located((By.XPATH, "//a[contains(text(), 'Elevator')]")))

    if elevator_link.is_displayed() and elevator_link.is_enabled():
        print("Elevator link found. Attempting to click...")
        driver.execute_script("arguments[0].click();", elevator_link)
        print("Clicked on 'Elevator' link successfully.")
    else:
        print("Elevator link is not clickable. Trying JavaScript force click.")
        driver.execute_script("arguments[0].click();", elevator_link)

    time.sleep(1)  # Adjust as needed

    main_tabs_with_radio_subtabs = ["Inspection/Test Reports", "Affirmation of Corrections"]
    main_tabs = wait.until(EC.presence_of_all_elements_located((By.XPATH, "//ul[@id='mainDashboardNav']/li")))

    for i in range(len(main_tabs)):  
        dismiss_any_alert_or_modal()
        main_tabs = driver.find_elements(By.XPATH, "//ul[@id='mainDashboardNav']/li")  # Re-fetch fresh elements
        tab = main_tabs[i]  # Access tab by index
        tab_name = tab.text.strip()

        if "My Favorites" in tab_name:
            print(f"Skipping tab: {tab_name}")
            continue

        print(f"Clicking on main tab: {tab_name}")
        driver.execute_script("arguments[0].click();", tab)
        time.sleep(3)

        select_dropdown_all()


        if tab_name in main_tabs_with_radio_subtabs:
            print(f"Tab {tab_name} has radio button sub-tabs, detecting options...")
            radio_labels = wait.until(EC.presence_of_all_elements_located(
                (By.XPATH, "//div[contains(@class,'DashboardLabels')]//label")
            ))


            for label in radio_labels:
                if label.is_displayed():
                    sub_tab_name = label.text.strip()
                    print(f"  -> Selecting radio sub-tab: {sub_tab_name}")
                    driver.execute_script("arguments[0].click();", label)
                    time.sleep(2)

                    export_data(sub_tab_name)
                    driver.execute_script("window.scrollTo(0, 0);")
        else:
            export_data(tab_name)
            driver.execute_script("window.scrollTo(0, 0);")

except Exception as e:
    print(f"Error: {e}")
    sys.exit(1)

finally:
    time.sleep(1)
    driver.quit()
