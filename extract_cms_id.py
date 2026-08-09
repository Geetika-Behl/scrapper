from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from webdriver_manager.chrome import ChromeDriverManager
import json
import time
import re

driver = webdriver.Chrome(ChromeDriverManager().install())
driver.get("https://incometaxindia.gov.in/pages/acts/income-tax-act.aspx")

CMS_ID_PATTERN = re.compile(r"openRuleViewer\('Act', '(\d+)'")

all_data = []
"""Start a loop to extract data from multiple pages"""
while True:
    try:
        WebDriverWait(driver, 10).until(
            EC.presence_of_all_elements_located((By.CLASS_NAME, "info-ui-click"))
        )
      
        sections = driver.find_elements(By.CLASS_NAME, "info-ui-click")

        for section in sections:
            try:
                title_tag = section.find_element(By.CLASS_NAME, "dt-ui-info-h1")
                title = title_tag.text.strip() if title_tag else "No title"

                section_no = re.search(r"(\d+[A-Za-z]*)", title)
                section_no = section_no.group(1) if section_no else "No Section Number"

                description_tag = section.find_element(By.CLASS_NAME, "dt-text-info-p")
                description = description_tag.text.strip() if description_tag else "No description"

                onclick_attr = section.get_attribute("onclick") or "No onclick attribute"

                cms_id = "No CMS ID"
                cms_match = CMS_ID_PATTERN.search(onclick_attr)
                if cms_match:
                    cms_id = cms_match.group(1)

                all_data.append({
                    "Section Number": section_no,
                    "Section Title": title,
                    "Description": description,
                    "CMS ID": cms_id
                })
            except Exception as e:
                print(f"Error extracting section data: {e}")

        '''Click the "Next Page" button'''
        try:
            next_button = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.ID, "ctl00_SPWebPartManager1_g_b48b8a2e_ffe5_43ff_ab75_55de58b3026a_ctl01_imgbtnNext"))
            )
            next_button.click()
            print("Extracted data & clicked Next Page")

            time.sleep(3)
        except (NoSuchElementException, TimeoutException):
            print("No more pages to iterate or button not found.")
            break  

    except TimeoutException:
        print("Page took too long to load. Exiting...")
        break

"""Save extracted data to a JSON file."""
with open("extracted_data.json", "w", encoding="utf-8") as f:
    json.dump(all_data, f, indent=4, ensure_ascii=False)

driver.quit()
print("Data extraction complete. Saved to extracted_data.json")
