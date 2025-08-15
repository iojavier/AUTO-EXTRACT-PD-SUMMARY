import customtkinter as ctk
from tkinter import filedialog
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import ElementClickInterceptedException, StaleElementReferenceException, TimeoutException
import time
import openpyxl
from openpyxl.styles import Alignment, Font
import os
import glob
import threading
import queue
import sys
from io import StringIO

class RedirectText:
    def __init__(self, text_widget):
        self.text_widget = text_widget
        self.output = StringIO()

    def write(self, string):
        self.text_widget.insert("end", string)
        self.text_widget.see("end")
        self.output.write(string)

    def flush(self):
        self.text_widget.update_idletasks()

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Predictive Summary Extractor")
        self.root.geometry("700x600")
        ctk.set_appearance_mode("dark")  # Dark theme for modern look
        ctk.set_default_color_theme("blue")  # Blue accents
        self.is_running = False
        self.stop_event = threading.Event()
        self.log_queue = queue.Queue()
        self.target_progress = 0
        self.current_progress = 0

        # Main frame
        self.main_frame = ctk.CTkFrame(root)
        self.main_frame.pack(padx=20, pady=20, fill="both", expand=True)

        # Title
        ctk.CTkLabel(self.main_frame, text="Predictive Summary Extractor", font=("Arial", 20, "bold")).pack(pady=10)

        # Environment selection
        env_frame = ctk.CTkFrame(self.main_frame)
        env_frame.pack(padx=10, pady=5, fill="x")
        ctk.CTkLabel(env_frame, text="Environment:").grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.env_combobox = ctk.CTkComboBox(env_frame, values=[f"Envi {i}" for i in range(1, 11)], width=300)
        self.env_combobox.set("Envi 1")
        self.env_combobox.grid(row=0, column=1, padx=10, pady=5, sticky="ew")

        # Login credentials
        login_frame = ctk.CTkFrame(self.main_frame)
        login_frame.pack(padx=10, pady=5, fill="x")
        
        ctk.CTkLabel(login_frame, text="Username:").grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.username_entry = ctk.CTkEntry(login_frame, width=300)
        self.username_entry.insert(0, "KPILUSTRISIMO")
        self.username_entry.grid(row=0, column=1, padx=10, pady=5, sticky="ew")

        ctk.CTkLabel(login_frame, text="Password:").grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.password_entry = ctk.CTkEntry(login_frame, show="*", width=300)
        self.password_entry.insert(0, "$PMadr!d1234!")
        self.password_entry.grid(row=1, column=1, padx=10, pady=5, sticky="ew")

        # File paths
        file_frame = ctk.CTkFrame(self.main_frame)
        file_frame.pack(padx=10, pady=5, fill="x")

        ctk.CTkLabel(file_frame, text="Input File:").grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.input_file_entry = ctk.CTkEntry(file_frame, width=300)
        self.input_file_entry.insert(0, r"C:\Users\SPM\Documents\Save Files Here\PREDICTIVE_SUMMARY\EXTRACTME!.xlsx")
        self.input_file_entry.grid(row=0, column=1, padx=10, pady=5, sticky="ew")
        ctk.CTkButton(file_frame, text="Browse", command=self.browse_input, width=80).grid(row=0, column=2, padx=10, pady=5)

        ctk.CTkLabel(file_frame, text="Download Dir:").grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.download_dir_entry = ctk.CTkEntry(file_frame, width=300)
        self.download_dir_entry.insert(0, r"C:\Users\SPM\Downloads")
        self.download_dir_entry.grid(row=1, column=1, padx=10, pady=5, sticky="ew")
        ctk.CTkButton(file_frame, text="Browse", command=self.browse_download, width=80).grid(row=1, column=2, padx=10, pady=5)

        ctk.CTkLabel(file_frame, text="Output File:").grid(row=2, column=0, padx=10, pady=5, sticky="w")
        self.output_file_entry = ctk.CTkEntry(file_frame, width=300)
        self.output_file_entry.insert(0, r"C:\Users\SPM\Documents\Save Files Here\PREDICTIVE_SUMMARY\Consolidated_Report.xlsx")
        self.output_file_entry.grid(row=2, column=1, padx=10, pady=5, sticky="ew")
        ctk.CTkButton(file_frame, text="Browse", command=self.browse_output, width=80).grid(row=2, column=2, padx=10, pady=5)

        # Progress bar with percentage label
        self.progress_frame = ctk.CTkFrame(self.main_frame)
        self.progress_frame.pack(padx=10, pady=10, fill="x")
        self.progress_label = ctk.CTkLabel(self.progress_frame, text="Progress: 0%", font=("Arial", 12))
        self.progress_label.pack()
        self.progress_bar = ctk.CTkProgressBar(self.progress_frame, width=400)
        self.progress_bar.set(0)
        self.progress_bar.pack(pady=5)

        # Log display
        self.log_text = ctk.CTkTextbox(self.main_frame, height=200, wrap="word")
        self.log_text.pack(padx=10, pady=10, fill="both", expand=True)

        # Redirect print to log
        self.redirector = RedirectText(self.log_text)
        sys.stdout = self.redirector

        # Buttons
        button_frame = ctk.CTkFrame(self.main_frame)
        button_frame.pack(padx=10, pady=5, fill="x")
        self.start_button = ctk.CTkButton(button_frame, text="Start", command=self.start_process, width=100)
        self.start_button.pack(side="left", padx=10)
        self.stop_button = ctk.CTkButton(button_frame, text="Stop", command=self.stop_process, width=100, state="disabled")
        self.stop_button.pack(side="left", padx=10)

        # Start progress animation
        self.root.after(50, self.update_progress)

    def browse_input(self):
        file = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if file:
            self.input_file_entry.delete(0, ctk.END)
            self.input_file_entry.insert(0, file)

    def browse_download(self):
        directory = filedialog.askdirectory()
        if directory:
            self.download_dir_entry.delete(0, ctk.END)
            self.download_dir_entry.insert(0, directory)

    def browse_output(self):
        file = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if file:
            self.output_file_entry.delete(0, ctk.END)
            self.output_file_entry.insert(0, file)

    def update_progress(self):
        if self.current_progress < self.target_progress:
            self.current_progress += 0.01  # Smooth increment
            self.progress_bar.set(self.current_progress / 100)
            self.progress_label.configure(text=f"Progress: {self.current_progress:.1f}%")
        elif self.current_progress > self.target_progress:
            self.current_progress = self.target_progress
            self.progress_bar.set(self.current_progress / 100)
            self.progress_label.configure(text=f"Progress: {self.current_progress:.1f}%")
        self.root.after(50, self.update_progress)

    def start_process(self):
        if self.is_running:
            print("Process is already running.")
            return
        self.is_running = True
        self.start_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        self.current_progress = 0
        self.target_progress = 0
        self.progress_bar.set(0)
        self.progress_label.configure(text="Progress: 0%")
        self.log_text.delete("1.0", ctk.END)
        threading.Thread(target=self.run_selenium, daemon=True).start()

    def stop_process(self):
        if self.is_running:
            self.stop_event.set()
            self.is_running = False
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled")
            print("Process stopped by user.")

    def run_selenium(self):
        try:
            # Setup WebDriver
            options = webdriver.ChromeOptions()
            options.add_argument("--disable-notifications")
            options.add_argument("--no-default-browser-check")
            options.add_argument("--disable-popup-blocking")
            driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
            original_window = driver.current_window_handle

            # Determine environment URL based on selection
            env_number = int(self.env_combobox.get().split()[-1])
            base_url = f"https://texxen-voliappe{env_number}.spmadridph.com/admin/"
            driver.get(base_url)
            time.sleep(0.5)
            username_field = driver.find_element(By.XPATH, "/html/body/div/div/form[1]/div[1]/input")
            username_field.send_keys(self.username_entry.get())
            password_field = driver.find_element(By.XPATH, "/html/body/div/div/form[1]/div[2]/input")
            password_field.send_keys(self.password_entry.get())
            login_button = driver.find_element(By.CSS_SELECTOR, "#normalLogin > button")
            login_button.click()
            time.sleep(0.5)

            # Navigate to Report
            report_menu = driver.find_element(By.CSS_SELECTOR, "#report-menu > a > svg")
            report_menu.click()
            time.sleep(0.5)
            report_type_dropdown = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "#reportTypeDiv > div.dropdown.bootstrap-select.form-control > button > div > div > div"))
            )
            report_type_dropdown.click()
            predictive_campaign_summary = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "#reportTypeDiv > div.dropdown.bootstrap-select.form-control.show > div > div.inner.show > ul > li:nth-child(9) > a > span.text"))
            )
            predictive_campaign_summary.click()
            time.sleep(0.5)
            aborted_radio = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "#radVdialerCampaignAbort"))
            )
            aborted_radio.click()
            time.sleep(60)

            # Load Excel file
            input_file = self.input_file_entry.get()
            try:
                workbook = openpyxl.load_workbook(input_file)
            except Exception as e:
                print(f"Error loading input file: {e}")
                self.is_running = False
                self.start_button.configure(state="normal")
                self.stop_button.configure(state="disabled")
                driver.quit()
                return
            sheet = workbook.active
            lead_names = [(cell.value.strip(), cell.row) for cell in sheet['B'][1:] if cell.value and isinstance(cell.value, str)]
            total_leads = len(lead_names)
            if sheet['C1'].value is None:
                sheet['C1'].value = "Status"
            workbook.save(input_file)

            # Initialize master workbook
            download_dir = self.download_dir_entry.get()
            consolidated_file = self.output_file_entry.get()
            master_workbook = None
            master_sheet = None
            current_row = 1
            if os.path.exists(consolidated_file):
                try:
                    master_workbook = openpyxl.load_workbook(consolidated_file)
                    master_sheet = master_workbook.active
                    for row in range(1, master_sheet.max_row + 1):
                        if not master_sheet.cell(row=row, column=1).value:
                            current_row = row
                            break
                    else:
                        current_row = master_sheet.max_row + 1
                except Exception as e:
                    print(f"Error loading consolidated file: {e}")
                    workbook.close()
                    driver.quit()
                    self.is_running = False
                    self.start_button.configure(state="normal")
                    self.stop_button.configure(state="disabled")
                    return

            # Columns to right-align and ensure non-bold
            columns_to_align = [
                "Total Calls", "Spent Time", "Talk Time", "AVG Talk Time",
                "Wait Time", "Average Wait Time", "Write Time", "AVG Write Time",
                "Pause Time", "Pause Count"
            ]
            # Columns to ensure non-bold
            columns_to_unbold = [
                "Date", "Collector Name", "Total Calls", "Spent Time", "Talk Time",
                "AVG Talk Time", "Wait Time", "Average Wait Time", "Write Time",
                "AVG Write Time", "Pause Time", "Pause Count"
            ]

            # Process leads
            processed_leads = 0
            for lead_name, row_num in lead_names:
                if self.stop_event.is_set():
                    break
                status = sheet.cell(row=row_num, column=3).value
                if status in ["Done", "Not Found", "No Data"]:
                    print(f"Lead '{lead_name}' already has status '{status}'. Skipping.")
                    processed_leads += 1
                    self.target_progress = (processed_leads / total_leads) * 100
                    continue

                if driver.current_window_handle != original_window:
                    driver.switch_to.window(original_window)

                max_retries = 3
                for attempt in range(max_retries):
                    try:
                        campaign_dropdown = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, "#blockSingleVdialerCampaign > div > button > div"))
                        )
                        campaign_dropdown.click()
                        break
                    except ElementClickInterceptedException:
                        print(f"Click intercepted for lead: {lead_name}. Attempt {attempt + 1}/{max_retries}.")
                        driver.execute_script("document.querySelector('#blockSingleVdialerCampaign > div > button').click();")
                        time.sleep(0.1)
                else:
                    print(f"Failed to open dropdown for lead: {lead_name}. Marking as 'No Data'.")
                    sheet.cell(row=row_num, column=3).value = "No Data"
                    workbook.save(input_file)
                    processed_leads += 1
                    self.target_progress = (processed_leads / total_leads) * 100
                    continue

                time.sleep(0.1)
                try:
                    search_bar = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, "body > div.bs-container.dropdown.bootstrap-select.show > div > div.bs-searchbox > input"))
                    )
                    search_bar.click()
                    search_bar.send_keys(lead_name)
                    time.sleep(0.1)
                except (TimeoutException, StaleElementReferenceException):
                    print(f"Search bar issue for lead: {lead_name}. Reopening dropdown.")
                    driver.execute_script("document.querySelector('#blockSingleVdialerCampaign > div > button').click();")
                    time.sleep(0.1)
                    try:
                        search_bar = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, "body > div.bs-container.dropdown.bootstrap-select.show > div > div.bs-searchbox > input"))
                        )
                        search_bar.click()
                        search_bar.send_keys(lead_name)
                        time.sleep(0.1)
                    except:
                        print(f"Failed to interact with search bar for lead: {lead_name}. Marking as 'No Data'.")
                        sheet.cell(row=row_num, column=3).value = "No Data"
                        workbook.save(input_file)
                        processed_leads += 1
                        self.target_progress = (processed_leads / total_leads) * 100
                        continue

                try:
                    list_box_item = WebDriverWait(driver, 1).until(
                        EC.element_to_be_clickable((By.XPATH, f"//div[contains(@class, 'inner show')]//a[normalize-space()='{lead_name}']"))
                    )
                    list_box_item.click()
                    time.sleep(0.1)
                except TimeoutException:
                    print(f"Lead name '{lead_name}' not found. Marking as 'Not Found'.")
                    sheet.cell(row=row_num, column=3).value = "Not Found"
                    workbook.save(input_file)
                    try:
                        search_bar.click()
                        search_bar.send_keys(Keys.CONTROL + "a")
                        search_bar.send_keys(Keys.DELETE)
                        time.sleep(0.1)
                        dropdown_open = driver.find_elements(By.CSS_SELECTOR, "body > div.bs-container.dropdown.bootstrap-select.show")
                        if not dropdown_open:
                            campaign_dropdown = WebDriverWait(driver, 10).until(
                                EC.element_to_be_clickable((By.CSS_SELECTOR, "#blockSingleVdialerCampaign > div > button > div"))
                            )
                            campaign_dropdown.click()
                        time.sleep(0.1)
                    except:
                        driver.execute_script("document.querySelector('#blockSingleVdialerCampaign > div > button').click();")
                    processed_leads += 1
                    self.target_progress = (processed_leads / total_leads) * 100
                    continue

                try:
                    generate_button = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, "#report-submit"))
                    )
                    generate_button.click()
                    time.sleep(0.1)
                except TimeoutException:
                    print(f"Generate button not clickable for lead: {lead_name}. Marking as 'No Data'.")
                    sheet.cell(row=row_num, column=3).value = "No Data"
                    workbook.save(input_file)
                    processed_leads += 1
                    self.target_progress = (processed_leads / total_leads) * 100
                    continue

                try:
                    download_button = WebDriverWait(driver, 2).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, "#vue_export_button"))
                    )
                    download_button.click()
                    time.sleep(0.1)
                    export_all_data = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, "#option-export-all"))
                    )
                    export_all_data.click()
                    time.sleep(0.1)

                    timeout = 30
                    start_time = time.time()
                    downloaded_file = None
                    while time.time() - start_time < timeout:
                        files = glob.glob(os.path.join(download_dir, "*.xlsx"))
                        for file in files:
                            if os.path.getmtime(file) > start_time and not file.endswith("Consolidated_Report.xlsx") and not file.endswith(".crdownload"):
                                downloaded_file = file
                                break
                        if downloaded_file:
                            break
                        time.sleep(1)

                    if not downloaded_file:
                        print(f"No file downloaded for lead: {lead_name}. Marking as 'No Data'.")
                        sheet.cell(row=row_num, column=3).value = "No Data"
                        workbook.save(input_file)
                        processed_leads += 1
                        self.target_progress = (processed_leads / total_leads) * 100
                        continue

                    wb = openpyxl.load_workbook(downloaded_file)
                    sheet_downloaded = wb.active

                    # Extract date from last 6 digits of lead_name (MMDDYY format)
                    try:
                        date_str = lead_name[-6:]  # Get last 6 digits
                        formatted_date = f"{date_str[:2]}/{date_str[2:4]}/{date_str[4:]}"
                    except:
                        formatted_date = "Invalid Date"

                    if master_workbook is None:
                        master_workbook = wb
                        master_sheet = sheet_downloaded
                        last_column = master_sheet.max_column
                        # Change SNo. to Date in header
                        for col in range(1, last_column + 1):
                            if master_sheet.cell(row=1, column=col).value == "SNo.":
                                master_sheet.cell(row=1, column=col).value = "Date"
                                break
                        master_sheet.cell(row=1, column=last_column + 1).value = "Source File"
                        for row in range(2, master_sheet.max_row):
                            for col in range(1, master_sheet.max_column + 1):
                                master_sheet.cell(row=row, column=col).value = sheet_downloaded.cell(row=row, column=col).value
                                # Reset bold formatting for specified columns
                                if master_sheet.cell(row=1, column=col).value in columns_to_unbold:
                                    master_sheet.cell(row=row, column=col).font = Font(bold=False)
                            master_sheet.cell(row=row, column=last_column + 1).value = lead_name
                            # Set Date column value
                            for col in range(1, master_sheet.max_column + 1):
                                if master_sheet.cell(row=1, column=col).value == "Date":
                                    master_sheet.cell(row=row, column=col).value = formatted_date
                                    master_sheet.cell(row=row, column=col).font = Font(bold=False)
                        # Apply right alignment to specified columns
                        for col in range(1, master_sheet.max_column + 1):
                            if master_sheet.cell(row=1, column=col).value in columns_to_align:
                                for row in range(2, master_sheet.max_row + 1):
                                    master_sheet.cell(row=row, column=col).alignment = Alignment(horizontal='right')
                                    master_sheet.cell(row=row, column=col).font = Font(bold=False)
                        current_row = master_sheet.max_row
                    else:
                        last_column = master_sheet.max_column
                        for row in range(2, sheet_downloaded.max_row):
                            for col in range(1, sheet_downloaded.max_column + 1):
                                master_sheet.cell(row=current_row, column=col).value = sheet_downloaded.cell(row=row, column=col).value
                                # Reset bold formatting for specified columns
                                if master_sheet.cell(row=1, column=col).value in columns_to_unbold:
                                    master_sheet.cell(row=current_row, column=col).font = Font(bold=False)
                            master_sheet.cell(row=current_row, column=last_column).value = lead_name
                            # Set Date column value
                            for col in range(1, master_sheet.max_column + 1):
                                if master_sheet.cell(row=1, column=col).value == "Date":
                                    master_sheet.cell(row=current_row, column=col).value = formatted_date
                                    master_sheet.cell(row=current_row, column=col).font = Font(bold=False)
                            # Apply right alignment to specified columns
                            for col in range(1, master_sheet.max_column + 1):
                                if master_sheet.cell(row=1, column=col).value in columns_to_align:
                                    master_sheet.cell(row=current_row, column=col).alignment = Alignment(horizontal='right')
                                    master_sheet.cell(row=current_row, column=col).font = Font(bold=False)
                            current_row += 1

                    master_workbook.save(consolidated_file)
                    sheet.cell(row=row_num, column=3).value = "Done"
                    workbook.save(input_file)
                    os.remove(downloaded_file)

                except TimeoutException:
                    print(f"No download button found for lead: {lead_name}. Marking as 'No Data'.")
                    sheet.cell(row=row_num, column=3).value = "No Data"
                    workbook.save(input_file)

                processed_leads += 1
                self.target_progress = (processed_leads / total_leads) * 100

            if master_workbook:
                master_workbook.save(consolidated_file)
                master_workbook.close()
            workbook.save(input_file)
            workbook.close()
            driver.quit()

        except Exception as e:
            print(f"Error in process: {e}")
        finally:
            self.is_running = False
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled")
            print("Process completed or stopped.")

if __name__ == "__main__":
    root = ctk.CTk()
    app = App(root)
    root.mainloop()