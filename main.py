import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox
import pandas as pd
import requests
from bs4 import BeautifulSoup
from datetime import datetime, timedelta
import os
import threading
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.dates as mdates
import webbrowser
import urllib.parse
import io
import subprocess
import platform
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, PageBreak, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch
from tkinter import filedialog
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from tkinter import ttk # Required for Tabs
import webbrowser

# --- Configuration ---
EXCEL_FILE = "mf_database_v2.xlsx"
BASE_URL = "https://www.advisorkhoj.com/mutual-funds-research/historical-NAV/"

# Define default report directory
REPORT_DIR = os.path.join(os.getcwd(), "Reports")
if not os.path.exists(REPORT_DIR):
    os.makedirs(REPORT_DIR)

# Set Theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


CLIENT_SHEET_NAME = "Clients" 

class ClientManager:
    @staticmethod
    def load_clients():
        """Reads clients from Sheet2 of the Excel file"""
        if not os.path.exists(EXCEL_FILE): return []
        try:
            df = pd.read_excel(EXCEL_FILE, sheet_name=CLIENT_SHEET_NAME)
            df = df.fillna("") # Fill NaNs with empty string
            return df.to_dict('records')
        except:
            return []

    @staticmethod
    def save_client(name, phone, email):
        """Stores client as multiple rows based on available contact types."""
        
        # Load or create dataframe
        if os.path.exists(EXCEL_FILE):
            try:
                df = pd.read_excel(EXCEL_FILE, sheet_name=CLIENT_SHEET_NAME)
            except:
                df = pd.DataFrame(columns=['Name', 'Contact', 'Type'])
        else:
            df = pd.DataFrame(columns=['Name', 'Contact', 'Type'])

        # Ensure correct columns
        if set(df.columns) != set(['Name', 'Contact', 'Type']):
            df = pd.DataFrame(columns=['Name', 'Contact', 'Type'])

        # Build new rows (1 or 2)
        new_rows = []
        
        if phone:
            new_rows.append({'Name': name, 'Contact': phone, 'Type': 'Whatsapp'})
        
        if email:
            new_rows.append({'Name': name, 'Contact': email, 'Type': 'Email'})
        
        # Append new data without deleting any old rows
        df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)

        # Save back to Excel
        try:
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df.to_excel(writer, sheet_name=CLIENT_SHEET_NAME, index=False)
        except PermissionError:
            messagebox.showerror("Error", "Please close the Excel file before saving.")

            

class MFManager:
    def __init__(self):        
        self.check_db()

    def check_db(self):
        if not os.path.exists(EXCEL_FILE):
            df = pd.DataFrame(columns=["Fund Name", "Slug", "Oldest Date", "Latest Date"])
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name="Master", index=False)
        else:
            df = pd.read_excel(EXCEL_FILE, sheet_name="Master")
            if "Oldest Date" not in df.columns:
                df["Oldest Date"] = df.get("Last Scraped", datetime.now())
                df.rename(columns={"Last Scraped": "Latest Date"}, inplace=True)
                with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl') as writer:
                    df.to_excel(writer, sheet_name="Master", index=False)

    def normalize_name(self, raw_name):
        name = raw_name.strip()
        replacements = {
            "Direct": "Dir", "direct": "Dir",
            "Growth": "Gr", "growth": "Gr",
            "Regular": "Reg", "regular": "Reg",
            "Advantage": "Advtg", "advantage": "Advtg",
        }
        words = name.split()
        new_words = [replacements.get(w, w) for w in words]
        slug = " ".join(new_words)
        return slug

    def get_master_data(self):
        return pd.read_excel(EXCEL_FILE, sheet_name="Master")

    def save_master(self, df_master):
        try:
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                df_master.to_excel(writer, sheet_name="Master", index=False)
        except Exception:
            all_sheets = pd.read_excel(EXCEL_FILE, sheet_name=None)
            all_sheets['Master'] = df_master
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl') as writer:
                for sheet, df in all_sheets.items():
                    df.to_excel(writer, sheet_name=sheet, index=False)

    def scrape_range(self, slug, start_date_str, end_date_str):
        url = f"{BASE_URL}{slug}?start_date={start_date_str}&end_date={end_date_str}"
        # print(f"Scraping Range: {start_date_str} to {end_date_str}")
        try:
            headers = {'User-Agent': 'Mozilla/5.0'}
            r = requests.get(url, headers=headers)
            # print(f"Scraping URL: {url} - Status Code: {r.status_code}")
            soup = BeautifulSoup(r.content, 'html.parser')
            table = soup.find('table', id='historical_nav')
            if not table: return False, pd.DataFrame()
            data = []
            rows = table.find('tbody').find_all('tr')
            for row in rows:
                cols = row.find_all('td')
                if len(cols) == 2:
                    try:
                        dt = datetime.strptime(cols[0].text.strip(), "%d-%m-%Y")
                        nav = float(cols[1].text.strip())
                        data.append({"Date": dt, "NAV": nav})
                    except ValueError: continue
            df = pd.DataFrame(data)
            return True, df
        except Exception as e:
            print(e)
            return False, pd.DataFrame()

    def add_or_extend_fund(self, raw_name, years_back=10):
        slug = self.normalize_name(raw_name)
        sheet_name = slug[:30]
        df_master = self.get_master_data()
        target_end_date = datetime.now()
        target_start_date = target_end_date - timedelta(days=365 * years_back)
        
        row = df_master[df_master['Slug'] == slug]
        
        if row.empty:
            success, df = self.scrape_range(slug, target_start_date.strftime("%d-%m-%Y"), target_end_date.strftime("%d-%m-%Y"))
            if success and not df.empty:
                self.write_sheet(sheet_name, df)
                new_row = {"Fund Name": raw_name, "Slug": slug, "Oldest Date": df['Date'].min(), "Latest Date": df['Date'].max()}
                new_master = pd.concat([df_master, pd.DataFrame([new_row])], ignore_index=True)
                self.save_master(new_master)
                return True, "Fund Added successfully."
            else:
                return False, "Data not found on website."
        else:
            curr_oldest = pd.to_datetime(row.iloc[0]['Oldest Date'])
            curr_latest = pd.to_datetime(row.iloc[0]['Latest Date'])
            updates_made = False
            existing_df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name)
            existing_df['Date'] = pd.to_datetime(existing_df['Date'])
            
            if target_start_date < curr_oldest:
                scrape_end = curr_oldest - timedelta(days=1)
                success, df_old = self.scrape_range(slug, target_start_date.strftime("%d-%m-%Y"), scrape_end.strftime("%d-%m-%Y"))
                if success and not df_old.empty:
                    existing_df = pd.concat([existing_df, df_old])
                    curr_oldest = df_old['Date'].min()
                    updates_made = True
            
            if curr_latest.date() < target_end_date.date():
                scrape_start = curr_latest + timedelta(days=1)
                success, df_new = self.scrape_range(slug, scrape_start.strftime("%d-%m-%Y"), target_end_date.strftime("%d-%m-%Y"))
                if success and not df_new.empty:
                    existing_df = pd.concat([existing_df, df_new])
                    curr_latest = df_new['Date'].max()
                    updates_made = True

            if updates_made:
                existing_df = existing_df.drop_duplicates(subset=['Date']).sort_values(by='Date', ascending=False)
                self.write_sheet(sheet_name, existing_df)
                df_master.loc[df_master['Slug'] == slug, 'Oldest Date'] = curr_oldest
                df_master.loc[df_master['Slug'] == slug, 'Latest Date'] = curr_latest
                self.save_master(df_master)
                return True, "Fund data extended/updated."
            return True, "Data is already covered for this period."

    def write_sheet(self, sheet_name, df):
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df['Date'] = df['Date'].dt.date
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            
    

# --- GUI ---
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.manager = MFManager()
        self.title("MF Tracker Pro v3")
        self.geometry("1200x750")
        self.client_file_states = {}   # Format: {'ClientName': {'file1.pdf': True, 'file2.pdf': False}}
        self.last_selected_client = None  # To know which client we are switching FROM
        self.current_report_folder = REPORT_DIR
        self.multi_vars = {}          # uid → BooleanVar
        self.multi_checkboxes = {}    # (optional, if you want to modify widgets later)
        self.multi_all_selected = False
        self.send_log = []     # list of {client, email, files, status, time}




        
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- Sidebar ---
        self.sidebar = ctk.CTkFrame(self, width=250, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        
        ctk.CTkLabel(self.sidebar, text="MF Analytics", font=ctk.CTkFont(size=22, weight="bold")).pack(pady=20)

        # Inputs
        self.input_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.input_frame.pack(fill="x", padx=10)
        
        ctk.CTkLabel(self.input_frame, text="Fund Name:").pack(anchor="w")
        self.entry_fund = ctk.CTkEntry(self.input_frame, placeholder_text="Name (Empty = Selected)")
        self.entry_fund.pack(fill="x", pady=(0, 10))
        
        ctk.CTkLabel(self.input_frame, text="History Years:").pack(anchor="w")
        self.entry_years = ctk.CTkEntry(self.input_frame)
        self.entry_years.insert(0, "10")
        self.entry_years.pack(fill="x", pady=(0, 10))

        self.btn_add = ctk.CTkButton(self.input_frame, text="Add / Extend History", fg_color="#2CC985", command=self.add_fund_ui)
        self.btn_add.pack(fill="x", pady=5)

        # Actions
        ctk.CTkLabel(self.sidebar, text="Batch Actions:").pack(pady=(20, 5), anchor="w", padx=10)
        
        self.btn_update = ctk.CTkButton(self.sidebar, text="Update Selected (Daily)", command=self.update_selected_ui)
        self.btn_update.pack(padx=10, pady=5, fill="x")
        
        self.btn_analyze = ctk.CTkButton(self.sidebar, text="Analyze Selected", fg_color="#3B8ED0", command=self.analyze_ui)
        self.btn_analyze.pack(padx=10, pady=5, fill="x")

        # --- Main Area with Tabs ---
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.grid(row=0, column=1, sticky="nsew", padx=20, pady=20)
        
        self.tab_view = ctk.CTkTabview(self.main_frame)
        self.tab_view.pack(fill="both", expand=True)
        
        self.tab_portfolio = self.tab_view.add("Portfolio Status")
        self.tab_analysis = self.tab_view.add("Analysis Report")
        
        # --- TAB 1: Portfolio List ---
        self.header_frame = ctk.CTkFrame(self.tab_portfolio, height=40, fg_color="transparent")
        self.header_frame.pack(fill="x", padx=10, pady=5)
        
        self.select_all_var = ctk.BooleanVar(value=False)
        self.chk_select_all = ctk.CTkCheckBox(self.header_frame, text="Select All Funds", variable=self.select_all_var, command=self.toggle_all)
        self.chk_select_all.pack(side="left")

        self.scroll_frame = ctk.CTkScrollableFrame(self.tab_portfolio, label_text="Your Funds")
        self.scroll_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # --- TAB 2: Analysis & Messaging ---
        self.analysis_container = ctk.CTkFrame(self.tab_analysis)
        self.analysis_container.pack(fill="both", expand=True)
        
        # Left side: Analysis Results
        self.analysis_scroll = ctk.CTkScrollableFrame(self.analysis_container, label_text="Analysis Results")
        self.analysis_scroll.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        # Right side: Messaging Controls
        self.msg_frame = ctk.CTkFrame(self.analysis_container, width=250)
        self.msg_frame.pack(side="right", fill="y", padx=5, pady=5)
        
        ctk.CTkLabel(self.msg_frame, text="Send Report", font=("Arial", 18, "bold")).pack(pady=20)
        ctk.CTkLabel(self.msg_frame, text="Method:").pack(anchor="w", padx=10)
        self.combo_method = ctk.CTkComboBox(self.msg_frame, values=["WhatsApp", "Email"], command=self.sync_method_change)
        self.combo_method.pack(fill="x", padx=10, pady=5)
        
        ctk.CTkLabel(self.msg_frame, text="Recipient (Phone/Email):").pack(anchor="w", padx=10)
        self.entry_contact = ctk.CTkEntry(self.msg_frame, placeholder_text="e.g. 919876543210")
        self.entry_contact.pack(fill="x", padx=10, pady=5)
        
        self.btn_send_msg = ctk.CTkButton(self.msg_frame, text="Go to Send Tab", 
                                          fg_color="#E04F5F", 
                                          command=lambda: self.tab_view.set("Send Reports"))
        self.btn_send_msg.pack(fill="x", padx=10, pady=20)
        
        ctk.CTkLabel(self.msg_frame, text="Note: Select funds in the list\non the left to include them.", text_color="gray", wraplength=200).pack(pady=10)
        
        
        # ... inside self.msg_frame setup ...
        
        ctk.CTkLabel(self.msg_frame, text="Export Reports", font=("Arial", 18, "bold")).pack(pady=(20, 10))
        
        self.btn_pdf_all = ctk.CTkButton(self.msg_frame, text="Save ALL as PDF", 
                                         fg_color="#555555", 
                                         command=self.export_all_pdf)
        self.btn_pdf_all.pack(fill="x", padx=10, pady=5)

        # Variables
        self.checkboxes = {}
        self.analysis_checkboxes = {} # For the messaging feature
        self.current_analysis_results = []
        self.load_fund_list()
        
        
        # --- TAB 3: Profit Calculator (Advanced) ---
        self.tab_calc = self.tab_view.add("Tax & Profit Calc")
        
        # Main Container
        calc_container = ctk.CTkScrollableFrame(self.tab_calc)
        calc_container.pack(fill="both", expand=True, padx=10, pady=10)
        
        ctk.CTkLabel(calc_container, text="Advanced Real Profit Calculator", font=("Arial", 20, "bold")).pack(pady=10)

        # --- SECTION A: Investment Inputs ---
        frame_inv = ctk.CTkFrame(calc_container)
        frame_inv.pack(fill="x", padx=10, pady=5)
        
        ctk.CTkLabel(frame_inv, text="Investment Details", font=("Arial", 14, "bold"), text_color="#4A90E2").grid(row=0, column=0, columnspan=4, sticky="w", padx=10, pady=5)

        # Fund Select
        ctk.CTkLabel(frame_inv, text="Select Fund:").grid(row=1, column=0, sticky="e", padx=5)
        self.calc_fund_combo = ctk.CTkComboBox(frame_inv, values=["Analyze First"], width=200)
        self.calc_fund_combo.grid(row=1, column=1, sticky="w", padx=5, pady=5)
        
        # Amount
        ctk.CTkLabel(frame_inv, text="Amount (₹):").grid(row=1, column=2, sticky="e", padx=5)
        self.entry_amount = ctk.CTkEntry(frame_inv, width=100)
        self.entry_amount.insert(0, "50000")
        self.entry_amount.grid(row=1, column=3, sticky="w", padx=5, pady=5)

        # Timeframes
        ctk.CTkLabel(frame_inv, text="Scenario 1 (Months Ago):").grid(row=2, column=0, sticky="e", padx=5)
        self.entry_time_short = ctk.CTkEntry(frame_inv, width=100)
        self.entry_time_short.insert(0, "5") # Default < 1 year
        self.entry_time_short.grid(row=2, column=1, sticky="w", padx=5, pady=5)

        ctk.CTkLabel(frame_inv, text="Scenario 2 (Months Ago):").grid(row=2, column=2, sticky="e", padx=5)
        self.entry_time_long = ctk.CTkEntry(frame_inv, width=100)
        self.entry_time_long.insert(0, "13") # Default > 1 year
        self.entry_time_long.grid(row=2, column=3, sticky="w", padx=5, pady=5)

        # --- SECTION B: Tax & Exit Load Rules ---
        frame_rules = ctk.CTkFrame(calc_container)
        frame_rules.pack(fill="x", padx=10, pady=10)
        
        ctk.CTkLabel(frame_rules, text="Tax & Exit Load Configuration", font=("Arial", 14, "bold"), text_color="#E04F5F").grid(row=0, column=0, columnspan=4, sticky="w", padx=10, pady=5)

        # Exit Load Inputs
        ctk.CTkLabel(frame_rules, text="Exit Load (%):").grid(row=1, column=0, sticky="e", padx=5)
        self.entry_exit_load = ctk.CTkEntry(frame_rules, width=80)
        self.entry_exit_load.insert(0, "1.0") # Default 1%
        self.entry_exit_load.grid(row=1, column=1, sticky="w", padx=5)

        ctk.CTkLabel(frame_rules, text="If redeemed before (Days):").grid(row=1, column=2, sticky="e", padx=5)
        self.entry_exit_days = ctk.CTkEntry(frame_rules, width=80)
        self.entry_exit_days.insert(0, "365") # Default 365 days
        self.entry_exit_days.grid(row=1, column=3, sticky="w", padx=5)

        # Tax Inputs
        ctk.CTkLabel(frame_rules, text="STCG Rate (%):").grid(row=2, column=0, sticky="e", padx=5)
        self.entry_stcg = ctk.CTkEntry(frame_rules, width=80)
        self.entry_stcg.insert(0, "20.0") # Default 20%
        self.entry_stcg.grid(row=2, column=1, sticky="w", padx=5, pady=5)

        ctk.CTkLabel(frame_rules, text="LTCG Rate (%):").grid(row=2, column=2, sticky="e", padx=5)
        self.entry_ltcg = ctk.CTkEntry(frame_rules, width=80)
        self.entry_ltcg.insert(0, "12.5") # Default 12.5%
        self.entry_ltcg.grid(row=2, column=3, sticky="w", padx=5, pady=5)
        
        # Stamp Duty (Fixed typically, but visible)
        ctk.CTkLabel(frame_rules, text="Stamp Duty is fixed at 0.005%", text_color="gray", font=("Arial", 10)).grid(row=3, column=0, columnspan=4, pady=5)

        # Calculate Button
        self.btn_calc = ctk.CTkButton(calc_container, text="Run Deep Analysis", height=40, font=("Arial", 14, "bold"), command=self.run_calculator)
        self.btn_calc.pack(fill="x", padx=50, pady=10)
        
        # --- SECTION C: Results ---
        self.res_frame_calc = ctk.CTkFrame(calc_container, fg_color="transparent")
        self.res_frame_calc.pack(fill="both", expand=True)
        
        # Configure Grid for results
        self.res_frame_calc.grid_columnconfigure(0, weight=1)
        self.res_frame_calc.grid_columnconfigure(1, weight=1)
        
        # --- TAB 4: Campaign / Send Reports ---
        self.tab_campaign = self.tab_view.add("Send Reports")
        
        # Grid Layout for Tab 4
        self.tab_campaign.grid_columnconfigure(0, weight=1) # Left: Clients
        self.tab_campaign.grid_columnconfigure(1, weight=2) # Right: Files & Actions
        self.tab_campaign.grid_rowconfigure(0, weight=1)

        # === LEFT PANEL: Client Management ===
        left_pane = ctk.CTkFrame(self.tab_campaign)
        left_pane.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        
        ctk.CTkLabel(left_pane, text="1. Select Client", font=("Arial", 16, "bold")).pack(pady=10)

        # Add Client Form
        frm_add = ctk.CTkFrame(left_pane)
        frm_add.pack(fill="x", padx=5, pady=5)
        
        self.camp_entry_name = ctk.CTkEntry(frm_add, placeholder_text="Client Name")
        self.camp_entry_name.pack(fill="x", pady=2)
        
        self.camp_entry_phone = ctk.CTkEntry(frm_add, placeholder_text="Phone (e.g. 91987...)")
        self.camp_entry_phone.pack(fill="x", pady=2)
        
        self.camp_entry_email = ctk.CTkEntry(frm_add, placeholder_text="Email Address")
        self.camp_entry_email.pack(fill="x", pady=2)
        
        ctk.CTkButton(frm_add, text="+ Add / Update Client", fg_color="#4A90E2", 
                      command=self.add_client_logic).pack(fill="x", pady=5)

        # Client List (Radio Buttons for Single Selection)
        self.client_scroll = ctk.CTkScrollableFrame(left_pane, label_text="Client List")
        self.client_scroll.pack(fill="both", expand=True, padx=5, pady=5)
        
        self.selected_client_var = ctk.StringVar(value="") # Stores the Name of selected client
        self.client_data_map = {} # To store phone/email mapping
        
        row = ctk.CTkFrame(left_pane)
        row.pack(fill="x", pady=5)

        btn_refresh = ctk.CTkButton(
            row, text="Refresh Lists", fg_color="gray",
            command=self.refresh_campaign_data, width=220
        )
        btn_refresh.pack(side="left", padx=(0, 10))

        all_clients_button = ctk.CTkButton(
            row, text="All Clients", fg_color="gray",
            command=self.select_all_multi_clients, width=220
        )
        all_clients_button.pack(side="left", padx=(0, 10))


        # === RIGHT PANEL: Files & Sending ===
        right_pane = ctk.CTkFrame(self.tab_campaign)
        right_pane.grid(row=0, column=1, sticky="nsew", padx=10, pady=10)
        
        ctk.CTkLabel(right_pane, text="2. Select Files & Send", font=("Arial", 16, "bold")).pack(pady=10)
        
        
        # --- Browse Folder ---
        browse_frame = ctk.CTkFrame(right_pane, fg_color="transparent")
        browse_frame.pack(fill="x", padx=10, pady=(5, 5))

        ctk.CTkLabel(browse_frame, text="Folder:").pack(side="left")

        self.lbl_selected_folder = ctk.CTkLabel(
            browse_frame,
            text=f"(Default Reports folder: {self.current_report_folder})",
            anchor="w"
        )
        self.lbl_selected_folder.pack(side="left", padx=5, expand=True)

        ctk.CTkButton(browse_frame, text="📁 Browse", width=80,
                    command=self.browse_report_folder).pack(side="right")

        
        # Select All Control
        self.var_select_all_files = ctk.BooleanVar(value=False)
        self.chk_select_all_files = ctk.CTkCheckBox(right_pane, text="Select All Files", 
                                                    variable=self.var_select_all_files, 
                                                    command=self.toggle_all_files)
        self.chk_select_all_files.pack(anchor="w", padx=10, pady=(0,5))
        
        # File List
        self.file_scroll = ctk.CTkScrollableFrame(right_pane, label_text=f"Reports in Folder")
        self.file_scroll.pack(fill="both", expand=True, padx=5, pady=5)
        
        self.file_vars = {} # Stores checkbox variables for files

        # Send Controls
        ctrl_frame = ctk.CTkFrame(right_pane, fg_color="transparent")
        ctrl_frame.pack(fill="x", padx=10, pady=10)
        
        ctk.CTkLabel(ctrl_frame, text="Send via:").pack(side="left")
        self.combo_send_method = ctk.CTkComboBox(ctrl_frame, values=["WhatsApp", "Email"], command=self.sync_method_change, width=120)
        self.combo_send_method.pack(side="left", padx=10)
        
        self.btn_send_final = ctk.CTkButton(ctrl_frame, text="🚀 SEND REPORTS", 
                                            fg_color="#2CC985", height=40, font=("Arial", 14, "bold"),
                                            command=self.execute_send)
        self.btn_send_final.pack(side="right", fill="x", expand=True)
        
        self.btn_view_log = ctk.CTkButton(
            ctrl_frame, 
            text="📜 View Send Log",
            height=40,
            command=self.show_send_log
        )
        self.btn_view_log.pack(padx=5,pady=5)

        
        # Initial Load
        self.refresh_campaign_data()
        
    # --- CAMPAIGN / TAB 4 LOGIC ---
    def select_all_multi_clients(self):
        all_selected = all(var.get() for var in self.multi_vars.values())
        new_val = not all_selected

        for var in self.multi_vars.values():
            var.set(new_val)

        self.update_send_button_summary()


    
    def browse_report_folder(self):
        folder = filedialog.askdirectory(initialdir=self.current_report_folder)
        if folder:
            self.current_report_folder = folder
            self.lbl_selected_folder.configure(text=self.current_report_folder)
            self.refresh_file_list_ui(self.current_report_folder)

    



    def sync_method_change(self, choice):
        """
        1. Syncs the value between Tab 2 and Tab 4 dropdowns.
        2. Refreshes the Client List to show only valid clients for the method.
        """
        # Sync the UI elements
        self.combo_method.set(choice)
        self.combo_send_method.set(choice)
        
        # Refresh the client list with the new filter
        self.refresh_client_list_ui(filter_method=choice)
        self.refresh_campaign_data()
        

    # def refresh_campaign_data(self):
    #     """Full refresh (Reloads DB and Files)"""
    #     # 1. Load Files (Create checkboxes)
    #     self.refresh_file_list_ui()
        
    #     # 2. Load Clients (Apply current filter)
    #     current_method = self.combo_send_method.get()
    #     self.refresh_client_list_ui(filter_method=current_method)

    def refresh_client_list_ui(self, filter_method="WhatsApp"):
        """Rebuilds the client radio buttons based on the method (WhatsApp/Email)"""
        
        # Clear existing buttons
        for w in self.client_scroll.winfo_children(): w.destroy()
        self.client_data_map.clear()
        
        # Reset selection if the currently selected client disappears
        self.selected_client_var.set("")
        self.last_selected_client = None

        clients = ClientManager.load_clients()
        clients.sort(key=lambda x: str(x.get('Name','')).lower())

        if not clients:
            ctk.CTkLabel(self.client_scroll, text="No clients in DB.").pack()
            return

        count = 0
        for c in clients:
            name = str(c.get('Name', 'Unknown'))
            phone = str(c.get('Phone', '')).strip()
            email = str(c.get('Email', '')).strip()
            
            # --- FILTER LOGIC ---
            # If WhatsApp selected: Must have phone.
            if filter_method == "WhatsApp" and not phone:
                continue
            # If Email selected: Must have email.
            if filter_method == "Email" and not email:
                continue
                
            count += 1
            
            # Text Display
            display_text = f"{name}"
            # Optional: Show only the relevant contact info to save space
            if filter_method == "WhatsApp": display_text += f"\n📞 {phone}"
            else: display_text += f"\n📧 {email}"

            self.client_data_map[name] = {'phone': phone, 'email': email}
            
            # Create Radio Button
            # COMMAND is crucial here: Trigger file state switch
            
        if count == 0:
             ctk.CTkLabel(self.client_scroll, text=f"No clients with {filter_method}.").pack(pady=10)

    def refresh_file_list_ui(self,report_dir=REPORT_DIR):
        """Rebuilds file checkboxes only (Does not change their state)"""
        for w in self.file_scroll.winfo_children(): w.destroy()
        self.file_vars.clear()
        
        if os.path.exists(report_dir):
            files = [f for f in os.listdir(report_dir) if f.endswith(".pdf")]
            files.sort(key=lambda x: os.path.getmtime(os.path.join(report_dir, x)), reverse=True)
        else:
            files = []
            
        if not files:
            ctk.CTkLabel(self.file_scroll, text="No PDF reports found.").pack(pady=20)
        
        for f_name in files:
            var = ctk.BooleanVar(value=True)  # Default True for fresh load
            
            chk = ctk.CTkCheckBox(
                self.file_scroll,
                text=f_name,
                variable=var,
                command=lambda fname=f_name: self.on_file_checkbox_change(fname)
            )
            chk.pack(anchor="w", pady=2)
            self.file_vars[f_name] = var

        # Initial sync
        self.check_file_sync()
        
    def on_file_checkbox_change(self, fname):
        """
        Triggered when a file checkbox is toggled.
        Updates the current client's state and refreshes summary.
        """
        current_client = self.last_selected_client
        if not current_client:
            return  # No client selected yet

        # Save current file states for this client
        self.client_file_states[current_client] = {
            fname: var.get() for fname, var in self.file_vars.items()
        }

        # Sync master checkbox
        self.check_file_sync()

        # Update multi-selection summary
        self.update_send_button_summary()
    

    def switch_client_context(self, uid):
        """
        Triggered when user clicks a Client Radio Button.
        Handles file selections based on unique client ID.
        """
        new_client = uid
        prev_client = self.last_selected_client
        # print(f"Switching context from {prev_client} to {new_client}")
        print(f"Switching context from {prev_client} to {new_client}")
        print(f"Current file states before switch: {[ (fname, var.get()) for fname, var in self.file_vars.items() ]}")


        # 1. Save previous client's state
        if prev_client:
            # print(f"Saving state for previous client: {prev_client}")
            current_state = {fname: var.get() for fname, var in self.file_vars.items()}
            self.client_file_states[prev_client] = current_state


        # 2. Load new client state
        if new_client in self.client_file_states:
            # print(f"Loading saved state for new client: {new_client}")
            saved_state = self.client_file_states[new_client]

            for fname, var in self.file_vars.items():
                var.set(saved_state.get(fname, True))   # default True for new files
        else:
            # print(f"No saved state for new client: {new_client}")
            # First time selecting this client → select all files
            for var in self.file_vars.values():
                var.set(True)
        # print(f"Current file states: {[ (fname, var.get()) for fname, var in self.file_vars.items() ]}")

        # Sync master checkbox
        self.check_file_sync()

        # Set new as last
        self.last_selected_client = new_client
   

    def add_client_logic(self):
        name = self.camp_entry_name.get().strip()
        phone = self.camp_entry_phone.get().strip()
        email = self.camp_entry_email.get().strip()
        
        if not name:
            tk.messagebox.showerror("Error", "Name is required.")
            return
        if not phone and not email:
            tk.messagebox.showerror("Error", "Please provide at least a Phone or Email.")
            return

        ClientManager.save_client(name, phone, email)

        self.camp_entry_name.delete(0, 'end')
        self.camp_entry_phone.delete(0, 'end')
        self.camp_entry_email.delete(0, 'end')

        self.refresh_campaign_data()
        tk.messagebox.showinfo("Success", "Client saved successfully.")


    def refresh_campaign_data(self):
        """Reloads Clients and Files"""
        
        current_method = self.combo_send_method.get().strip()
        self.refresh_file_list_ui(self.current_report_folder)

        # 1. Refresh Clients
        for w in self.client_scroll.winfo_children(): 
            w.destroy()
        self.client_data_map.clear()
        
        clients = ClientManager.load_clients()

        # 🔥 FILTER: Only keep clients matching current send method
        clients = [
            c for c in clients
            if str(c.get('Type', '')).strip().lower() == current_method.lower()
        ]

        # Sort clients by name
        clients.sort(key=lambda x: str(x.get('Name', '')).lower())

        if not clients:
            ctk.CTkLabel(
                self.client_scroll, 
                text=f"No clients found for '{current_method}'."
            ).pack()
            return   # stop here → no need to refresh files

        for c in clients:
            name = str(c.get('Name', 'Unknown'))
            contact_value = str(c.get('Contact', '')).strip()
            ctype = str(c.get('Type', '')).strip().lower()

            phone = ""
            email = ""

            # ------------------------------
            # MASK PHONE
            # ------------------------------
            if ctype == "phone" or ctype == "whatsapp":    # depending on your type
                raw = contact_value
                if len(raw) >= 8:
                    first4 = raw[:4]
                    last4 = raw[-4:]
                    masked = first4 + ("X" * (len(raw)-8)) + last4
                else:
                    masked = raw
                phone = masked

            # ------------------------------
            # MASK EMAIL
            # ------------------------------
            if ctype == "email":
                email_raw = contact_value
                if "@" in email_raw:
                    user, domain = email_raw.split("@", 1)
                    if len(user) > 2:
                        masked_user = user[:2] + ("X" * (len(user) - 2))
                    else:
                        masked_user = user
                    email = masked_user + "@" + domain
                else:
                    email = email_raw

            # ------------------------------
            # DISPLAY TEXT
            # ------------------------------
            display_text = name
            if phone:
                display_text += f"\n📞 {phone}"
            if email:
                display_text += f"\n📧 {email}"

            # ------------------------------
            # Store Data
            # ------------------------------
            self.client_data_map[name] = {
                'phone': phone,
                'email': email
            }


            unique_id = f"{name}::{contact_value}::{ctype}"

            row = ctk.CTkFrame(self.client_scroll)
            row.pack(fill="x", pady=3)

            # --- SINGLE SELECT (existing)
            rb = ctk.CTkRadioButton(
                row,
                text="",
                variable=self.selected_client_var,
                value=unique_id,
                command=lambda uid=unique_id: (
                    self.update_send_method_options(),
                    self.switch_client_context(uid)
                )
            )
            rb.pack(side="left", padx=5)

            # --- MULTI SELECT (new)
            var = ctk.BooleanVar(value=False)
            chk = ctk.CTkCheckBox(
                row, 
                text=display_text,
                variable=var,
                command=self.update_send_button_summary
            )
            chk.pack(side="left", padx=10)

            # Store for multi-selection management
            self.multi_vars[unique_id] = var

    def update_send_button_summary(self):
        """
        Updates SEND REPORTS button based on multi-selected clients.
        UID format: name::contact::type  (same as radio button value)
        """
        selected_uids = [uid for uid, var in self.multi_vars.items() if var.get()]

        if not selected_uids:
            self.btn_send_final.configure(text="🚀 SEND REPORTS")
            return

        total_pdfs = 0

        for uid in selected_uids:
            # Always prefer saved state if exists
            state = self.client_file_states.get(uid)

            if uid == self.last_selected_client:
                # Use live UI for currently active client
                state = {fname: var.get() for fname, var in self.file_vars.items()}

            if state:
                # Count TRUE selections
                total_pdfs += sum(1 for v in state.values() if v)
            else:
                # No saved state → assume all files exist
                total_pdfs += len(self.file_vars)

        summary = f"Clients: {len(selected_uids)} | PDFs: {total_pdfs}   🚀 SEND REPORTS"
        self.btn_send_final.configure(text=summary)




    
            
            


    def update_send_method_options(self):
        """Auto-selects WhatsApp or Email based on client data"""
        name = self.selected_client_var.get()
        if not name or name not in self.client_data_map: return
        
        data = self.client_data_map[name]
        has_phone = bool(data['phone'])
        has_email = bool(data['email'])
        
        if has_phone and not has_email:
            self.combo_send_method.set("WhatsApp")
        elif has_email and not has_phone:
            self.combo_send_method.set("Email")
        # If both, keep current or default to WhatsApp

    def toggle_all_files(self):
        state = self.var_select_all_files.get()
        for var in self.file_vars.values():
            var.set(state)

        # 🔥 Must sync and refresh
        self.check_file_sync()
        self.update_send_button_summary()


    def check_file_sync(self):
        """Child Checkbox Logic: If one is unchecked, uncheck master"""
        selected = self.selected_client_var.get().strip()

        if not selected:
            # No client → uncheck all
            for var in self.file_vars.values():
                var.set(False)
        else:
            # Client selected → check all
            all_checked = all(var.get() for var in self.file_vars.values())
            self.var_select_all_files.set(all_checked)
        
        

    def execute_send(self):
        """
        Send reports either to:
        - a single selected client (radio button), or
        - multiple clients selected via multi checkboxes (self.multi_vars)
        """
        method = self.combo_send_method.get().strip()

        # --- 1. Collect multi-selected clients (if any) ---
        multi_selected_uids = [uid for uid, var in self.multi_vars.items() if var.get()]

        # Helper to get files for a specific client UID
        def get_files_for_client(uid: str):
            """Return list of selected filenames for a given client UID."""
            if uid == self.last_selected_client:
                # For the active radio client, use live UI
                return [f for f, v in self.file_vars.items() if v.get()]
            else:
                # For others, use saved state (or assume all files if no state yet)
                state = self.client_file_states.get(uid, {})
                if state:
                    return [fname for fname, sel in state.items() if sel]
                else:
                    # No saved state → assume all files selected
                    return list(self.file_vars.keys())

        # --- 2. If MULTI clients selected → prepare jobs for all of them ---
        if multi_selected_uids:
            jobs = []
            errors = []
            print(f"Multi-selected Clients: {multi_selected_uids}")

            for uid_str in multi_selected_uids:
                try:
                    name, contact_info, contact_type = uid_str.split("::")
                except ValueError:
                    errors.append(f"Invalid client format: {uid_str}")
                    continue

                # Check method vs contact type
                if method == "WhatsApp" and contact_type.lower() != "whatsapp":
                    errors.append(f"{name} does not have a WhatsApp contact.")
                    continue
                if method == "Email" and contact_type.lower() != "email":
                    errors.append(f"{name} does not have an Email contact.")
                    continue

                # Get files for this client
                files_for_client = get_files_for_client(uid_str)
                print(f"Client: {name}, Files: {files_for_client}")
                if not files_for_client:
                    errors.append(f"No files selected for {name}.")
                    continue

                msg_body = (
                    f"Hello {name},\n\n"
                    f"Please find the attached reports.\n"
                    f"Files included: {', '.join(files_for_client)}\n\n"
                    f"Generated on {datetime.now().strftime('%d-%b-%Y')}\n\n"
                    f"Regards,\nMF Tracker Pro"
                )

                jobs.append((name, contact_info, contact_type, files_for_client, msg_body))

            if not jobs:
                msg = "\n".join(errors) if errors else "No valid clients to send."
                tk.messagebox.showerror("Error", msg)
                return

            if errors:
                tk.messagebox.showwarning("Warning", "\n".join(errors))

            # --- Multi-send by method ---
            if method == "WhatsApp":
                import urllib.parse, webbrowser, platform, subprocess

                # Open folder ONCE for drag-and-drop
                if platform.system() == "Windows":
                    os.startfile(REPORT_DIR)
                elif platform.system() == "Darwin":
                    subprocess.Popen(["open", REPORT_DIR])
                else:
                    subprocess.Popen(["xdg-open", REPORT_DIR])

                # Open WhatsApp chat for each client
                for name, contact_info, _ctype, files_for_client, msg_body in jobs:
                    encoded_body = urllib.parse.quote(msg_body)
                    url = f"https://web.whatsapp.com/send?phone={contact_info}&text={encoded_body}"
                    webbrowser.open(url)
                    print(f"Opened WhatsApp for {name} with files: {files_for_client}")

                tk.messagebox.showinfo(
                    "Ready",
                    f"Opened WhatsApp for {len(jobs)} clients.\n"
                    f"Drag the selected files from the opened folder into each chat."
                )
                return

            elif method == "Email":
                # One login window, send to all jobs from there
                self.open_smtp_login_window_multi(jobs)
                return

            else:
                tk.messagebox.showerror("Error", f"Unsupported method: {method}")
                return

        # --- 3. NO MULTI selected → fall back to single-client behavior ---

        client_uid_str = self.selected_client_var.get()
        print(f"Selected Client: {client_uid_str}")
        if not client_uid_str:
            tk.messagebox.showerror("Error", "Please select a client from the list.")
            return

        # Parse UID string: format "name::contact::type"
        try:
            name, contact_info, contact_type = client_uid_str.split("::")
        except ValueError:
            tk.messagebox.showerror("Error", "Invalid client format.")
            return

        # Get files currently checked (live UI for the active client)
        selected_files = [f for f, v in self.file_vars.items() if v.get()]
        if not selected_files:
            tk.messagebox.showerror("Error", f"No files selected for {name}.")
            return

        # Determine contact based on method
        if method == "WhatsApp" and contact_type.lower() != "whatsapp":
            tk.messagebox.showerror("Error", f"Client does not have a WhatsApp contact.")
            return
        if method == "Email" and contact_type.lower() != "email":
            tk.messagebox.showerror("Error", f"Client does not have an Email contact.")
            return

        # Construct Message Body
        msg_body = (
            f"Hello {name},\n\nPlease find the attached reports.\n"
            f"Files included: {', '.join(selected_files)}\n\n"
            f"Generated on {datetime.now().strftime('%d-%b-%Y')}\n\nRegards,\nMF Tracker Pro"
        )

        print(f"Preparing to send via {method} to {contact_info} with files: {selected_files}")

        # Handle Methods
        if method == "Email":
            self.open_smtp_login_window(name, contact_info, selected_files, msg_body)
            print("Opened SMTP Login Window for Email sending.")

        elif method == "WhatsApp":
            import urllib.parse, webbrowser, platform, subprocess
            encoded_body = urllib.parse.quote(msg_body)

            # Open folder for Drag-and-Drop
            if platform.system() == "Windows":
                os.startfile(REPORT_DIR)
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", REPORT_DIR])
            else:
                subprocess.Popen(["xdg-open", REPORT_DIR])

            url = f"https://web.whatsapp.com/send?phone={contact_info}&text={encoded_body}"
            webbrowser.open(url)

            tk.messagebox.showinfo(
                "Ready",
                f"Opened WhatsApp for {name}.\n"
                f"Drag the {len(selected_files)} selected files from the opened folder."
            )

    def open_smtp_login_window_multi(self, jobs):
        """
        Opens a popup to log in once and send emails to multiple clients.
        jobs: list of (name, recipient_email, contact_type, file_names, msg_body)
        """
        smtp_win = tk.Toplevel(self)
        smtp_win.title(f"Send Email to {len(jobs)} clients")
        smtp_win.geometry("500x450")

        tab_control = ttk.Notebook(smtp_win)
        tab_login = ttk.Frame(tab_control)
        tab_inst = ttk.Frame(tab_control)

        tab_control.add(tab_login, text='Login & Send (Multi)')
        tab_control.add(tab_inst, text='Instructions')
        tab_control.pack(expand=1, fill="both")

        # --- TAB 1: LOGIN ---
        lbl_info = tk.Label(
            tab_login,
            text=f"Login with Google App Password to send to {len(jobs)} clients",
            font=("Arial", 10, "bold")
        )
        lbl_info.pack(pady=10)

        frame_email = tk.Frame(tab_login)
        frame_email.pack(pady=5, fill='x', padx=20)
        tk.Label(frame_email, text="Your Email:").pack(anchor='w')
        entry_sender = tk.Entry(frame_email)
        entry_sender.pack(fill='x')

        frame_pass = tk.Frame(tab_login)
        frame_pass.pack(pady=5, fill='x', padx=20)
        tk.Label(frame_pass, text="App Password:").pack(anchor='w')
        entry_pass = tk.Entry(frame_pass, show="*")
        entry_pass.pack(fill='x')

        def on_send_click():
            user = entry_sender.get().strip()
            password = entry_pass.get().strip()

            if not user or not password:
                tk.messagebox.showerror(
                    "Error",
                    "Email and Password are required.",
                    parent=smtp_win
                )
                return

            failures = []
            for name, recipient_email, _ctype, file_names, msg_body in jobs:
                ok = self.perform_smtp_send(
                    user,
                    password,
                    recipient_email,
                    "Portfolio Analysis Report",
                    msg_body,
                    file_names
                )
                if not ok:
                    failures.append(name)

            if failures:
                tk.messagebox.showwarning(
                    "Partial Success",
                    "Email failed for:\n" + "\n".join(failures),
                    parent=smtp_win
                )
            else:
                tk.messagebox.showinfo(
                    "Success",
                    f"Email sent successfully to {len(jobs)} clients!",
                    parent=smtp_win
                )
                smtp_win.destroy()

        btn_send = tk.Button(
            tab_login,
            text="Log In & Send to All",
            bg="#4CAF50",
            fg="white",
            command=on_send_click
        )
        btn_send.pack(pady=20, ipadx=10)

        # --- TAB 2: INSTRUCTIONS (reuse your existing text) ---
        inst_text = (
            "HOW TO GENERATE AN APP PASSWORD (GMAIL):\n\n"
            "1. Go to your Google Account Settings.\n"
            "2. Select the 'Security' tab.\n"
            "3. Under 'How you sign in to Google', enable '2-Step Verification'.\n"
            "4. Once enabled, search for 'App Passwords' in the search bar at the top.\n"
            "5. Create a new App Password:\n"
            "   - App name: 'MF Tracker' (or any name).\n"
            "   - Click Create.\n"
            "6. Copy the 16-character password provided.\n"
            "7. Paste that password in the Login tab here."
        )

        
        
        lbl_inst = tk.Label(tab_inst, text=inst_text, justify="left", wraplength=450)
        lbl_inst.pack(pady=10, padx=10, anchor="nw")

        # Link Button
        def open_google_security():
            webbrowser.open("https://myaccount.google.com/security")

        btn_link = tk.Button(tab_inst, text="Open Google Security Settings", fg="blue", cursor="hand2", command=open_google_security)
        btn_link.pack(pady=5)


    def perform_smtp_send(self, sender_email, sender_pass, recipient_email, subject, body, file_names):
        """Technically sends the email with attachments."""
        try:
            # 1. Setup MIME
            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = recipient_email
            msg['Subject'] = subject
            
            msg.attach(MIMEText(body, 'plain'))

            # 2. Attach Files
            for filename in file_names:
                file_path = os.path.join(REPORT_DIR, filename) # Uses your global REPORT_DIR
                if os.path.exists(file_path):
                    with open(file_path, "rb") as f:
                        part = MIMEApplication(f.read(), Name=filename)
                    part['Content-Disposition'] = f'attachment; filename="{filename}"'
                    msg.attach(part)
                else:
                    print(f"File not found: {file_path}")

            # 3. Connect to Gmail SMTP Server
            # Note: For Outlook use 'smtp.office365.com', 587
            server = smtplib.SMTP('smtp.gmail.com', 587)
            server.starttls() # Secure the connection
            server.login(sender_email, sender_pass)
            server.send_message(msg)
            server.quit()
            
            # log success
            self.send_log.append({
                "client": recipient_email,
                "files": list(file_names),
                "status": "Success",
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })

            
            return True

        except smtplib.SMTPAuthenticationError:
            tk.messagebox.showerror("Login Failed", "Invalid Email or App Password.\nCheck the Instructions tab.")
            self.send_log.append({
                "client": recipient_email,
                "files": list(file_names),
                "status": "Auth Failed",
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })

            return False
        except Exception as e:
            tk.messagebox.showerror("Sending Failed", f"An error occurred:\n{str(e)}")
            self.send_log.append({
                    "client": recipient_email,
                    "files": list(file_names),
                    "status": f"Error: {str(e)}",
                    "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })


            return False     
        
    def show_send_log(self):
        win = tk.Toplevel(self)
        win.title("Email Send Log")
        win.geometry("600x400")

        text = tk.Text(win, wrap="none")
        text.pack(fill="both", expand=True)

        for entry in self.send_log:
            line = (
                f"{entry['time']} | {entry['status']} | {entry['client']}\n"
                f"Files: {', '.join(entry['files'])}\n"
                "----------------------------------------------\n"
            )
            text.insert("end", line)
        
        
        
    def calculate_redemption(self, df, amount, months_back, config=None):
        if df is None or df.empty: return None

        # Defaults if config missing (Fallback)
        if not config:
            config = {"exit_load_perc": 1.0, "exit_load_days": 365, "stcg": 20.0, "ltcg": 12.5}

        df = df.sort_values(by='Date', ascending=True)
        current_date = df['Date'].iloc[-1]
        current_nav = df['NAV'].iloc[-1]
        
        # Determine Start Date
        target_date = current_date - pd.DateOffset(months=months_back)
        past_data = df[df['Date'] <= target_date]
        
        if past_data.empty:
            start_row = df.iloc[0] # Take oldest available
        else:
            start_row = past_data.iloc[-1] # Take closest to target

        start_nav = start_row['NAV']
        start_date = start_row['Date']
        
        # 1. Stamp Duty (Fixed 0.005%)
        stamp_duty = amount * 0.00005
        invested_amount_net = amount - stamp_duty
        
        # Units
        units = invested_amount_net / start_nav
        
        # Gross
        gross_value = units * current_nav
        
        # 2. Exit Load (Dynamic)
        days_held = (current_date - start_date).days
        exit_load = 0.0
        
        # Apply user defined rule
        if days_held < config['exit_load_days']:
            exit_load = gross_value * (config['exit_load_perc'] / 100.0)
            
        val_after_load = gross_value - exit_load
        gross_profit = val_after_load - amount
        
        # 3. Tax (Dynamic)
        tax = 0.0
        tax_label = "None"
        
        if gross_profit > 0:
            if days_held < 365:
                # STCG
                tax = gross_profit * (config['stcg'] / 100.0)
                tax_label = f"STCG {config['stcg']}%"
            else:
                # LTCG
                # Note: We assume 1.25L exemption is usually for the whole portfolio.
                # Since this is a single fund calc, we calculate raw LTCG on profit for accuracy of this specific transaction cost.
                taxable = gross_profit
                if taxable > 125000: # Threshold logic
                    tax = (taxable - 125000) * (config['ltcg'] / 100.0)
                    tax_label = f"LTCG {config['ltcg']}% (>1.25L)"
                else:
                    tax = 0
                    tax_label = "LTCG (Below Limit)"

        net_val = val_after_load - tax
        
        return {
            "buy_date": start_date.strftime("%d-%b-%Y"),
            "curr_date": current_date.strftime("%d-%b-%Y"),
            "days_held": days_held,
            "buy_nav": start_nav,
            "curr_nav": current_nav,
            "units": units,
            "gross_val": gross_value,
            "exit_load": exit_load,
            "tax": tax,
            "tax_label": tax_label,
            "net_val": net_val,
            "profit": net_val - amount,
            "abs_return": ((net_val - amount) / amount) * 100
        }

    def analyze_fund(self, slug):
        sheet_name = slug[:30]
        try:
            df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name)
        except:
            return None
            
        df['Date'] = pd.to_datetime(df['Date'])
        df = df.sort_values(by='Date', ascending=True)
        
        # Basic Stats
        current_nav = df['NAV'].iloc[-1]
        current_date = df['Date'].iloc[-1]
        
        # --- Deep Analysis Logic ---
        # Get last 1 year data (or max available)
        one_year_ago = current_date - pd.DateOffset(days=365)
        df_1y = df[df['Date'] >= one_year_ago].copy()
        
        if df_1y.empty:
             df_1y = df.copy() # Fallback

        year_high = df_1y['NAV'].max()
        year_low = df_1y['NAV'].min()
        avg_nav = df_1y['NAV'].mean()
        
        # 1. Dip Calculation
        dip_perc = ((year_high - current_nav) / year_high) * 100
        
        # 2. Stability/Spike Check
        # We check how many days the NAV was within 2% of the Year High
        days_near_high = df_1y[df_1y['NAV'] >= (year_high * 0.98)].shape[0]
        total_days = df_1y.shape[0]
        high_concentration = (days_near_high / total_days) * 100
        
        # 3. Growth Consistency
        # Compare Current NAV to the Median NAV of the year
        median_nav = df_1y['NAV'].median()
        deviation_from_median = ((current_nav - median_nav) / median_nav) * 100

        # --- Verdict Generation ---
        verdict = "HOLD"
        color = "orange"
        msg = ""

        # Trend Logic
        df['SMA_200'] = df['NAV'].rolling(window=200).mean()
        sma_200 = df['SMA_200'].iloc[-1] if not pd.isna(df['SMA_200'].iloc[-1]) else avg_nav

        if current_nav > sma_200:
            # UPTREND SCENARIOS
            if dip_perc > 5.0:
                verdict = "STRONG BUY (DIP)"
                color = "green"
                msg = f"Fund is in Uptrend but corrected {dip_perc:.1f}% from High. Good entry point."
            elif deviation_from_median > 15 and high_concentration < 5:
                # Price is high, but it rarely stays here (Spike)
                verdict = "WAIT / RISKY"
                color = "#E04F5F" # Red
                msg = f"Current NAV {current_nav} is a spike (High volatility). It averages ~{median_nav:.0f}. Risk of correction."
            elif dip_perc < 2.0:
                # Near All time high
                if high_concentration > 20:
                     verdict = "BUY (MOMENTUM)"
                     color = "#90EE90" # Light Green
                     msg = "Trading at Highs, but shows consistency. Strong momentum."
                else:
                     verdict = "SIP ONLY"
                     color = "orange"
                     msg = "Near All Time High. Do not Lumpsum. Wait for dip."
            else:
                verdict = "BUY"
                color = "#90EE90"
                msg = "Healthy uptrend with minor correction."
        else:
            verdict = "CAUTION"
            color = "red"
            msg = "Below 200 SMA. Trend is negative."

        # Run a default simulation for the user overview (e.g., 5000 lumpsum 6 months ago)
        # 6 Months simulation
        sim_6m = self.calculate_redemption(df, 5000, 6)
        
        if sim_6m:
            net_profit = sim_6m['profit']
            msg += f"\n\nSimulation (6 Mo, 5k): Invested 5000 -> Net In-Hand: {sim_6m['net_val']:.0f}. " \
                   f"Profit: {net_profit:.0f} (After Exit Load & Tax)."

        return {
            "name": slug,
            "date": current_date.strftime("%d-%m-%Y"),
            "nav": current_nav,
            "sma200": sma_200,
            "verdict": verdict,
            "message": msg,
            "color": color,
            "df": df,
            "stats": {
                "high": year_high,
                "low": year_low,
                "median": median_nav
            }
        }    

    def run_calculator(self):
        # 1. Clear previous results
        for widget in self.res_frame_calc.winfo_children():
            widget.destroy()
            
        selected_name = self.calc_fund_combo.get()
        if not selected_name or selected_name == "Analyze First":
            return

        # 2. Fetch User Inputs safely
        try:
            amount = float(self.entry_amount.get())
            months_short = float(self.entry_time_short.get())
            months_long = float(self.entry_time_long.get())
            
            # Rules
            exit_load_perc = float(self.entry_exit_load.get())
            exit_load_days = int(self.entry_exit_days.get())
            stcg_rate = float(self.entry_stcg.get())
            ltcg_rate = float(self.entry_ltcg.get())
        except ValueError:
            ctk.CTkLabel(self.res_frame_calc, text="Error: Please enter valid numbers in all fields.", text_color="red").pack()
            return

        # 3. Get Data
        fund_data = next((item for item in self.current_analysis_results if item["name"] == selected_name), None)
        if not fund_data: return
        df = fund_data['df']
        
        # 4. Prepare Config Object
        config = {
            "exit_load_perc": exit_load_perc,
            "exit_load_days": exit_load_days,
            "stcg": stcg_rate,
            "ltcg": ltcg_rate
        }
        
        # 5. Calculate Scenarios
        res_short = self.calculate_redemption(df, amount, months_short, config)
        res_long = self.calculate_redemption(df, amount, months_long, config)
        
        # 6. Display Side-by-Side
        self.create_calc_card(self.res_frame_calc, f"Scenario 1: {months_short} Months Ago", res_short, 0, 0)
        self.create_calc_card(self.res_frame_calc, f"Scenario 2: {months_long} Months Ago", res_long, 0, 1)

    def create_calc_card(self, parent, title, res, r, c):
        frame = ctk.CTkFrame(parent, border_width=2, border_color="#3B8ED0")
        frame.grid(row=r, column=c, padx=10, pady=10, sticky="nsew")
        
        ctk.CTkLabel(frame, text=title, font=("Arial", 16, "bold"), text_color="#3B8ED0").pack(pady=(10,5))
        
        if not res:
            ctk.CTkLabel(frame, text="Not enough historical data").pack(pady=20)
            return

        # Dynamic Text
        txt_dates = f"Buy Date: {res['buy_date']}\nSell Date: {res['curr_date']}\nDays Held: {res['days_held']}"
        ctk.CTkLabel(frame, text=txt_dates, font=("Arial", 11), text_color="gray").pack(pady=2)
        
        # Separator
        ctk.CTkFrame(frame, height=2, fg_color="gray").pack(fill="x", padx=20, pady=5)

        txt_details = (
            f"Buy NAV: {res['buy_nav']:.2f}  |  Curr NAV: {res['curr_nav']:.2f}\n"
            f"Units: {res['units']:.3f}\n\n"
            f"Gross Value:  ₹ {res['gross_val']:,.2f}\n"
            f"Exit Load:   - ₹ {res['exit_load']:,.2f}\n"
            f"Tax ({res['tax_label']}):   - ₹ {res['tax']:,.2f}"
        )
        
        ctk.CTkLabel(frame, text=txt_details, justify="left", font=("Consolas", 13)).pack(padx=10, pady=5)
        
        # Final Result
        total_color = "green" if res['profit'] > 0 else "red"
        
        ctk.CTkFrame(frame, height=2, fg_color="gray").pack(fill="x", padx=20, pady=5)
        
        ctk.CTkLabel(frame, text="Net In-Hand", font=("Arial", 12)).pack()
        ctk.CTkLabel(frame, text=f"₹ {res['net_val']:,.0f}", font=("Arial", 22, "bold"), text_color=total_color).pack()
        
        ctk.CTkLabel(frame, text=f"Profit: ₹ {res['profit']:,.0f} ({res['abs_return']:.2f}%)", 
                     text_color=total_color, font=("Arial", 14, "bold")).pack(pady=(0, 15))
        
    

    def load_fund_list(self):
        for w in self.scroll_frame.winfo_children(): w.destroy()
        self.checkboxes = {}
        
        df = self.manager.get_master_data()
        if df.empty: return

        for index, row in df.iterrows():
            name = row['Fund Name']
            slug = row['Slug']
            try:
                latest = pd.to_datetime(row['Latest Date']).strftime('%Y-%m-%d')
                oldest = pd.to_datetime(row['Oldest Date']).strftime('%Y-%m-%d')
            except: 
                latest = "Unknown"
                oldest = "Unknown"
                
                            
            display_text = f"{name}\n[Data: {oldest} to {latest}]"
            
            var = ctk.BooleanVar()
            container = ctk.CTkFrame(self.scroll_frame, fg_color="transparent")
            container.pack(fill="x", pady=2)
            
            # Added command to update master checkbox on click
            chk = ctk.CTkCheckBox(container, text=display_text, variable=var, command=self.check_master_state)
            chk.pack(anchor="w", padx=5, pady=5)
            self.checkboxes[slug] = var
        
        # Initial check
        self.check_master_state()

    def toggle_all(self):
        state = self.select_all_var.get()
        for var in self.checkboxes.values(): var.set(state)

    def check_master_state(self):
        """If all children are checked, check master. Else uncheck master."""
        if not self.checkboxes:
            return
        
        all_checked = all(var.get() for var in self.checkboxes.values())
        self.select_all_var.set(all_checked)

    def add_fund_ui(self):
        # 1. Get Inputs
        raw_input = self.entry_fund.get().strip()
        try:
            years = int(self.entry_years.get())
        except:
            messagebox.showerror("Error", "Years must be a number")
            return
        
        # 2. Build target set
        target_names = set()

        # A) Add typed input (supports multiple comma-separated names)
        if raw_input:
            for part in raw_input.split(","):
                name = part.strip()
                if name:
                    target_names.add(name)

        # B) Add checkbox selections
        for slug, var in self.checkboxes.items():
            if var.get():
                target_names.add(slug)

        # print("Targets:", target_names)

        # Validation
        if not target_names:
            messagebox.showwarning("Input Error", "Enter names OR select funds from the list.")
            return

        # 3. Process asynchronously
        self.btn_add.configure(state="disabled", text="Processing Batch...")

        def task():
            logs = []
            for name in target_names:
                success, msg = self.manager.add_or_extend_fund(name, years)
                logs.append(f"{name}: {msg}")

            final_msg = (
                f"Processed {len(target_names)} funds.\n" +
                "\n".join(logs[:5]) +
                ("\n...and others." if len(logs) > 5 else "")
            )

            self.after(0, lambda: self.finish_action(final_msg, self.btn_add, "Add / Extend History"))

        threading.Thread(target=task).start()


    def update_selected_ui(self):
        selected = [slug for slug, var in self.checkboxes.items() if var.get()]
        if not selected: return
        self.btn_update.configure(state="disabled", text="Updating...")
        
        def task():
            c = 0
            for slug in selected:
                master = self.manager.get_master_data()
                raw_name = master.loc[master['Slug'] == slug, 'Fund Name'].values[0]
                self.manager.add_or_extend_fund(raw_name, years_back=0)
                c+=1
            self.after(0, lambda: self.finish_action(f"Updated {c} funds.", self.btn_update, "Update Selected (Daily)"))
        threading.Thread(target=task).start()

    def finish_action(self, msg, btn, original_text):
        btn.configure(state="normal", text=original_text)
        messagebox.showinfo("Report", msg)
        self.load_fund_list()

    def analyze_ui(self):
        selected = [slug for slug, var in self.checkboxes.items() if var.get()]
        if not selected:
            messagebox.showwarning("Warning", "Please select at least one fund.")
            return
        
        self.tab_view.set("Analysis Report")
        for w in self.analysis_scroll.winfo_children(): w.destroy()
        self.analysis_checkboxes = {}
        self.current_analysis_results = []
        
        for slug in selected:
            res = self.analyze_fund(slug)
            if res:
                self.create_analysis_card(res)
                self.current_analysis_results.append(res)
            fund_names = [x['name'] for x in self.current_analysis_results]
            print("Analyzed Funds:", fund_names)
            self.calc_fund_combo.configure(values=fund_names)
            print("Calc Combo Values:", self.calc_fund_combo.cget("values"))
            if fund_names: 
                self.calc_fund_combo.set(fund_names[0])
                print("Calc Combo Set To:", self.calc_fund_combo.get())
    

    def create_analysis_card(self, res):
        card = ctk.CTkFrame(self.analysis_scroll, fg_color="gray25")
        card.pack(fill="x", pady=5, padx=5)
        
        msg_var = ctk.BooleanVar(value=True)
        self.analysis_checkboxes[res['name']] = msg_var
        
        chk = ctk.CTkCheckBox(card, text="", variable=msg_var, width=24)
        chk.pack(side="left", padx=10)
        
        info_frame = ctk.CTkFrame(card, fg_color="transparent")
        info_frame.pack(side="left", padx=10, fill="x", expand=True)
        
        ctk.CTkLabel(info_frame, text=res['name'], font=("Arial", 14, "bold")).pack(anchor="w")
        ctk.CTkLabel(info_frame, text=f"NAV: {res['nav']:.2f} | {res['message']}", text_color="silver").pack(anchor="w")
        
        verdict_lbl = ctk.CTkLabel(card, text=res['verdict'], text_color=res['color'], font=("Arial", 14, "bold"), width=120)
        verdict_lbl.pack(side="left", padx=10)
        
        btn = ctk.CTkButton(card, text="View Graph", width=100, command=lambda r=res: self.open_graph_window(r))
        btn.pack(side="right", padx=10, pady=10)
        
        # NEW: PDF Button for this specific fund
        ctk.CTkButton(card, text="Save PDF", width=80, height=25, fg_color="#555555",
                        command=lambda r=res: self.export_single_pdf(r)).pack(side="left")
        
        
    # --- PDF GENERATION LOGIC ---

    def create_chart_image(self, df):
        """Generates a Matplotlib chart in-memory for the PDF"""
        plt.close('all') # Clean up previous figures
        fig, ax = plt.subplots(figsize=(7, 3.5), dpi=100)
        
        # Plot last 2 years or max available
        df_plot = df.tail(365*2)
        
        ax.plot(df_plot['Date'], df_plot['NAV'], label='NAV', color='#4A90E2')
        if len(df_plot) > 200:
            ax.plot(df_plot['Date'], df_plot['SMA_200'], label='200 SMA', color='orange', linestyle='--')
            
        ax.set_title("Performance Trend (Last 2 Years)")
        ax.legend()
        ax.grid(True, alpha=0.3)
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %y'))
        
        img_buf = io.BytesIO()
        plt.tight_layout()
        plt.savefig(img_buf, format='png')
        img_buf.seek(0)
        plt.close(fig)
        return img_buf

    def build_pdf_report(self, filename, data_list):
        """Core function that builds the PDF using ReportLab"""
        doc = SimpleDocTemplate(filename, pagesize=A4)
        styles = getSampleStyleSheet()
        story = []

        # Custom Style
        title_style = ParagraphStyle('Title', parent=styles['Heading1'], fontSize=18, spaceAfter=12)
        sub_style = ParagraphStyle('Sub', parent=styles['Normal'], fontSize=12, spaceAfter=6, textColor=colors.gray)
        msg_style = ParagraphStyle('Msg', parent=styles['Normal'], fontSize=11, leading=14, spaceAfter=12)

        for i, res in enumerate(data_list):
            # 1. Header (Name)
            story.append(Paragraph(f"Analysis Report: {res['name']}", title_style))
            story.append(Paragraph(f"Date: {res['date']}", sub_style))
            
            # 2. Verdict Section
            # Map hex colors to ReportLab colors roughly, or use black/red
            v_color = colors.green if "BUY" in res['verdict'] else (colors.red if "CAUTION" in res['verdict'] else colors.orange)
            
            verdict_text = f"<b>VERDICT: <font color={v_color}>{res['verdict']}</font></b>"
            story.append(Paragraph(verdict_text, styles['Heading2']))
            
            # 3. Stats Table
            data = [
                ["Current NAV", "200 SMA", "Year High", "Median NAV"],
                [f"{res['nav']:.2f}", f"{res['sma200']:.2f}", f"{res.get('stats',{}).get('high',0):.2f}", f"{res.get('stats',{}).get('median',0):.2f}"]
            ]
            t = Table(data, colWidths=[1.5*inch]*4)
            t.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
                ('TEXTCOLOR', (0,0), (-1,0), colors.black),
                ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                ('GRID', (0,0), (-1,-1), 1, colors.black),
                ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
            ]))
            story.append(t)
            story.append(Spacer(1, 12))

            # 4. Message / Analysis
            story.append(Paragraph("<b>Analysis Summary:</b>", styles['Heading3']))
            story.append(Paragraph(res['message'], msg_style))
            story.append(Spacer(1, 12))

            # 5. Chart
            img_buf = self.create_chart_image(res['df'])
            img = RLImage(img_buf, width=6*inch, height=3*inch)
            story.append(img)
            story.append(Spacer(1, 20))
            
            # Page Break if not the last item
            if i < len(data_list) - 1:
                story.append(PageBreak())

        try:
            doc.build(story)
            return True
        except Exception as e:
            print(f"Error building PDF: {e}")
            return False

    def export_single_pdf(self, res):
        """Export one specific fund"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf", 
            filetypes=[("PDF Files", "*.pdf")],
            initialfile=f"{res['name']}_Report.pdf",
            initialdir=REPORT_DIR
        )
        if filename:
            success = self.build_pdf_report(filename, [res])
            if success:
                tk.messagebox.showinfo("Success", "PDF Report saved successfully.")

    def export_all_pdf(self):
        """Export all currently analyzed funds into one merged PDF"""
        if not self.current_analysis_results:
            tk.messagebox.showwarning("No Data", "Please analyze funds first.")
            return

        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf", 
            filetypes=[("PDF Files", "*.pdf")],
            initialfile="Portfolio_Deep_Analysis.pdf",
            initialdir=REPORT_DIR
        )
        if filename:
            success = self.build_pdf_report(filename, self.current_analysis_results)
            if success:
                tk.messagebox.showinfo("Success", "Consolidated PDF Report saved successfully.")    
        

    def open_graph_window(self, res):
        top = ctk.CTkToplevel(self)
        top.title(f"Deep Dive: {res['name']}")
        top.geometry("1000x700")
        top.attributes('-topmost', True)
        
        # 1. Header Info
        head = ctk.CTkFrame(top, fg_color=res['color'])
        head.pack(fill="x", padx=10, pady=10)
        
        ctk.CTkLabel(head, text=f"{res['verdict']}", 
                     font=("Arial", 20, "bold"), text_color="black" if res['color'] in ["green", "#90EE90", "orange"] else "white").pack(pady=(10,0))
        
        ctk.CTkLabel(head, text=res['message'], 
                     font=("Arial", 12), text_color="black" if res['color'] in ["green", "#90EE90", "orange"] else "white").pack(pady=(0,10))

        # 2. Control Frame (Dropdown)
        ctrl_frame = ctk.CTkFrame(top)
        ctrl_frame.pack(fill="x", padx=10)
        
        # Determine available years in DB
        df = res['df']
        total_days = df.shape[0]
        years_available = total_days // 365
        
        options = ["6 Months", "1 Year"]
        if years_available >= 2: options.append("2 Years")
        if years_available >= 3: options.append("3 Years")
        if years_available >= 5: options.append("5 Years")
        options.append("Max")
        
        ctk.CTkLabel(ctrl_frame, text="Select Timeframe:").pack(side="left", padx=10)
        combo_time = ctk.CTkComboBox(ctrl_frame, values=options, command=lambda val: update_chart(val))
        combo_time.pack(side="left", padx=10, pady=5)
        combo_time.set("1 Year" if "1 Year" in options else "Max")

        # 3. Chart Area
        chart_frame = ctk.CTkFrame(top)
        chart_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        fig, ax = plt.subplots(figsize=(8, 4), dpi=100)
        canvas = FigureCanvasTkAgg(fig, master=chart_frame)
        canvas.get_tk_widget().pack(fill="both", expand=True)

        def update_chart(selection):
            ax.clear()
            
            # Slice Data based on selection
            days_map = {
                "6 Months": 180, "1 Year": 365, "2 Years": 730, 
                "3 Years": 1095, "5 Years": 1825, "Max": 99999
            }
            limit = days_map.get(selection, 365)
            
            df_plot = df.tail(limit)
            
            # Plot NAV
            ax.plot(df_plot['Date'], df_plot['NAV'], label='NAV', color='#4A90E2', linewidth=2)
            
            # Plot SMA if enough data in the slice
            if len(df_plot) > 200:
                ax.plot(df_plot['Date'], df_plot['SMA_200'], label='200 DMA', color='orange', linestyle='--', alpha=0.8)
            
            # Highlight Highs
            max_val = df_plot['NAV'].max()
            ax.axhline(max_val, color='green', linestyle=':', alpha=0.5, label=f"High: {max_val:.2f}")

            ax.set_title(f"Trend - {selection}")
            ax.legend(loc='upper left')
            ax.grid(True, alpha=0.3)
            
            # Format Date
            if limit < 300:
                ax.xaxis.set_major_formatter(mdates.DateFormatter('%b'))
            else:
                ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %y'))
            
            fig.autofmt_xdate()
            canvas.draw()

        # Initial Draw
        update_chart(combo_time.get())
        
if __name__ == "__main__":
    app = App()
    app.mainloop()