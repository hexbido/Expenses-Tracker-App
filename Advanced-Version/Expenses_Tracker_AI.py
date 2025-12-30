import customtkinter as ctk
from tkinter import messagebox, filedialog
from datetime import date, datetime
from tkcalendar import DateEntry
import json
import os
import requests
import csv
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import threading

# --------------------------------[ Configuration & Constants ]-----------------------------------

# User Data & API Key & Base URL (From ExchangeRate-API)
# Go To The Website (ExchangeRateAPI.Com) And Sign Up To Get Your Key
# Note: Ensure Your Key Is Placed Inside The Quotes

API_KEY = "PUT_YOUR_API_HERE"
BASE_URL = "https://v6.exchangerate-api.com/v6"
DATA_FILE = "expenses_data.json"
SETTINGS_FILE = "user_settings.json"

# --------------------------------[ Backend Logic Manager ]-----------------------------------

# Backend Manager Class
class ExpenseManager:
    def __init__(self):
        self.expenses = []
        self.rates_cache = {}
        self.settings = {
            "table_currency": "USD",
            "summary_currency": "USD",
            "theme_mode": "Dark",
            "budget_limit": 0,
            "keyboard_control": True,
            "auto_clear": True,
            "confirm_delete": True
        }
        self.load_data()
        self.load_settings()

    # Load data from JSON file
    def load_data(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, 'r') as f:
                    self.expenses = json.load(f)
            except:
                self.expenses = []
        else:
            self.expenses = []

    # Save data to JSON file
    def save_data(self):
        try:
            with open(DATA_FILE, 'w') as f:
                json.dump(self.expenses, f, indent=4)
        except Exception as e:
            messagebox.showerror("Error", f"Failed To Save: {e}")

    # Load user settings from file
    def load_settings(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, 'r') as f:
                    self.settings = json.load(f)
                keys = {
                    "table_currency": "USD", "summary_currency": "USD",
                    "theme_mode": "Dark", "budget_limit": 0,
                    "keyboard_control": True, "auto_clear": True, "confirm_delete": True
                }
                for key, default in keys.items():
                    if key not in self.settings:
                        self.settings[key] = default
            except:
                self.settings = keys
        else:
            self.save_settings()

    # Save user settings to file
    def save_settings(self):
        try:
            with open(SETTINGS_FILE, 'w') as f:
                json.dump(self.settings, f, indent=4)
        except Exception as e:
            messagebox.showerror("Error", f"Failed To Save Settings: {e}")

    # Convert currency using API with caching
    def convert_currency(self, amount, from_curr, to_curr):
        if from_curr == to_curr:
            return float(amount)
        
        cache_key = f"{from_curr}_{to_curr}"
        if cache_key in self.rates_cache:
            return round(float(amount) * self.rates_cache[cache_key], 2)
        
        try:
            response = requests.get(f"{BASE_URL}/{API_KEY}/pair/{from_curr}/{to_curr}", timeout=1.5)
            data = response.json()
            if data["result"] == "success":
                rate = data["conversion_rate"]
                self.rates_cache[cache_key] = rate
                return round(float(amount) * rate, 2)
        except:
            pass
        return float(amount)

    # Add new expense to list
    def add_expense(self, data):
        self.expenses.append(data)
        self.save_data()

    # Delete expense by index
    def delete_expense(self, idx):
        if 0 <= idx < len(self.expenses):
            self.expenses.pop(idx)
            self.save_data()

    # Reset all expenses data
    def reset_all_data(self):
        self.expenses = []
        self.save_data()

    # Calculate total in summary currency
    def get_total_in_summary_currency(self):
        total = 0
        target = self.settings.get("summary_currency", "USD")
        for i in self.expenses:
            total += self.convert_currency(i['amount'], i['currency'], target)
        return round(total, 2)

    # Set table display currency
    def set_table_currency(self, curr):
        self.settings["table_currency"] = curr
        self.save_settings()

    # Set total summary currency
    def set_summary_currency(self, curr):
        self.settings["summary_currency"] = curr
        self.save_settings()

    # Getters for currencies
    def get_table_currency(self): return self.settings.get("table_currency", "USD")
    def get_summary_currency(self): return self.settings.get("summary_currency", "USD")
    
    # Theme settings
    def set_theme_mode(self, mode):
        self.settings["theme_mode"] = mode
        self.save_settings()

    def get_theme_mode(self): return self.settings.get("theme_mode", "Dark")

    # Budget settings
    def set_budget_limit(self, limit):
        self.settings["budget_limit"] = float(limit)
        self.save_settings()

    def get_budget_limit(self): return self.settings.get("budget_limit", 0)

    # Keyboard control settings
    def set_keyboard_control(self, enabled):
        self.settings["keyboard_control"] = enabled
        self.save_settings()
    def get_keyboard_control(self): return self.settings.get("keyboard_control", True)

    # Auto-clear settings
    def set_auto_clear(self, enabled):
        self.settings["auto_clear"] = enabled
        self.save_settings()
    def get_auto_clear(self): return self.settings.get("auto_clear", True)

    # Confirm delete settings
    def set_confirm_delete(self, enabled):
        self.settings["confirm_delete"] = enabled
        self.save_settings()
    def get_confirm_delete(self): return self.settings.get("confirm_delete", True)

    # Prepare data for category chart
    def get_spending_by_category(self):
        cats = defaultdict(float)
        base = self.get_summary_currency()
        for i in self.expenses:
            cats[i['category']] += self.convert_currency(i['amount'], i['currency'], base)
        return dict(cats)

    # Prepare data for trend chart
    def get_spending_over_time(self):
        dates = defaultdict(float)
        base = self.get_summary_currency()
        for i in self.expenses:
            dates[i['date']] += self.convert_currency(i['amount'], i['currency'], base)
        return sorted(dates.items())

    # Search expenses logic
    def search_expenses(self, query="", category=None, payment=None):
        filtered = self.expenses
        if query:
            q = query.lower()
            filtered = [e for e in filtered if q in str(e['amount']).lower() or q in e['currency'].lower() or 
                        q in e['category'].lower() or q in e['payment'].lower() or q in e['date'].lower()]
        if category and category != "All":
            filtered = [e for e in filtered if e['category'] == category]
        if payment and payment != "All":
            filtered = [e for e in filtered if e['payment'] == payment]
        return filtered

    # Export to Excel file
    def export_to_excel(self, filename):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Expenses Report"
        
        header_fill = PatternFill(start_color="00D26A", end_color="00D26A", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        
        headers = ["#", "Amount", "Currency", "Category", "Payment", "Date", f"Value ({self.get_table_currency()})"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        for i, exp in enumerate(self.expenses, 1):
            conv = self.convert_currency(exp['amount'], exp['currency'], self.get_table_currency())
            ws.cell(row=i+1, column=1, value=i)
            ws.cell(row=i+1, column=2, value=exp['amount'])
            ws.cell(row=i+1, column=3, value=exp['currency'])
            ws.cell(row=i+1, column=4, value=exp['category'])
            ws.cell(row=i+1, column=5, value=exp['payment'])
            ws.cell(row=i+1, column=6, value=exp['date'])
            ws.cell(row=i+1, column=7, value=conv)
        
        total_row = len(self.expenses) + 2
        ws.cell(row=total_row, column=6, value="TOTAL:").font = Font(bold=True)
        ws.cell(row=total_row, column=7, value=self.get_total_in_summary_currency()).font = Font(bold=True)
        
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 2
        
        wb.save(filename)

    # Export to CSV file
    def export_to_csv(self, filename):
        with open(filename, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Amount", "Currency", "Category", "Payment", "Date", f"Value ({self.get_table_currency()})"])
            for exp in self.expenses:
                conv = self.convert_currency(exp['amount'], exp['currency'], self.get_table_currency())
                writer.writerow([exp['amount'], exp['currency'], exp['category'], exp['payment'], exp['date'], conv])

    # Export to JSON file
    def export_to_json(self, filename):
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(self.expenses, f, indent=4, ensure_ascii=False)

    # Export to Text file
    def export_to_txt(self, filename):
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(f"EXPENSE REPORT - {date.today()}\n")
            f.write("="*60 + "\n")
            for i, exp in enumerate(self.expenses, 1):
                conv = self.convert_currency(exp['amount'], exp['currency'], self.get_table_currency())
                f.write(f"{i}. {exp['date']} | {exp['category']} | {exp['amount']} {exp['currency']} -> {conv} {self.get_table_currency()}\n")
            f.write("="*60 + "\n")
            f.write(f"TOTAL SPENT: {self.get_total_in_summary_currency()} {self.get_summary_currency()}\n")

    # Export to HTML file
    def export_to_html(self, filename):
        html = f"""
        <html>
        <head><style>
            table {{ width: 100%; border-collapse: collapse; font-family: Arial; }}
            th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
            th {{ background-color: #00d26a; color: white; }}
            tr:nth-child(even) {{ background-color: #f2f2f2; }}
        </style></head>
        <body>
            <h2>Expense Report</h2>
            <table>
                <tr>
                    <th>Date</th><th>Category</th><th>Payment</th><th>Amount</th><th>Value ({self.get_table_currency()})</th>
                </tr>
        """
        for exp in self.expenses:
            conv = self.convert_currency(exp['amount'], exp['currency'], self.get_table_currency())
            html += f"<tr><td>{exp['date']}</td><td>{exp['category']}</td><td>{exp['payment']}</td><td>{exp['amount']} {exp['currency']}</td><td>{conv}</td></tr>"
        
        html += f"""
            </table>
            <h3>Total: {self.get_total_in_summary_currency()} {self.get_summary_currency()}</h3>
        </body></html>
        """
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(html)

# --------------------------------[ Frontend UI Class ]-----------------------------------

# Frontend UI Class
class ExpenseTrackerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.manager = ExpenseManager()
        
        # Setup main window
        ctk.set_appearance_mode(self.manager.get_theme_mode())
        ctk.set_default_color_theme("green")
        
        self.title("Expense Tracker X - Bido Edition")
        self.geometry("1280x820")
        self.minsize(1200, 750)
        
        # Initialize UI colors
        self.update_theme_colors()
        
        # Load settings boolean variables
        self.kb_control_var = ctk.BooleanVar(value=self.manager.get_keyboard_control())
        self.auto_clear_var = ctk.BooleanVar(value=self.manager.get_auto_clear())
        self.confirm_delete_var = ctk.BooleanVar(value=self.manager.get_confirm_delete())

        # Main Grid Config
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        
        self.TITLE_FONT = ctk.CTkFont(family="Arial", size=24, weight="bold")
        self.HEADER_FONT = ctk.CTkFont(family="Arial", size=15, weight="bold")
        self.LABEL_FONT = ("Arial", 11, "bold")
        
        # Dropdown lists
        self.currencies = ["USD", "EGP", "SAR", "AED", "KWD", "QAR", "OMR", "BHD", "JOD", 
                           "EUR", "GBP", "JPY", "CNY", "CHF", "CAD", "AUD", "INR", "BRL", "Other"]
        
        self.symbols = {"USD": "$", "EGP": "LE", "SAR": "SR", "AED": "AED", "KWD": "KD",
                        "QAR": "QR", "OMR": "OMR", "BHD": "BD", "JOD": "JD", "EUR": "€",
                        "GBP": "£", "JPY": "¥", "CNY": "¥", "CHF": "CHF", "CAD": "C$",
                        "AUD": "A$", "INR": "₹", "BRL": "R$"}
        
        # Create UI components
        self.create_toolbar()
        self.create_input_panel()
        self.create_tabbed_view()
        self.create_summary_panel()
        
        self.custom_popup = None
        self.settings_popup = None
        self.filtered = None
        
        # Load initial data
        self.update_ledger_ui()
        self.update_summary_ui()
        self.update_analytics_ui()

    # Update color variables based on mode
    def update_theme_colors(self):
        mode = self.manager.get_theme_mode()
        if mode == "Dark":
            self.configure(fg_color="#181818")
            self.BG = "#232323"
            self.ENTRY = "#2a2a2a"
            self.HEADER = "#2d2d2d"
            self.ODD = "#252525"
            self.EVEN = "#1d1d1d"
            self.TXT = "#ffffff"
            self.SEC = "#9e9e9e"
            self.ACC = "#00d26a"
            self.BRD = "#353535"
            self.VAL_CLR = "#FFD700"
            self.SEP_CLR = "#555555"
        else:
            self.configure(fg_color="#f4f5f7")
            self.BG = "#ffffff"
            self.ENTRY = "#f7f8fa"
            self.HEADER = "#e7e9f0"
            self.ODD = "#f9fafb"
            self.EVEN = "#ffffff"
            self.TXT = "#1a1d2e"
            self.SEC = "#6b7280"
            self.ACC = "#00b359"
            self.BRD = "#dce0e8"
            self.VAL_CLR = "#e6b800"
            self.SEP_CLR = "#a0a0a0"

    # Create top toolbar
    def create_toolbar(self):
        tb = ctk.CTkFrame(self, fg_color="transparent", height=50) 
        tb.grid(row=0, column=0, sticky="ew", padx=40, pady=(5, 5)) 
        tb.grid_columnconfigure(0, weight=1)
        
        # Left Settings Icon with transparent background
        left_ctrl = ctk.CTkFrame(tb, fg_color="transparent")
        left_ctrl.place(relx=0.0, rely=0.5, anchor="w")
        
        self.settings_btn = ctk.CTkButton(left_ctrl, text="⚙", width=40, height=38, fg_color="transparent", 
                                          text_color=self.TXT, hover_color=self.HEADER, font=("Arial", 24),
                                          command=self.show_app_settings)
        self.settings_btn.pack(side="left")

        # Center Title
        ctk.CTkLabel(tb, text="Expense Tracker - By Bido", font=self.TITLE_FONT, text_color=self.TXT).pack()
        
        # Right Controls
        ctrl = ctk.CTkFrame(tb, fg_color="transparent")
        ctrl.place(relx=1.0, rely=0.5, anchor="e")
        
        icon = "☀" if self.manager.get_theme_mode() == "Dark" else "🌙"
        self.theme_btn = ctk.CTkButton(ctrl, text=icon, width=42, height=38, fg_color=self.BG, 
                                       text_color=self.TXT, hover_color=self.HEADER, font=("Arial", 16),
                                       command=self.toggle_theme)
        self.theme_btn.pack(side="left", padx=4)
        
        ctk.CTkButton(ctrl, text="Budget", width=85, height=38, fg_color=self.BG, text_color=self.TXT,
                             hover_color=self.HEADER, command=self.show_budget).pack(side="left", padx=4)
        
        ctk.CTkButton(ctrl, text="Export", width=85, height=38, fg_color=self.ACC, 
                             hover_color="#00b359", command=self.show_export_options).pack(side="left", padx=4)

    # Create expense input panel
    def create_input_panel(self):
        frm = ctk.CTkFrame(self, fg_color=self.BG, corner_radius=10)
        frm.grid(row=1, column=0, padx=40, pady=(12, 8), sticky="ew")
        
        title_container = ctk.CTkFrame(frm, fg_color="transparent")
        title_container.pack(fill="x", pady=(18, 12))
        ctk.CTkLabel(title_container, text="Input Panel", font=self.HEADER_FONT, text_color=self.TXT).pack()
        
        fields = ctk.CTkFrame(frm, fg_color="transparent")
        fields.pack(fill="x", padx=20, pady=(0, 16))
        
        for i in range(5):
            fields.grid_columnconfigure(i, weight=1, uniform="f")
        
        # Form fields
        self._lbl("AMOUNT", fields, 0)
        self.amt = self._ent(fields, 0, "0.00")
        
        self._lbl("CURRENCY", fields, 1)
        self.curr = self._cmb(fields, 1, self.currencies, self._on_curr)
        self.curr.set("EGP")
        
        self._lbl("CATEGORY", fields, 2)
        cats = ["Life Expenses", "Electricity", "Gas", "Rental", "Grocery", "Savings", "Education", "Charity", "Other"]
        self.cat = self._cmb(fields, 2, cats, self._on_cat)
        
        self._lbl("PAYMENT", fields, 3)
        pays = ["Cash", "Credit Card", "Paypal", "InstaPay", "E-Wallet", "Other"]
        self.pay = self._cmb(fields, 3, pays, self._on_pay)
        self.pay.set("Cash")
        
        self._lbl("DATE", fields, 4)
        self.dt = DateEntry(fields, width=14, background=self.BG, foreground=self.TXT, borderwidth=0,
                            headersbackground=self.HEADER, headersforeground=self.TXT,
                            selectbackground=self.ACC, date_pattern='yyyy-mm-dd', font=("Arial", 11))
        self.dt.grid(row=1, column=4, sticky="ew", padx=5, ipady=7)
        
        self.add_btn = ctk.CTkButton(frm, text="+ ADD EXPENSE", font=("Arial", 14, "bold"), command=self.add_exp,
                                     height=44, fg_color=self.ACC, hover_color="#00b359", corner_radius=8)
        self.add_btn.pack(fill="x", padx=20, pady=(5, 18))

        # Enter key shortcut
        self.bind('<Return>', lambda event: self.add_exp() if self.kb_control_var.get() else None)

    # --------------------------------[ Tabbed View (Ledger & Analytics) ]-----------------------------------

    # Create main tab view
    def create_tabbed_view(self):
        cont = ctk.CTkFrame(self, fg_color="transparent")
        cont.grid(row=2, column=0, padx=40, pady=5, sticky="nsew")
        
        cont.grid_rowconfigure(0, weight=0)
        cont.grid_rowconfigure(1, weight=0)
        cont.grid_rowconfigure(2, weight=1)
        cont.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(cont, text="Expenses History", font=self.HEADER_FONT, text_color=self.TXT).grid(row=0, column=0, pady=(0, 10))
        
        tab_container = ctk.CTkFrame(cont, fg_color="transparent", height=50)
        tab_container.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        tab_container.grid_columnconfigure(0, weight=1)
        
        tabs_inner = ctk.CTkFrame(tab_container, fg_color="transparent")
        tabs_inner.pack()
        
        self.tab1 = ctk.CTkButton(tabs_inner, text="DATA LEDGER", font=("Arial", 13, "bold"),
                                  fg_color=self.ACC, hover_color="#00b359", height=42, corner_radius=22, width=200,
                                  command=self.show_table)
        self.tab1.pack(side="left", padx=8)
        
        self.tab2 = ctk.CTkButton(tabs_inner, text="ANALYTICS", font=("Arial", 13, "bold"),
                                  fg_color="transparent", border_width=2, border_color=self.SEC, text_color=self.SEC,
                                  hover_color=self.HEADER, height=42, corner_radius=22, width=200,
                                  command=self.show_analytics)
        self.tab2.pack(side="left", padx=8)
        
        self.content = ctk.CTkFrame(cont, fg_color="transparent")
        self.content.grid(row=2, column=0, sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)
        
        self.create_ledger()
        self.create_analytics()
        self.show_table()

    # Setup uniform column weights
    def setup_column_weights(self, frame):
        # Fixed width columns
        frame.grid_columnconfigure(0, weight=0, minsize=50)
        frame.grid_columnconfigure(7, weight=0, minsize=110)
        # Uniform expanding columns
        for i in range(1, 7):
            frame.grid_columnconfigure(i, weight=1, uniform="data_group")

    # Create Ledger (Table) View
    def create_ledger(self):
        self.ledger = ctk.CTkFrame(self.content, fg_color="transparent")
        self.ledger.grid(row=0, column=0, sticky="nsew")
        self.ledger.grid_columnconfigure(0, weight=1)
        self.ledger.grid_rowconfigure(2, weight=1)
        
        hdr_container = ctk.CTkFrame(self.ledger, fg_color="transparent")
        hdr_container.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        hdr_container.grid_columnconfigure(0, weight=1)
        
        curr_frm = ctk.CTkFrame(hdr_container, fg_color="transparent")
        curr_frm.pack(side="right")
        
        ctk.CTkLabel(curr_frm, text="View Value In:", font=("Arial", 11), text_color=self.SEC).pack(side="left", padx=(0, 6))
        
        self.tbl_curr = ctk.CTkComboBox(curr_frm, values=self.currencies, fg_color=self.BG, button_color=self.ACC,
                                        border_width=1, border_color=self.BRD, width=85, height=32, font=("Arial", 11),
                                        command=self._on_tbl_curr)
        self.tbl_curr.set(self.manager.get_table_currency())
        self.tbl_curr.pack(side="left")
        
        srch = ctk.CTkFrame(self.ledger, fg_color=self.BG, corner_radius=8)
        srch.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        
        sr = ctk.CTkFrame(srch, fg_color="transparent")
        sr.pack(fill="x", padx=12, pady=10)
        
        self.srch = ctk.CTkEntry(sr, placeholder_text="Search Expenses...", fg_color=self.ENTRY, border_width=1, 
                                 border_color=self.BRD, height=36, font=("Arial", 11))
        self.srch.pack(side="left", fill="x", expand=True, padx=(0, 8))
        
        # Filters
        ctk.CTkFrame(sr, width=2, height=20, fg_color=self.BRD).pack(side="left", padx=5)
        self.fcat = ctk.CTkComboBox(sr, values=["All", "Life Expenses", "Electricity", "Gas", "Rental", "Grocery", 
                                                "Savings", "Education", "Charity", "Other"],
                                    fg_color=self.ENTRY, border_width=1, border_color=self.BRD, width=120, height=36)
        self.fcat.set("All")
        self.fcat.pack(side="left", padx=(8, 8))
        
        ctk.CTkFrame(sr, width=2, height=20, fg_color=self.BRD).pack(side="left", padx=5)
        self.fpay = ctk.CTkComboBox(sr, values=["All", "Cash", "Credit Card", "Paypal", "InstaPay", "E-Wallet", "Other"],
                                    fg_color=self.ENTRY, border_width=1, border_color=self.BRD, width=120, height=36)
        self.fpay.set("All")
        self.fpay.pack(side="left", padx=(8, 8))
        
        ctk.CTkFrame(sr, width=2, height=20, fg_color=self.BRD).pack(side="left", padx=5)
        ctk.CTkButton(sr, text="Filter", width=70, height=36, fg_color=self.ACC, command=self.apply_filter).pack(side="left", padx=(8, 4))
        ctk.CTkButton(sr, text="Clear", width=60, height=36, fg_color="transparent", border_width=1, 
                              border_color=self.SEC, text_color=self.TXT, command=self.clear_filter).pack(side="left")
        
        # Table Header
        tbl = ctk.CTkFrame(self.ledger, fg_color=self.BG, corner_radius=10)
        tbl.grid(row=2, column=0, sticky="nsew")
        tbl.grid_columnconfigure(0, weight=1)
        tbl.grid_rowconfigure(1, weight=1)
        
        hdr = ctk.CTkFrame(tbl, fg_color=self.HEADER, corner_radius=8, height=42)
        hdr.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        hdr.grid_propagate(False)
        
        self.setup_column_weights(hdr)
        
        hdrs = ["#", "Amount", "Currency", "Category", "Payment", "Date", "Value", "Actions"]
        for i, h in enumerate(hdrs):
            col_frame = ctk.CTkFrame(hdr, fg_color="transparent")
            col_frame.grid(row=0, column=i, sticky="nsew", padx=0)
            
            if i > 0:
                sep = ctk.CTkFrame(col_frame, width=2, fg_color=self.SEP_CLR, height=20) 
                sep.pack(side="left", fill="y", pady=10) 

            txt = h.upper() if h != "Value" else f"VALUE ({self.manager.get_table_currency()})"
            lbl = ctk.CTkLabel(col_frame, text=txt, font=self.LABEL_FONT, text_color=self.TXT)
            lbl.pack(side="left", fill="both", expand=True)

        self.scroll = ctk.CTkScrollableFrame(tbl, fg_color="transparent")
        self.scroll.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        self.scroll.grid_columnconfigure(0, weight=1)
        
        self.empty = ctk.CTkFrame(self.scroll, fg_color="transparent")
        self.empty.pack(expand=True, fill="both", pady=50)
        ctk.CTkLabel(self.empty, text="No Expenses Added Yet...", font=("Arial", 13), text_color=self.SEC).pack()

    # Create Analytics View
    def create_analytics(self):
        self.analytics = ctk.CTkFrame(self.content, fg_color="transparent")
        self.analytics.grid(row=0, column=0, sticky="nsew")
        self.analytics.grid_columnconfigure(0, weight=1)
        self.analytics.grid_columnconfigure(1, weight=1)
        self.analytics.grid_rowconfigure(0, weight=1)
        self.analytics.grid_rowconfigure(1, weight=1)
        
        self.donut = ctk.CTkFrame(self.analytics, fg_color=self.BG, corner_radius=10)
        self.donut.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))
        self.donut.grid_propagate(False)
        
        self.bar = ctk.CTkFrame(self.analytics, fg_color=self.BG, corner_radius=10)
        self.bar.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        self.bar.grid_propagate(False)
        
        self.line = ctk.CTkFrame(self.analytics, fg_color=self.BG, corner_radius=10)
        self.line.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=8)
        self.line.grid_propagate(False)
        
        self.analytics.grid_remove()

    # Create Summary Panel
    def create_summary_panel(self):
        outer = ctk.CTkFrame(self, fg_color="transparent")
        outer.grid(row=3, column=0, sticky="ew", padx=40, pady=(8, 25))
        outer.grid_columnconfigure(0, weight=1)
        
        ctk.CTkLabel(outer, text="Summary", font=self.HEADER_FONT, text_color=self.TXT).pack(pady=(0, 5))

        frm = ctk.CTkFrame(outer, fg_color=self.BG, height=80, corner_radius=10)
        frm.pack(fill="x")
        frm.grid_propagate(False)
        
        inner = ctk.CTkFrame(frm, fg_color="transparent")
        inner.pack(fill="both", expand=True, padx=30, pady=15)
        
        inner.grid_columnconfigure(0, weight=0) 
        inner.grid_columnconfigure(1, weight=1) 
        inner.grid_columnconfigure(2, weight=0) 
        
        left = ctk.CTkFrame(inner, fg_color="transparent")
        left.grid(row=0, column=0, sticky="w")
        
        ctk.CTkLabel(left, text="TOTAL SPENT", font=("Arial", 13, "bold"), text_color=self.SEC).pack(anchor="w")
        
        self.sum_curr = ctk.CTkComboBox(left, values=self.currencies, fg_color=self.BG, border_width=0,
                                        button_color=self.BG, button_hover_color=self.HEADER, text_color=self.ACC,
                                        width=80, font=("Arial", 14, "bold"), command=self._on_sum_curr)
        self.sum_curr.set(self.manager.get_summary_currency())
        self.sum_curr.pack(anchor="w", pady=(3, 0))
        
        right = ctk.CTkFrame(inner, fg_color="transparent")
        right.grid(row=0, column=2, sticky="e")
        
        self.total = ctk.CTkLabel(right, text="0.00", font=("Arial", 26, "bold"), text_color=self.TXT)
        self.total.pack(anchor="e")
        
        self.budget = ctk.CTkLabel(right, text="", font=("Arial", 13, "bold"))
        self.budget.pack(anchor="e")

    # --------------------------------[ Controller & Logic ]-----------------------------------

    # Switch to Table View
    def show_table(self):
        self.tab1.configure(fg_color=self.ACC, text_color="white", border_width=0)
        self.tab2.configure(fg_color="transparent", text_color=self.SEC, border_width=2)
        self.ledger.grid()
        self.analytics.grid_remove()

    # Switch to Analytics View
    def show_analytics(self):
        self.tab2.configure(fg_color=self.ACC, text_color="white", border_width=0)
        self.tab1.configure(fg_color="transparent", text_color=self.SEC, border_width=2)
        self.analytics.grid()
        self.ledger.grid_remove()
        self.update_analytics_ui()

    # Toggle Dark/Light Theme
    def toggle_theme(self):
        new = "Light" if self.manager.get_theme_mode() == "Dark" else "Dark"
        self.manager.set_theme_mode(new)
        ctk.set_appearance_mode(new)
        
        self.update_theme_colors()
        self.create_toolbar()
        self.create_input_panel()
        self.create_tabbed_view()
        self.create_summary_panel()
        self.update_ledger_ui()
        self.update_summary_ui()
        self.update_analytics_ui()

    # Show Budget Popup
    def show_budget(self):
        popup = ctk.CTkToplevel(self)
        popup.title("Budget Settings")
        popup.geometry("400x250")
        popup.resizable(False, False)
        popup.configure(fg_color=self.BG)
        popup.transient(self)
        
        ctk.CTkLabel(popup, text="Set Budget", font=("Arial", 15, "bold"), text_color=self.TXT).pack(pady=20)
        
        curr_b = self.manager.get_budget_limit()
        curr = self.manager.get_summary_currency()
        sym = self.symbols.get(curr, curr)
        
        ctk.CTkLabel(popup, text=f"Current: {curr_b} {sym}", font=("Arial", 12), text_color=self.SEC).pack(pady=5)
        
        ent = ctk.CTkEntry(popup, width=280, height=45, fg_color=self.ENTRY, border_width=1, border_color=self.BRD,
                           placeholder_text=f"Amount in {curr}", font=("Arial", 14))
        ent.pack(pady=15)
        ent.insert(0, str(curr_b) if curr_b > 0 else "")
        ent.focus()
        
        def save():
            try:
                lim = float(ent.get().strip())
                if lim < 0: raise ValueError
                self.manager.set_budget_limit(lim)
                self.update_summary_ui()
                messagebox.showinfo("Success", f"Budget Set To {lim} {sym}")
                popup.destroy()
            except:
                messagebox.showerror("Error", "Invalid Number.")
        
        # Enter Key Support (Fix Added)
        ent.bind('<Return>', lambda event: save())

        btns = ctk.CTkFrame(popup, fg_color="transparent")
        btns.pack(pady=20)
        ctk.CTkButton(btns, text="Save", width=120, command=save, fg_color=self.ACC).pack(side="left", padx=5)
        ctk.CTkButton(btns, text="Cancel", width=120, command=popup.destroy, fg_color="transparent", 
                      border_width=1, border_color=self.TXT, text_color=self.TXT).pack(side="left", padx=5)

    # Show Settings Popup with new features and layout
    def show_app_settings(self):
        if self.settings_popup is not None and self.settings_popup.winfo_exists():
            self.settings_popup.focus()
            return

        popup = ctk.CTkToplevel(self)
        popup.title("App Settings")
        popup.geometry("450x400")
        popup.resizable(False, False)
        popup.configure(fg_color=self.BG)
        popup.transient(self)
        self.settings_popup = popup
        
        ctk.CTkLabel(popup, text="Preferences", font=("Arial", 18, "bold"), text_color=self.TXT).pack(pady=(25, 20))
        
        # Helper to create switch rows
        def create_switch_row(parent, text, var, command):
            row = ctk.CTkFrame(parent, fg_color="transparent")
            row.pack(fill="x", pady=10, padx=25)
            ctk.CTkLabel(row, text=text, font=("Arial", 13), text_color=self.TXT).pack(side="left")
            ctk.CTkSwitch(row, text="", variable=var, command=command, progress_color=self.ACC, width=50).pack(side="right")

        # Keyboard Control
        create_switch_row(popup, "Enable Keyboard Shortcuts (Enter to Add)", self.kb_control_var, 
                          lambda: self.manager.set_keyboard_control(self.kb_control_var.get()))

        # Auto-Clear Fields
        create_switch_row(popup, "Auto-Clear Fields After Adding", self.auto_clear_var, 
                          lambda: self.manager.set_auto_clear(self.auto_clear_var.get()))

        # Confirm Deletion
        create_switch_row(popup, "Confirm Before Deleting Expense", self.confirm_delete_var, 
                          lambda: self.manager.set_confirm_delete(self.confirm_delete_var.get()))

        # Reset Data Button
        def reset_data():
            if messagebox.askyesno("DANGER ZONE", "Are you sure you want to DELETE ALL DATA? This cannot be undone."):
                self.manager.reset_all_data()
                self.update_ledger_ui()
                self.update_summary_ui()
                self.update_analytics_ui()
                messagebox.showinfo("Reset Complete", "All data has been cleared.")
                popup.destroy()

        ctk.CTkButton(popup, text="RESET ALL DATA", width=200, height=35, fg_color="#d32f2f", hover_color="#b71c1c",
                      font=("Arial", 12, "bold"), command=reset_data).pack(pady=(30, 10))

        ctk.CTkButton(popup, text="Close", width=120, command=popup.destroy, fg_color="transparent", 
                      border_width=1, border_color=self.TXT, text_color=self.TXT).pack(pady=10)

    # Show Export Options Popup
    def show_export_options(self):
        popup = ctk.CTkToplevel(self)
        popup.title("Export Data")
        popup.geometry("350x350")
        popup.resizable(False, False)
        popup.configure(fg_color=self.BG)
        popup.transient(self)
        
        ctk.CTkLabel(popup, text="Select Export Format", font=("Arial", 14, "bold"), text_color=self.TXT).pack(pady=20)
        
        def export(fmt):
            ext_map = {"excel": ".xlsx", "csv": ".csv", "json": ".json", "txt": ".txt", "html": ".html"}
            type_map = {"excel": ("Excel", "*.xlsx"), "csv": ("CSV", "*.csv"), "json": ("JSON", "*.json"), 
                        "txt": ("Text", "*.txt"), "html": ("HTML", "*.html")}
            ext = ext_map[fmt]
            ftype = type_map[fmt]
            
            fn = filedialog.asksaveasfilename(defaultextension=ext, filetypes=[ftype, ("All", "*.*")],
                                              initialfile=f"expenses_{datetime.now().strftime('%Y%m%d')}{ext}")
            if fn:
                try:
                    if fmt == "excel": self.manager.export_to_excel(fn)
                    elif fmt == "csv": self.manager.export_to_csv(fn)
                    elif fmt == "json": self.manager.export_to_json(fn)
                    elif fmt == "txt": self.manager.export_to_txt(fn)
                    elif fmt == "html": self.manager.export_to_html(fn)
                    messagebox.showinfo("Success", f"Exported To:\n{fn}")
                    popup.destroy()
                except Exception as e:
                    messagebox.showerror("Error", f"Export Failed: {e}")

        btns_data = [("Excel (.xlsx)", "excel", self.ACC), ("CSV (.csv)", "csv", self.ENTRY), 
                     ("JSON (.json)", "json", self.ENTRY), ("Text Report (.txt)", "txt", self.ENTRY),
                     ("Web Page (.html)", "html", self.ENTRY)]
        
        for txt, mode, col in btns_data:
            ctk.CTkButton(popup, text=txt, width=220, height=32, fg_color=col, text_color=self.TXT if col == self.ENTRY else "white",
                          border_width=1 if col == self.ENTRY else 0, border_color=self.BRD, hover_color=self.HEADER,
                          command=lambda m=mode: export(m)).pack(pady=4)

        ctk.CTkButton(popup, text="Cancel", width=220, height=30, fg_color="transparent", text_color=self.SEC,
                      command=popup.destroy).pack(pady=(15, 5))

    # Add Expense Logic
    def add_exp(self):
        self.add_btn.configure(state="disabled")
        
        amt_str = self.amt.get().strip()
        if not amt_str:
            messagebox.showerror("Error", "Enter Amount.")
            self.add_btn.configure(state="normal")
            return
        
        try:
            amt = float(amt_str)
            if amt <= 0: raise ValueError
        except:
            messagebox.showerror("Error", "Invalid Amount.")
            self.add_btn.configure(state="normal")
            return

        self.manager.add_expense({
            "amount": amt,
            "currency": self.curr.get(),
            "category": self.cat.get(),
            "payment": self.pay.get(),
            "date": self.dt.get_date().strftime("%Y-%m-%d")
        })

        self.update_ledger_ui()
        self.update_summary_ui()
        self.update_analytics_ui()
        
        if self.manager.get_auto_clear():
            self.clear_inputs()
            
        messagebox.showinfo("Success", "Expense Added!")
        self.add_btn.configure(state="normal")

    # Apply Filter Logic
    def apply_filter(self):
        self.filtered = self.manager.search_expenses(self.srch.get().strip(), 
                                                     self.fcat.get() if self.fcat.get() != "All" else None,
                                                     self.fpay.get() if self.fpay.get() != "All" else None)
        self.update_ledger_ui()

    # Clear Filters
    def clear_filter(self):
        self.srch.delete(0, 'end')
        self.fcat.set("All")
        self.fpay.set("All")
        self.filtered = None
        self.update_ledger_ui()

    # Update Table Data (Threaded)
    def update_ledger_ui(self):
        if not self.winfo_exists(): return

        for w in self.scroll.winfo_children():
            w.destroy()

        exps = self.filtered if self.filtered is not None else self.manager.expenses

        if not exps:
            empty = ctk.CTkFrame(self.scroll, fg_color="transparent")
            empty.pack(expand=True, fill="both", pady=50)
            msg = "No results" if self.filtered is not None else "No Expenses Added Yet..."
            ctk.CTkLabel(empty, text=msg, text_color=self.SEC, font=("Arial", 13)).pack()
            return
        
        dc = self.manager.get_table_currency()
        
        def load_rows():
            for i, item in enumerate(exps):
                conv = self.manager.convert_currency(item['amount'], item['currency'], dc)
                orig_idx = self.manager.expenses.index(item)
                
                self.after(0, lambda i=i, item=item, conv=conv, orig_idx=orig_idx: 
                           self._create_row(item, i + 1, self.ODD if i % 2 == 0 else self.EVEN, conv, dc, orig_idx) 
                           if self.winfo_exists() else None)
        
        threading.Thread(target=load_rows, daemon=True).start()

    # Create Single Row
    def _create_row(self, item, num, bg, conv, dc, idx):
        if not self.scroll.winfo_exists(): return
        
        row = ctk.CTkFrame(self.scroll, fg_color=bg, corner_radius=6, height=38)
        row.pack(fill="x", pady=1)
        row.grid_propagate(False)

        self.setup_column_weights(row)

        sym = self.symbols.get(dc, dc)
        vals = [num, item['amount'], item['currency'], item['category'], item['payment'], item['date'], f"{conv} {sym}"]

        for i, v in enumerate(vals):
            col = self.VAL_CLR if i == 6 else self.TXT 
            fnt = ("Arial", 11, "bold") if i == 6 else ("Arial", 11)
            ctk.CTkLabel(row, text=str(v), text_color=col, font=fnt, anchor="center").grid(row=0, column=i, padx=(8, 4), sticky="nsew")
        
        ctk.CTkButton(row, text="Delete", width=65, height=26, fg_color="transparent", border_width=1, 
                      border_color="#d32f2f", text_color="#d32f2f", hover_color="#ffebee",
                      command=lambda: self.del_exp(idx)).grid(row=0, column=7, padx=8)

    # Delete Expense
    def del_exp(self, idx):
        confirm = True
        if self.manager.get_confirm_delete():
            confirm = messagebox.askyesno("Confirm", "Delete This Expense?")
            
        if confirm:
            self.manager.delete_expense(idx)
            self.filtered = None
            self.update_ledger_ui()
            self.update_summary_ui()
            self.update_analytics_ui()

    # Update Analytics (Threaded)
    def update_analytics_ui(self):
        if not self.manager.expenses or not self.winfo_exists():
            return
        
        for w in self.donut.winfo_children(): w.destroy()
        for w in self.bar.winfo_children(): w.destroy()
        for w in self.line.winfo_children(): w.destroy()
        
        def load_charts():
            cat_data = self.manager.get_spending_by_category()
            time_data = self.manager.get_spending_over_time()
            
            self.after(0, lambda: [
                self._donut(cat_data),
                self._bar(cat_data),
                self._line(time_data)
            ] if self.winfo_exists() else None)
        
        threading.Thread(target=load_charts, daemon=True).start()

    # Donut Chart
    def _donut(self, data):
        bg = self.BG
        txt = self.TXT
        
        fig = Figure(figsize=(5, 3.8), facecolor=bg)
        ax = fig.add_subplot(111)
        ax.set_facecolor(bg)
        
        if data:
            cats = list(data.keys())
            amts = list(data.values())
            colors = ['#00d26a', '#3498db', '#e74c3c', '#f1c40f', '#9b59b6', '#e67e22', '#1abc9c', '#34495e', '#d35400', '#2ecc71']
            
            wedges, texts, autotexts = ax.pie(amts, labels=cats, autopct='%1.1f%%', colors=colors[:len(cats)], 
                                              startangle=90, textprops={'color': txt, 'fontsize': 8})
            
            for text in texts: text.set_color(txt)
            for autotext in autotexts: autotext.set_color(txt)
            
            circle = plt.Circle((0, 0), 0.70, fc=bg)
            ax.add_artist(circle)
            ax.set_title('By Category', color=txt, fontsize=10, fontweight='bold', pad=10)
        else:
            ax.text(0.5, 0.5, 'No Data', ha='center', va='center', color='gray', fontsize=11)
            ax.axis('off')
        
        fig.tight_layout()
        canvas = FigureCanvasTkAgg(fig, self.donut)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True, padx=5, pady=5)

    # Bar Chart
    def _bar(self, data):
        bg = self.BG
        txt = self.TXT
        
        fig = Figure(figsize=(5, 3.8), facecolor=bg)
        ax = fig.add_subplot(111)
        ax.set_facecolor(bg)
        
        if data:
            sorted_data = sorted(data.items(), key=lambda x: x[1], reverse=True)[:5]
            cats = [i[0] for i in sorted_data]
            amts = [i[1] for i in sorted_data]
            
            ax.bar(cats, amts, color=self.ACC, width=0.6)
            ax.set_title('Top 5', color=txt, fontsize=10, fontweight='bold', pad=10)
            
            ax.tick_params(colors=txt, labelsize=7)
            ax.spines['bottom'].set_color(txt)
            ax.spines['left'].set_color(txt)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.xaxis.label.set_color(txt)
            ax.yaxis.label.set_color(txt)
            
            plt.setp(ax.xaxis.get_majorticklabels(), rotation=30, ha='right')
        else:
            ax.text(0.5, 0.5, 'No Data', ha='center', va='center', color='gray', fontsize=11, transform=ax.transAxes)
            ax.axis('off')
        
        fig.subplots_adjust(left=0.15, right=0.95, top=0.88, bottom=0.35)
        canvas = FigureCanvasTkAgg(fig, self.bar)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True, padx=5, pady=5)

    # Line Chart
    def _line(self, data):
        bg = self.BG
        txt = self.TXT
        
        fig = Figure(figsize=(10, 2.8), facecolor=bg)
        ax = fig.add_subplot(111)
        ax.set_facecolor(bg)
        
        if data:
            dates = [i[0] for i in data]
            amts = [i[1] for i in data]
            
            ax.plot(dates, amts, color=self.ACC, linewidth=2, marker='o', markersize=4)
            ax.fill_between(dates, amts, alpha=0.1, color=self.ACC)
            ax.set_title('Trend Over Time', color=txt, fontsize=9, fontweight='bold', pad=7)
            
            ax.tick_params(colors=txt, labelsize=7)
            ax.spines['bottom'].set_color(txt)
            ax.spines['left'].set_color(txt)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.xaxis.label.set_color(txt)
            ax.yaxis.label.set_color(txt)
            
            ax.grid(True, alpha=0.1, color=txt, linestyle='--')
            plt.setp(ax.xaxis.get_majorticklabels(), rotation=30, ha='right')
        else:
            ax.text(0.5, 0.5, 'No Data', ha='center', va='center', color='gray', fontsize=11, transform=ax.transAxes)
            ax.axis('off')
        
        fig.subplots_adjust(left=0.08, right=0.98, top=0.85, bottom=0.35)
        canvas = FigureCanvasTkAgg(fig, self.line)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True, padx=5, pady=5)

    # --- UI Update Trigger ---
    def update_summary_ui(self):
        if not self.winfo_exists(): return
        try:
            tot = self.manager.get_total_in_summary_currency()
            curr = self.manager.get_summary_currency()
            sym = self.symbols.get(curr, curr)
            self.total.configure(text=f"{tot:,.2f} {sym}")
            
            budg = self.manager.get_budget_limit()
            if budg > 0:
                rem = budg - tot
                if rem < 0:
                    self.budget.configure(text=f"⚠ Over: {abs(rem):,.2f} {sym}", text_color="#d32f2f")
                elif rem < budg * 0.2:
                    self.budget.configure(text=f"⚠ Low: {rem:,.2f} {sym}", text_color="#f57c00")
                else:
                    self.budget.configure(text=f"✓ Available: {rem:,.2f} {sym}", text_color="#388e3c")
            else:
                self.budget.configure(text="")
        except:
            self.total.configure(text="Error")

    # --- Helper Events ---
    def _on_tbl_curr(self, choice):
        if choice == "Other":
            self._show_curr_popup(self.tbl_curr, "Display Currency")
            return
        
        def update():
            self.manager.set_table_currency(choice)
            self.after(0, lambda: [self.create_ledger(), self.update_ledger_ui()] if self.winfo_exists() else None)
        
        threading.Thread(target=update, daemon=True).start()

    def _on_sum_curr(self, choice):
        if choice == "Other":
            self._show_curr_popup(self.sum_curr, "Total Currency")
            return
        
        def update():
            self.manager.set_summary_currency(choice)
            self.after(0, lambda: [self.update_summary_ui(), self.update_analytics_ui()] if self.winfo_exists() else None)
        
        threading.Thread(target=update, daemon=True).start()

    def clear_inputs(self):
        self.amt.delete(0, 'end')
        self.curr.set("EGP")

    # Helper: Label
    def _lbl(self, txt, par, col):
        ctk.CTkLabel(par, text=txt, font=self.LABEL_FONT, text_color=self.SEC).grid(row=0, column=col, sticky="w", padx=5, pady=(0,5))
    
    # Helper: Entry
    def _ent(self, par, col, ph=""):
        e = ctk.CTkEntry(par, placeholder_text=ph, fg_color=self.ENTRY, border_width=1, border_color=self.BRD, 
                         height=34, font=("Arial", 11))
        e.grid(row=1, column=col, sticky="ew", padx=5)
        return e
    
    # Helper: ComboBox
    def _cmb(self, par, col, vals, cmd=None):
        c = ctk.CTkComboBox(par, values=vals, fg_color=self.ENTRY, button_color=self.ENTRY, border_width=1, 
                            border_color=self.BRD, height=34, font=("Arial", 11), dropdown_font=("Arial", 11),
                            button_hover_color=self.HEADER, command=cmd)
        c.grid(row=1, column=col, sticky="ew", padx=5)
        return c

    # Custom Handlers
    def _on_curr(self, choice):
        if choice == "Other": self._show_gen_popup(self.curr, "EGP", "Custom Currency")

    def _on_cat(self, choice):
        if choice == "Other": self._show_gen_popup(self.cat, "Life Expenses", "Custom Category")

    def _on_pay(self, choice):
        if choice == "Other": self._show_gen_popup(self.pay, "Cash", "Custom Payment")

    # Popup: Currency
    def _show_curr_popup(self, combo, title):
        if self.custom_popup and self.custom_popup.winfo_exists():
            return self.custom_popup.focus()
        
        popup = ctk.CTkToplevel(self)
        popup.title(title)
        popup.geometry("400x250")
        popup.resizable(False, False)
        popup.configure(fg_color=self.BG)
        popup.transient(self)
        
        ctk.CTkLabel(popup, text=f"Custom {title}", font=("Arial", 14, "bold"), text_color=self.TXT).pack(pady=20)
        ctk.CTkLabel(popup, text="Code (e.g., TRY):", font=("Arial", 10), text_color=self.SEC).pack(pady=(0, 5))
        
        code_ent = ctk.CTkEntry(popup, width=280, height=40, fg_color=self.ENTRY, border_width=1, border_color=self.BRD,
                               placeholder_text="3-letter code")
        code_ent.pack(pady=5)
        
        ctk.CTkLabel(popup, text="Symbol (e.g., ₺):", font=("Arial", 10), text_color=self.SEC).pack(pady=(10, 5))
        sym_ent = ctk.CTkEntry(popup, width=280, height=40, fg_color=self.ENTRY, border_width=1, border_color=self.BRD,
                              placeholder_text="Symbol")
        sym_ent.pack(pady=5)
        code_ent.focus()
        
        def save():
            code = code_ent.get().strip().upper()
            sym = sym_ent.get().strip()
            
            if code and len(code) == 3:
                if code not in self.currencies:
                    currs = list(self.currencies)
                    currs.remove("Other")
                    currs.append(code)
                    currs.append("Other")
                    self.currencies = currs
                
                self.symbols[code] = sym if sym else code
                self.tbl_curr.configure(values=self.currencies)
                self.sum_curr.configure(values=self.currencies)
                combo.set(code)
                
                if combo == self.tbl_curr:
                    self.manager.set_table_currency(code)
                    self.create_ledger()
                    self.update_ledger_ui()
                else:
                    self.manager.set_summary_currency(code)
                    self.update_summary_ui()
                    self.update_analytics_ui()
                
                popup.destroy()
            else:
                messagebox.showerror("Error", "Invalid Code.")
        
        def cancel():
            combo.set(self.manager.get_table_currency() if combo == self.tbl_curr else self.manager.get_summary_currency())
            popup.destroy()
        
        # Enter key for popup
        popup.bind('<Return>', lambda event: save())

        btns = ctk.CTkFrame(popup, fg_color="transparent")
        btns.pack(pady=20)
        ctk.CTkButton(btns, text="Save", width=140, command=save, fg_color=self.ACC).pack(side="left", padx=5)
        ctk.CTkButton(btns, text="Cancel", width=140, command=cancel, fg_color="transparent", 
                      border_width=1, border_color=self.TXT, text_color=self.TXT).pack(side="left", padx=5)
        
        self.custom_popup = popup

    # Popup: General
    def _show_gen_popup(self, combo, default, title):
        if self.custom_popup and self.custom_popup.winfo_exists():
            return self.custom_popup.focus()
        
        popup = ctk.CTkToplevel(self)
        popup.title(title)
        popup.geometry("350x180")
        popup.resizable(False, False)
        popup.configure(fg_color=self.BG)
        popup.transient(self)
        
        ctk.CTkLabel(popup, text=f"Enter {title}", font=("Arial", 14, "bold"), text_color=self.TXT).pack(pady=20)
        ent = ctk.CTkEntry(popup, width=280, height=40, fg_color=self.ENTRY, border_width=1, border_color=self.BRD)
        ent.pack(pady=10)
        ent.focus()
        
        def save():
            val = ent.get().strip()
            if val:
                vals = list(combo.cget("values"))
                if "Other" in vals: vals.remove("Other")
                if val not in vals: vals.append(val)
                vals.append("Other")
                combo.configure(values=vals)
                combo.set(val)
            else: 
                combo.set(default)
            popup.destroy()
            
        def cancel():
            combo.set(default)
            popup.destroy()
            
        # Enter key for popup
        popup.bind('<Return>', lambda event: save())

        btns = ctk.CTkFrame(popup, fg_color="transparent")
        btns.pack(pady=15)
        ctk.CTkButton(btns, text="Save", width=120, command=save, fg_color=self.ACC).pack(side="left", padx=5)
        ctk.CTkButton(btns, text="Cancel", width=120, command=cancel, fg_color="transparent", 
                      border_width=1, border_color=self.TXT, text_color=self.TXT).pack(side="left", padx=5)
        self.custom_popup = popup

# --------------------------------[ Application Entry Point ]-----------------------------------

if __name__ == "__main__":
    app = ExpenseTrackerApp()
    app.mainloop()