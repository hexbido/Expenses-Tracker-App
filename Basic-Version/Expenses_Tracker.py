import customtkinter as ctk
from tkinter import messagebox
from datetime import date
from tkcalendar import DateEntry
import json
import os
import requests

# --------------------------------[ Configuration & Constants ]-----------------------------------

# API Key & Base URL (From ExchangeRate-API)
# Go To The Website (ExchangeRateAPI.Com) And Sign Up To Get Your Key
# Note: Ensure Your Key Is Placed Inside The Quotes

API_KEY = "PUT_YOUR_API_HERE"
BASE_URL = "https://v6.exchangerate-api.com/v6"
DATA_FILE = "expenses_data.json"

# UI Theme Setup
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("green")

# --------------------------------[ Backend Logic Manager ]-----------------------------------

class ExpenseManager:
    def __init__(self):
        self.expenses = []
        self.load_data()

    def load_data(self):
        """ Loads existing expenses from JSON file at startup. """
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, 'r') as f:
                    self.expenses = json.load(f)
            except:
                self.expenses = []
        else:
            self.expenses = []

    def save_data(self):
        """ Saves current list of expenses to JSON file. """
        try:
            with open(DATA_FILE, 'w') as f:
                json.dump(self.expenses, f, indent=4)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")

    def get_usd_conversion(self, amount, from_currency):
        """ Fetches real-time USD conversion rate via API. """
        if from_currency == "USD":
            return float(amount)
        
        url = f"{BASE_URL}/{API_KEY}/pair/{from_currency}/USD/{amount}"
        try:
            response = requests.get(url, timeout=5)
            data = response.json()

            if data["result"] == "success":
                return round(data["conversion_result"], 2)
            else:
                raise Exception("API Error")
            
        except Exception as e:
            raise e
        
    def add_expense(self, expense_data):
        """ Adds a new expense record and saves instantly. """
        self.expenses.append(expense_data)
        self.save_data()

    def get_total_usd(self):
        """ Calculates the total sum of all expenses in USD. """
        total = sum(item['usd_val'] for item in self.expenses)
        return round(total, 2)

# --------------------------------[ Main Application Class ]-----------------------------------

class ExpenseTrackerApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Initialize Backend Manager
        self.manager = ExpenseManager()
        
        # Configure Main Window
        self.title("Expenses Tracker App - By Bido")
        self.geometry("1150x650") 
        self.minsize(1000, 650)
        self.configure(fg_color="#1a1a1a")
        
        # Setup Grid Layout (1 Column x 3 Rows)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        
        # Define Custom Fonts & Styles
        self.HEADER_FONT = ctk.CTkFont(family="Arial", size=18, weight="bold", slant="italic")
        self.LABEL_FONT = ("Arial", 13, "bold")
        self.TABLE_HEADER_FONT = ("Arial", 12, "bold")
        
        # Define Color Palette
        self.ENTRY_BG = "#2d2d2d"
        self.FRAME_BG = "#252525"
        self.TABLE_HEADER_BG = "#333333"
        self.ROW_COLOR_ODD = "#2a2a2a"
        self.ROW_COLOR_EVEN = "#1f1f1f"
        
        # Build UI Sections
        self.create_input_panel()
        self.create_ledger_panel()
        self.create_summary_panel()
        
        self.custom_input_popup = None

        # Load & Display Initial Data
        self.update_ledger_ui()
        self.update_summary_ui()

    # --------------------------------[ UI Construction ]-----------------------------------

    def create_input_panel(self):
        """ Builds the Input Panel at the top. """
        frame = ctk.CTkFrame(self, fg_color=self.FRAME_BG, corner_radius=15)
        frame.grid(row=0, column=0, padx=30, pady=(30, 10), sticky="ew")
        
        ctk.CTkLabel(frame, text="Input Panel", font=self.HEADER_FONT, 
                     text_color="#b0b0b0").pack(pady=(20, 15))
        
        fields = ctk.CTkFrame(frame, fg_color="transparent")
        fields.pack(fill="x", padx=25, pady=10)
        
        for i in range(5): 
            fields.grid_columnconfigure(i, weight=1, uniform="input_group")
        
        # Amount Input Field
        self._label("Amount", fields, 0)
        self.amount_entry = self._entry(fields, 0, "0.00")
        
        # Currency Selection Dropdown
        self._label("Currency", fields, 1)
        currencies = [
            "EGP", "SAR", "AED", "KWD", "QAR", "OMR", "BHD", "JOD", "LBP", "IQD",
            "USD", "EUR", "GBP", "JPY", "CNY", "CHF", "CAD", "AUD", "INR", "BRL",
            "RUB", "KRW", "MXN", "SGD", "TRY", "Other"
        ]
        self.currency_combo = self._combo(fields, 1, currencies, self._on_currency_change)
        self.currency_combo.set("EGP")
        
        # Category Selection Dropdown
        self._label("Category", fields, 2)
        categories = [
            "Life Expenses", "Electricity", "Gas", "Rental", "Grocery", 
            "Savings", "Education", "Charity", "Other"
        ]
        self.category_combo = self._combo(fields, 2, categories, self._on_category_change)
        
        # Payment Method Dropdown
        self._label("Payment Method", fields, 3)
        payments = ["Cash", "Credit Card", "Paypal", "InstaPay", "E-Wallet", "Other"]
        self.payment_combo = self._combo(fields, 3, payments, self._on_payment_change)
        self.payment_combo.set("Cash")
        
        # Date Picker Widget
        self._label("Date", fields, 4)
        self.date_picker = DateEntry(fields, width=12, 
                                     background='#2d2d2d',
                                     foreground='white',
                                     borderwidth=2,
                                     headersbackground='#333333',
                                     headersforeground='white',
                                     selectbackground='#00d26a',
                                     date_pattern='yyyy-mm-dd',
                                     font=("Arial", 12))
        self.date_picker.grid(row=1, column=4, sticky="ew", padx=5, ipady=8)
        
        # Action Button to Add Expense
        ctk.CTkButton(frame, text="+ ADD EXPENSE", font=("Arial", 15, "bold"), command=self.add_expense_command,
            height=50, fg_color="#00d26a", hover_color="#00b359",
            corner_radius=10).pack(fill="x", padx=25, pady=(20, 25))

    def create_ledger_panel(self):
        """ Builds the Data Table (Ledger) in the middle. """
        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.grid(row=1, column=0, padx=30, pady=10, sticky="nsew")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        
        ctk.CTkLabel(frame, text="Data Ledger", font=self.HEADER_FONT,
            text_color="#b0b0b0").grid(row=0, column=0, pady=(0, 10))
        
        table = ctk.CTkFrame(frame, fg_color=self.FRAME_BG, corner_radius=15)
        table.grid(row=1, column=0, sticky="nsew")
        table.grid_columnconfigure(0, weight=1)
        table.grid_rowconfigure(1, weight=1)
        
        # Table Header Row Configuration
        header_frame = ctk.CTkFrame(table, fg_color=self.TABLE_HEADER_BG, corner_radius=10, height=50)
        header_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 5))
        header_frame.grid_propagate(False)
        
        raw_headers = ["#", "Amount", "Currency", "Category", "Payment", "Date", "USD Value ($)"]
        
        for i in range(len(raw_headers)): 
            header_frame.grid_columnconfigure(i, weight=1, uniform="ledger_cols")
            
        for i, h in enumerate(raw_headers):
            ctk.CTkLabel(header_frame, text=h.upper(), font=self.TABLE_HEADER_FONT,
                text_color="white").grid(row=0, column=i, pady=12)
            
            if i < len(raw_headers) - 1:
                ctk.CTkFrame(header_frame, width=2, height=20, fg_color="#555555").grid(row=0, column=i, sticky="e")

        # Scrollable Area for Data Rows
        self.scroll_area = ctk.CTkScrollableFrame(table, fg_color="transparent")
        self.scroll_area.grid(row=1, column=0, sticky="nsew", padx=10, pady=(5, 15))
        self.scroll_area.grid_columnconfigure(0, weight=1)
        
        # Placeholder for Empty State
        self.empty_msg_frame = ctk.CTkFrame(self.scroll_area, fg_color="transparent")
        self.empty_msg_frame.pack(expand=True, fill="both", pady=50)
        
        ctk.CTkLabel(self.empty_msg_frame, 
                     text="No Expenses Added Yet.\nClick '+ ADD EXPENSE' To Start Tracking!",
                     font=("Arial", 16), text_color="#666666").pack(anchor="center")

    def create_summary_panel(self):
        """ Builds the Summary Section at the bottom. """
        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.grid(row=2, column=0, padx=30, pady=(10, 30), sticky="ew")
        
        ctk.CTkLabel(frame, text="Summary", font=self.HEADER_FONT,
            text_color="#b0b0b0").pack(pady=(0, 10))
        
        total = ctk.CTkFrame(frame, fg_color="#ffd700", height=70, corner_radius=12)
        total.pack(fill="x")
        
        ctk.CTkLabel(total, text="TOTAL SPENT (USD):", font=("Arial", 18, "bold"),
            text_color="#000000").pack(side="left", padx=30)
        
        self.total_value_label = ctk.CTkLabel(total, text="0.00 $",
            font=("Courier", 28, "bold"), text_color="#000000")
        self.total_value_label.pack(side="right", padx=30)

    # --------------------------------[ Logic & Handlers ]-----------------------------------

    def add_expense_command(self):
        """ Core Function: Handles 'Add Expense' Button Click. """
        amount_str = self.amount_entry.get().strip()
        currency = self.currency_combo.get()
        category = self.category_combo.get()
        payment = self.payment_combo.get()
        date_val = self.date_picker.get_date().strftime("%Y-%m-%d")

        # Input Validation Logic
        if not amount_str:
            messagebox.showerror("Error", "Please Enter An Amount.")
            return
        
        try:
            amount = float(amount_str)
            if amount <= 0: raise ValueError
        except:
            messagebox.showerror("Error", "Invalid Amount.")
            return

        # Perform API Currency Conversion
        try:
            self.configure(cursor="watch") # Show loading cursor
            self.update_idletasks()
            usd_value = self.manager.get_usd_conversion(amount, currency)
        except Exception as e:
            messagebox.showerror("API Error", str(e))
            return
        finally:
            self.configure(cursor="") # Reset cursor

        # Package Data & Save via Manager
        new_expense = {
            "amount": amount,
            "currency": currency,
            "category": category,
            "payment": payment,
            "date": date_val,
            "usd_val": usd_value
        }
        self.manager.add_expense(new_expense)

        # Refresh Interface Components
        self.update_ledger_ui()
        self.update_summary_ui()
        self.clear_inputs()
        messagebox.showinfo("Success", "Expense Added!")

    def update_ledger_ui(self):
        """ Refreshes the Table UI with Latest Data. """
        for widget in self.scroll_area.winfo_children():
            widget.destroy()

        expenses = self.manager.expenses

        # Handle Empty Data Case
        if not expenses:
            empty_frame = ctk.CTkFrame(self.scroll_area, fg_color="transparent")
            empty_frame.pack(expand=True, fill="both", pady=50)
            ctk.CTkLabel(empty_frame, text="No Expenses Added Yet.", text_color="gray").pack()
            return
        
        # Populate Table Rows
        for i, item in enumerate(expenses):
            display_num = i + 1
            row_color = self.ROW_COLOR_ODD if i % 2 == 0 else self.ROW_COLOR_EVEN
            self._create_ledger_row(item, display_num, row_color)

    def _create_ledger_row(self, item, index_num, bg_color):
        """ Helper: Creates a Single Data Row in the Table. """
        row = ctk.CTkFrame(self.scroll_area, fg_color=bg_color, corner_radius=6, height=35)
        row.pack(fill="x", pady=1) 
        row.grid_propagate(False)

        for i in range(7): 
            row.grid_columnconfigure(i, weight=1, uniform="row_cols")

        values = [index_num, item['amount'], item['currency'], item['category'], item['payment'], item['date'], f"{item['usd_val']} $"]

        for i, val in enumerate(values):
            color = "#ffd700" if i == 6 else "white" # Highlight USD Value
            font = ("Arial", 12, "bold") if i == 6 else ("Arial", 12)
            ctk.CTkLabel(row, text=str(val), text_color=color, font=font).grid(row=0, column=i, pady=2)

    def update_summary_ui(self):
        """ Refreshes the Total Amount Display. """
        total = self.manager.get_total_usd()
        self.total_value_label.configure(text=f"{total} $")

    def clear_inputs(self):
        """ Resets Input Fields to Default. """
        self.amount_entry.delete(0, 'end')
        self.currency_combo.set("EGP")

    # --------------------------------[ UI Helpers & Popups ]-----------------------------------

    def _label(self, text, parent, col):
        """ Creates a Standard Label. """
        ctk.CTkLabel(parent, text=text, font=self.LABEL_FONT,
            text_color="#ffffff").grid(row=0, column=col, sticky="w", padx=5, pady=(0,5))
    
    def _entry(self, parent, col, placeholder=""):
        """ Creates a Standard Entry Field. """
        e = ctk.CTkEntry(parent, placeholder_text=placeholder, fg_color=self.ENTRY_BG,
            border_width=0, height=40, font=("Arial", 13))
        e.grid(row=1, column=col, sticky="ew", padx=5)
        return e
    
    def _combo(self, parent, col, values, cmd=None):
        """ Creates a Standard Dropdown Menu. """
        c = ctk.CTkComboBox(parent, values=values, fg_color=self.ENTRY_BG,
            button_color=self.ENTRY_BG, border_width=0, height=40,
            font=("Arial", 13), dropdown_font=("Arial", 12), command=cmd)
        c.grid(row=1, column=col, sticky="ew", padx=5)
        return c

    # Handlers for Custom 'Other' Option
    def _on_currency_change(self, choice):
        if choice == "Other": self._show_general_popup(self.currency_combo, "EGP", "Custom Currency")

    def _on_category_change(self, choice):
        if choice == "Other": self._show_general_popup(self.category_combo, "Life Expenses", "Custom Category")

    def _on_payment_change(self, choice):
        if choice == "Other": self._show_general_popup(self.payment_combo, "Cash", "Custom Payment")

    def _show_general_popup(self, combo_widget, default_val, title):
        """ Generic Popup Window for Custom Inputs. """
        if self.custom_input_popup and self.custom_input_popup.winfo_exists():
            return self.custom_input_popup.focus()
        
        popup = ctk.CTkToplevel(self)
        popup.title(title)
        popup.geometry("350x180")
        popup.resizable(False, False)
        popup.configure(fg_color="#1a1a1a")
        popup.transient(self) 
        
        ctk.CTkLabel(popup, text=f"Enter {title}:", font=("Arial", 14, "bold")).pack(pady=20)
        entry = ctk.CTkEntry(popup, width=280, height=40, fg_color=self.ENTRY_BG)
        entry.pack(pady=10)
        entry.focus()
        
        def save():
            val = entry.get().strip()
            if val:
                vals = list(combo_widget.cget("values"))
                if "Other" in vals: vals.remove("Other")
                if val not in vals: vals.append(val)
                vals.append("Other")
                combo_widget.configure(values=vals)
                combo_widget.set(val)
            else: 
                combo_widget.set(default_val)
            popup.destroy()
            
        def cancel():
            combo_widget.set(default_val)
            popup.destroy()
            
        btn_frame = ctk.CTkFrame(popup, fg_color="transparent")
        btn_frame.pack(pady=15)
        ctk.CTkButton(btn_frame, text="Save", width=120, command=save, fg_color="#00d26a").pack(side="left", padx=5)
        ctk.CTkButton(btn_frame, text="Cancel", width=120, command=cancel, fg_color="#555").pack(side="left", padx=5)
        self.custom_input_popup = popup

# --------------------------------[ Application Entry Point ]-----------------------------------

if __name__ == "__main__":
    app = ExpenseTrackerApp()
    app.mainloop()