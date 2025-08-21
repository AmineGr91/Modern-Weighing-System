import tkinter as tk
from tkinter import TclError, ttk, messagebox, filedialog
import sqlite3
import serial
import threading
import time
from datetime import datetime
import os
import tempfile
import subprocess
import sys
import csv
import hashlib
import re

# --- PDF and Printing Libraries ---
try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A5, A4, portrait
    from reportlab.lib.units import mm
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

# --- Calendar Widget Library ---
try:
    from tkcalendar import DateEntry
    TKCALENDAR_AVAILABLE = True
except ImportError:
    TKCALENDAR_AVAILABLE = False

# --- dBase (.dbf) File Library ---
try:
    import dbf
    DBF_AVAILABLE = True
except ImportError:
    DBF_AVAILABLE = False

# --- Excel Export Library ---
try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

class PdfGenerator:
    """Handles all PDF creation for tickets and reports."""

    def generate_pdf(self, record_data, filepath):
        """
        Generates a PDF on an A4 page containing one copy of the ticket
        on the top half. The bottom half is left blank.
        """
        page_size = portrait(A4)
        c = canvas.Canvas(filepath, pagesize=page_size)
        width, height = page_size

        # --- Draw the top ticket ---
        self._draw_ticket_content(c, record_data, y_offset=height / 2)

        # --- Draw a separator line ---
        c.setStrokeColorRGB(0.7, 0.7, 0.7)
        c.setDash(1, 2) # Dashed line
        c.line(10 * mm, height / 2, width - 10 * mm, height / 2)

        # --- The bottom ticket is intentionally left blank ---
        # self._draw_ticket_content(c, record_data, y_offset=0)

        c.save()

    def _draw_ticket_content(self, c, record_data, y_offset):
        """
        Helper function to draw the ticket content in a specific area of the canvas.
        The y_offset determines the vertical position (0 for bottom half, height/2 for top half).
        """
        width, page_half_height = portrait(A4)[0], portrait(A4)[1] / 2

        # --- Draw Logo ---
        try:
            logo_path = os.path.join(os.path.dirname(sys.argv[0]), 'logo.png')
            if os.path.exists(logo_path):
                c.drawImage(logo_path, 20 * mm, y_offset + page_half_height - 25 * mm, width=30*mm, preserveAspectRatio=True, mask='auto')
        except Exception as e:
            print(f"Could not draw logo: {e}")

        # --- Title ---
        c.setFont('Courier-Bold', 20)
        c.drawCentredString(width / 2, y_offset + page_half_height - 20 * mm, "Ticket de pesage")

        c.setFont('Courier', 17)

        # --- Coordinates ---
        label_x = 25 * mm
        value_x = 125 * mm
        y = y_offset + page_half_height - 35 * mm
        line_height = 6 * mm

        # --- Date Formatting ---
        date1_str, date2_str = record_data.get('date_pesee_1', ''), record_data.get('date_pesee_2', '')
        try:
            if date1_str: date1_str = datetime.strptime(date1_str, "%Y-%m-%d %H:%M:%S").strftime("%d/%m/%Y %H:%M:%S")
        except (ValueError, TypeError): pass
        try:
            if date2_str: date2_str = datetime.strptime(date2_str, "%Y-%m-%d %H:%M:%S").strftime("%d/%m/%Y %H:%M:%S")
        except (ValueError, TypeError): pass

        # --- Top Info Block ---
        c.drawString(label_x, y, "Ticket N°"); c.drawString(value_x, y, str(record_data.get('ticket_no', '')))
        y -= line_height
        c.drawString(label_x, y, "Date pesée 1"); c.drawString(value_x, y, date1_str)
        y -= line_height
        c.drawString(label_x, y, "Date pesée 2"); c.drawString(value_x, y, date2_str)
        y -= 10 * mm

        # --- Details Block ---
        details = [
            ("Produit:", record_data.get('produit', '')),
            ("Véhicule / Transporteur:", record_data.get('vehicule', '')),
            ("Chauffeur:", record_data.get('chauffeur', '')),
            ("L. Charge:", record_data.get('lieu_charge', '')),
            ("L. Décharge:", record_data.get('lieu_decharge', '')),
        ]
        for label, value in details:
            c.drawString(label_x, y, label)
            c.drawString(value_x, y, str(value))
            y -= line_height

        y -= 12 * mm

        # --- Weight Block ---
        c.setFont('Courier-Bold', 17)
        try:
            poids_brut = float(record_data.get('poids_brut', 0) or 0)
            brut_str = f"{poids_brut:,.2f}".replace(",", " ")
        except (ValueError, TypeError): brut_str = "0.00"
        try:
            poids_tare = float(record_data.get('poids_tare', 0) or 0)
            tare_str = f"{poids_tare:,.2f}".replace(",", " ")
        except (ValueError, TypeError): tare_str = "0.00"
        try:
            poids_net = float(record_data.get('poids_net', 0) or 0)
            net_str = f"{poids_net:,.2f}".replace(",", " ")
        except (ValueError, TypeError): net_str = "0.00"

        weight_label_x = label_x + 5 * mm
        weight_value_right_x = value_x + 35 * mm
        kg_x = weight_value_right_x + 3 * mm

        c.drawString(weight_label_x, y, "Brute :"); c.drawRightString(weight_value_right_x, y, brut_str); c.drawString(kg_x, y, "Kg")
        y -= 7 * mm
        c.drawString(weight_label_x, y, "Tare  :"); c.drawRightString(weight_value_right_x, y, tare_str); c.drawString(kg_x, y, "Kg")
        y -= 7 * mm
        c.drawString(weight_label_x, y, "Net   :"); c.drawRightString(weight_value_right_x, y, net_str); c.drawString(kg_x, y, "Kg")

        # --- Footer Block ---
        footer_y = y_offset + 20 * mm
        c.setFont('Courier', 17)
        operator_name = record_data.get('operator', 'N/A')
        c.drawString(label_x, footer_y, f"Pont Bascule: {operator_name}")
        c.drawRightString(width - label_x, footer_y, "Conducteur:")

    def export_report_to_pdf(self, headers, data, title):
        """Generates a multi-page report on A4 pages."""
        filepath = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF Documents", "*.pdf")], initialfile="Rapport_de_Pesage.pdf", title="Enregistrer le Rapport PDF")
        if not filepath: return
        try:
            page_size = portrait(A4)
            width, height = page_size
            c = canvas.Canvas(filepath, pagesize=page_size)
            
            # Simple text dump for now, can be improved with tables
            c.setFont("Helvetica-Bold", 16)
            c.drawCentredString(width/2, height - 25*mm, title)
            
            text_content = "\t".join(headers) + "\n"
            for row in data:
                text_content += "\t".join(map(str, row)) + "\n"
            
            c.setFont("Courier", 9)
            text_object = c.beginText(20*mm, height - 40*mm)
            text_object.textLines(text_content)
            c.drawText(text_object)
            
            c.save()
            messagebox.showinfo("Succès", f"Rapport PDF enregistré avec succès:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Erreur PDF", f"Impossible de générer le PDF: {e}")

class WeighingTab(ttk.Frame):
    """Represents a single weighing session in a dedicated tab."""
    def __init__(self, parent_notebook, app_instance, **kwargs):
        super().__init__(parent_notebook, **kwargs)
        self.notebook = parent_notebook
        self.app = app_instance
        self.entries = {}
        self._create_widgets()
        self.app.update_combobox_values(self)

    def _create_widgets(self):
        content_frame = ttk.Frame(self, padding=20)
        content_frame.pack(fill=tk.BOTH, expand=True)

        form_panel = ttk.Frame(content_frame)
        form_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 20))
        info_panel = ttk.Frame(content_frame)
        info_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(10, 0))

        form_fields_frame = ttk.LabelFrame(form_panel, text="Détails du Ticket", padding=15)
        form_fields_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(form_fields_frame, text="Type de passage:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=4)
        self.type_passage_var = tk.StringVar(value="Réception")
        type_passage_combo = ttk.Combobox(form_fields_frame, textvariable=self.type_passage_var, values=["Réception", "Expédition"], state="readonly", width=38)
        type_passage_combo.grid(row=0, column=1, sticky=tk.EW, padx=5, pady=4)
        type_passage_combo.bind('<<ComboboxSelected>>', self.app.on_passage_type_change)
        self.entries['type_passage'] = type_passage_combo

        combobox_fields = ["license_plate", "vehicule", "produit", "chauffeur", "lieu_charge", "lieu_decharge", "client"]
        fields = [("Ticket N°", "ticket_no"), ("ID (Plaque)", "license_plate"), ("Véhicule / Transporteur", "vehicule"),
                  ("Produit", "produit"), ("Chauffeur", "chauffeur"), ("Lieu de Charge", "lieu_charge"), 
                  ("Lieu de Décharge", "lieu_decharge"), ("Client", "client")]
        
        for i, (label, key) in enumerate(fields):
            ttk.Label(form_fields_frame, text=label).grid(row=i+1, column=0, sticky=tk.W, padx=5, pady=4)
            if key in combobox_fields:
                widget = ttk.Combobox(form_fields_frame, width=38)
                if key == 'license_plate':
                    widget.bind('<<ComboboxSelected>>', self.on_license_plate_select)
                    widget.bind('<Return>', self.on_license_plate_select)
            else:
                widget = ttk.Entry(form_fields_frame, width=40, state='readonly')
            widget.grid(row=i+1, column=1, sticky=tk.EW, padx=5, pady=4)
            self.entries[key] = widget
        form_fields_frame.columnconfigure(1, weight=1)

        weight_info_frame = ttk.LabelFrame(info_panel, text="Informations de Pesée", padding=15)
        weight_info_frame.pack(fill=tk.X, pady=(0, 20))
        
        # Define string variables for brut and tare weights
        self.brut_var = tk.StringVar()
        self.tare_var = tk.StringVar()
        self.brut_var.trace_add("write", lambda *args: self.calculate_net())
        self.tare_var.trace_add("write", lambda *args: self.calculate_net())

        weight_fields = [("Brut (Kg)", "poids_brut", self.brut_var), ("Tare (Kg)", "poids_tare", self.tare_var), ("Net (Kg)", "poids_net", None), ("Date Pesée 1", "date_pesee_1", None), ("Date Pesée 2", "date_pesee_2", None)]
        
        for i, (label, key, var) in enumerate(weight_fields):
            ttk.Label(weight_info_frame, text=label).grid(row=i, column=0, sticky=tk.W, padx=5, pady=4)
            # Make weight and date fields editable
            if key in ["poids_net"]:
                 entry = ttk.Entry(weight_info_frame, state='readonly')
            else:
                 entry = ttk.Entry(weight_info_frame, state='normal', textvariable=var if var else None)

            entry.grid(row=i, column=1, sticky=tk.EW, padx=5, pady=4)
            self.entries[key] = entry
        
        action_frame = ttk.Frame(info_panel)
        action_frame.pack(fill=tk.X, side=tk.BOTTOM, pady=10)
        ttk.Button(action_frame, text="Enregistrer", style='Info.TButton', command=self.save).pack(fill=tk.X, pady=5)
        ttk.Button(action_frame, text="Réinitialiser", style='Danger.TButton', command=self.reset).pack(fill=tk.X, pady=5)
        ttk.Button(action_frame, text="Fermer l'onglet", style='Secondary.TButton', command=self.close_tab).pack(fill=tk.X, pady=15)

    def on_license_plate_select(self, event=None):
        plate = self.entries['license_plate'].get()
        if not plate: return
        try:
            cursor = self.app.db_conn.cursor()
            cursor.execute("SELECT vehicule FROM weighings WHERE license_plate = ? ORDER BY id DESC LIMIT 1", (plate,))
            result = cursor.fetchone()
            if result and result[0]:
                self.entries['vehicule'].set(result[0])
        except sqlite3.Error as e:
            print(f"Database error on license plate lookup: {e}")

    def _set_entry_value(self, key, value, readonly=True):
        entry = self.entries[key]
        current_state = entry.cget('state')
        entry.config(state='normal')
        entry.delete(0, tk.END)
        entry.insert(0, value)
        if readonly:
            entry.config(state='readonly')
        else:
            entry.config(state=current_state)


    def calculate_net(self):
        try:
            brut_str = self.brut_var.get()
            tare_str = self.tare_var.get()
            brut = float(brut_str) if brut_str else 0.0
            tare = float(tare_str) if tare_str else 0.0
            net = abs(brut - tare)
            self._set_entry_value("poids_net", f"{net:.2f}")
        except (ValueError, TclError): 
            self._set_entry_value("poids_net", "0.00")


    def capture_gross(self):
        self._set_entry_value("poids_brut", f"{self.app.current_weight.get():.2f}", readonly=False)
        self._set_entry_value("date_pesee_1", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), readonly=False)
        self.calculate_net()

    def capture_tare(self):
        self._set_entry_value("poids_tare", f"{self.app.current_weight.get():.2f}", readonly=False)
        self._set_entry_value("date_pesee_2", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), readonly=False)
        self.calculate_net()

    def save(self):
        self.app.save_record(self)

    def reset(self):
        for key, widget in self.entries.items():
            if key in ['ticket_no', 'type_passage']: continue
            if isinstance(widget, ttk.Combobox): widget.set('')
            elif isinstance(widget, ttk.Entry):
                is_readonly = widget.cget('state') == 'readonly'
                if is_readonly: widget.config(state='normal')
                widget.delete(0, tk.END)
                if is_readonly: widget.config(state='readonly')
        self.entries['license_plate'].focus_set()

    def close_tab(self):
        self.notebook.forget(self)

class WeighbridgeApp:
    """Main application class."""
    def __init__(self, root):
        self.root = root
        self.root.title("Système de Pesage Moderne")
        self.root.state('zoomed') 
        self.root.minsize(1024, 768)
        self.root.withdraw()

        missing_libs = []
        if not REPORTLAB_AVAILABLE: missing_libs.append("reportlab (pip install reportlab)")
        if not TKCALENDAR_AVAILABLE: missing_libs.append("tkcalendar (pip install tkcalendar)")
        if not DBF_AVAILABLE: missing_libs.append("dbf (pip install dbf)")
        if not OPENPYXL_AVAILABLE: missing_libs.append("openpyxl (pip install openpyxl)")
        if missing_libs:
            messagebox.showerror("Dépendances Manquantes", "Les librairies suivantes sont manquantes:\n" + "\n".join(missing_libs))
            self.root.quit()
            return

        self.current_user = None
        self.serial_port = None
        self.is_reading = False
        self.serial_thread = None
        self.current_weight = tk.DoubleVar(value=0.0)
        self.history_window = None
        self.edit_window = None
        self.report_window = None
        self.importer_window = None
        self.user_mgmt_window = None
        self.next_ticket_counter = 0
        self.last_report_data = None
        self.last_report_headers = None
        self.pdf_generator = PdfGenerator()

        self.db_conn = self.init_database()
        self.create_tables() 
        self.create_styles()
        self.show_login_window()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def create_styles(self):
        self.BG_COLOR = "#f8f9fa"
        self.FRAME_COLOR = "#ffffff"
        self.TEXT_COLOR = "#212529"
        self.PRIMARY_COLOR = "#0d6efd"
        self.SUCCESS_COLOR = "#198754"
        self.DANGER_COLOR = "#dc3545"
        self.SECONDARY_COLOR = "#6c757d"
        self.BORDER_COLOR = "#dee2e6"

        style = ttk.Style()
        style.theme_use('clam')

        style.configure('.', background=self.BG_COLOR, foreground=self.TEXT_COLOR, font=('Segoe UI', 11))
        style.configure('TFrame', background=self.BG_COLOR)
        style.configure('TLabel', background=self.BG_COLOR, foreground=self.TEXT_COLOR, font=('Segoe UI', 11))
        style.configure('TEntry', font=('Segoe UI', 11), fieldbackground=self.FRAME_COLOR)
        style.configure('TCombobox', font=('Segoe UI', 11), fieldbackground=self.FRAME_COLOR)
        style.configure('TLabelFrame', background=self.FRAME_COLOR, bordercolor=self.BORDER_COLOR, borderwidth=1)
        style.configure('TLabelFrame.Label', background=self.FRAME_COLOR, foreground=self.TEXT_COLOR, font=('Segoe UI', 12, 'bold'))
        style.configure('TButton', font=('Segoe UI', 10, 'bold'), padding=10, borderwidth=0)
        style.map('TButton', background=[('active', self.BG_COLOR)])
        style.configure('Info.TButton', background=self.PRIMARY_COLOR, foreground='white'); style.map('Info.TButton', background=[('active', '#0b5ed7')])
        style.configure('Success.TButton', background=self.SUCCESS_COLOR, foreground='white'); style.map('Success.TButton', background=[('active', '#157347')])
        style.configure('Danger.TButton', background=self.DANGER_COLOR, foreground='white'); style.map('Danger.TButton', background=[('active', '#bb2d3b')])
        style.configure('Secondary.TButton', background=self.SECONDARY_COLOR, foreground='white'); style.map('Secondary.TButton', background=[('active', '#5c636a')])
        style.configure('Header.TLabel', font=('Segoe UI', 22, 'bold'), background=self.BG_COLOR)
        style.configure('Scale.TLabel', font=('Segoe UI Variable', 48, 'bold'), foreground=self.PRIMARY_COLOR, background=self.FRAME_COLOR)
        style.configure("Treeview", rowheight=25, fieldbackground=self.FRAME_COLOR); style.configure("Treeview.Heading", font=('Segoe UI', 11, 'bold'))
        style.map("Treeview", background=[('selected', self.PRIMARY_COLOR)], foreground=[('selected', 'white')])

    def init_database(self):
        try:
            conn = sqlite3.connect('weighbridge.db', check_same_thread=False)
            return conn
        except sqlite3.Error as e:
            messagebox.showerror("Database Error", f"Failed to connect to database: {e}")
            self.root.quit()

    def create_tables(self):
        cursor = self.db_conn.cursor()
        try:
            cursor.execute("CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE, password_hash TEXT NOT NULL)")
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS weighings (
                    id INTEGER PRIMARY KEY AUTOINCREMENT, ticket_no TEXT NOT NULL UNIQUE, date_pesee_1 TEXT, date_pesee_2 TEXT,
                    produit TEXT, vehicule TEXT, chauffeur TEXT, lieu_charge TEXT, lieu_decharge TEXT, client TEXT, 
                    poids_brut REAL, poids_tare REAL, poids_net REAL, recorded_at TEXT NOT NULL, operator TEXT, 
                    license_plate TEXT, type_passage TEXT
                )""")
            cursor.execute("PRAGMA table_info(weighings)")
            columns = [info[1] for info in cursor.fetchall()]
            if 'operator' not in columns: cursor.execute("ALTER TABLE weighings ADD COLUMN operator TEXT")
            if 'license_plate' not in columns: cursor.execute("ALTER TABLE weighings ADD COLUMN license_plate TEXT")
            if 'type_passage' not in columns: cursor.execute("ALTER TABLE weighings ADD COLUMN type_passage TEXT")
            self.db_conn.commit()
        except sqlite3.Error as e:
            messagebox.showerror("Database Error", f"Failed to create tables: {e}")
            self.root.quit()
    
    def _hash_password(self, password):
        return hashlib.sha256(password.encode('utf-8')).hexdigest()

    def show_login_window(self):
        cursor = self.db_conn.cursor(); cursor.execute("SELECT COUNT(*) FROM users")
        if cursor.fetchone()[0] == 0:
            if messagebox.askyesno("Première Utilisation", "Aucun utilisateur trouvé. Voulez-vous créer un compte 'admin' par défaut ?"):
                admin_pass = "admin123"; admin_pass_hash = self._hash_password(admin_pass)
                cursor.execute("INSERT INTO users (username, password_hash) VALUES (?, ?)", ('admin', admin_pass_hash)); self.db_conn.commit()
                messagebox.showinfo("Compte Admin Créé", f"Le compte 'admin' a été créé avec le mot de passe : {admin_pass}\nVeuillez vous connecter.")
            else: self.on_closing(); return
        
        self.login_window = tk.Toplevel(self.root); self.login_window.title("Connexion"); self.login_window.geometry("400x250")
        self.login_window.protocol("WM_DELETE_WINDOW", self.on_closing); self.login_window.grab_set(); self.login_window.configure(background=self.BG_COLOR)
        frame = ttk.Frame(self.login_window, padding=30); frame.pack(expand=True)
        ttk.Label(frame, text="Connexion", font=('Segoe UI', 16, 'bold')).grid(row=0, column=0, columnspan=2, pady=(0, 20))
        ttk.Label(frame, text="Nom d'utilisateur:").grid(row=1, column=0, sticky=tk.W, pady=5)
        username_entry = ttk.Entry(frame, width=30); username_entry.grid(row=1, column=1, pady=5)
        ttk.Label(frame, text="Mot de passe:").grid(row=2, column=0, sticky=tk.W, pady=5)
        password_entry = ttk.Entry(frame, width=30, show="*"); password_entry.grid(row=2, column=1, pady=5)
        login_btn = ttk.Button(frame, text="Se Connecter", style='Info.TButton', command=lambda: self.attempt_login(username_entry.get(), password_entry.get()))
        login_btn.grid(row=3, column=0, columnspan=2, pady=20)
        username_entry.focus(); self.login_window.bind('<Return>', lambda event: login_btn.invoke())

    def attempt_login(self, username, password):
        if not username or not password: messagebox.showerror("Erreur", "Veuillez entrer un nom d'utilisateur et un mot de passe.", parent=self.login_window); return
        cursor = self.db_conn.cursor(); cursor.execute("SELECT password_hash FROM users WHERE username = ?", (username,))
        result = cursor.fetchone()
        if result and result[0] == self._hash_password(password):
            self.current_user = username; self.login_window.destroy(); self.root.deiconify(); self.create_main_widgets()
        else: messagebox.showerror("Échec de la connexion", "Nom d'utilisateur ou mot de passe incorrect.", parent=self.login_window)

    def create_main_widgets(self):
        self.root.configure(background=self.BG_COLOR)

        container = ttk.Frame(self.root)
        container.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(container, background=self.BG_COLOR, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        scrollable_frame = ttk.Frame(canvas)
        # Place the scrollable frame on the canvas and get its ID
        scrollable_frame_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        # --- This function updates the scroll region for vertical scrolling ---
        def on_frame_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        # --- FIX: This new function makes the frame fill the canvas width ---
        def on_canvas_configure(event):
            canvas.itemconfig(scrollable_frame_window, width=event.width)

        # Bind events
        scrollable_frame.bind("<Configure>", on_frame_configure)
        canvas.bind("<Configure>", on_canvas_configure) # NEW BINDING

        # All main widgets are now placed inside the scrollable_frame
        main_frame = ttk.Frame(scrollable_frame, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        # Make the main frame's column expand to fill the space
        main_frame.columnconfigure(0, weight=1)
        
        header_frame = ttk.Frame(main_frame); header_frame.pack(fill=tk.X, pady=(0, 20))
        
        header_left = ttk.Frame(header_frame); header_left.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(header_left, text="Système de Pesage", style='Header.TLabel').pack(anchor='w')
        ttk.Label(header_left, text=f"Utilisateur: {self.current_user}", font=('Segoe UI', 11, 'bold')).pack(anchor='w')

        header_right = ttk.Frame(header_frame); header_right.pack(side=tk.RIGHT)
        
        scale_frame = ttk.LabelFrame(header_right, text="Pesage Actuel", padding=15); scale_frame.pack(side=tk.LEFT, padx=20)
        self.scale_display = ttk.Label(scale_frame, textvariable=self.current_weight, style='Scale.TLabel'); self.scale_display.pack(side=tk.LEFT, expand=True, padx=10)
        capture_buttons_frame = ttk.Frame(scale_frame, style='TFrame'); capture_buttons_frame.pack(side=tk.LEFT, padx=10)
        self.capture_btn_1 = ttk.Button(capture_buttons_frame, text="Capturer Poids 1", style='Success.TButton', command=self.capture_weight_1_on_active_tab); self.capture_btn_1.pack(fill=tk.X, pady=5)
        self.capture_btn_2 = ttk.Button(capture_buttons_frame, text="Capturer Poids 2", style='Info.TButton', command=self.capture_weight_2_on_active_tab); self.capture_btn_2.pack(fill=tk.X, pady=5)

        conn_frame = ttk.Frame(header_right); conn_frame.pack(side=tk.LEFT, fill='y', padx=10)
        ttk.Label(conn_frame, text="Port COM:").pack(pady=(5,0))
        self.com_port_entry = ttk.Entry(conn_frame, width=10); self.com_port_entry.insert(0, "COM3"); self.com_port_entry.pack()
        self.connect_btn = ttk.Button(conn_frame, text="Connecter", command=self.toggle_connection, style='Success.TButton'); self.connect_btn.pack(pady=5)
        self.status_label = ttk.Label(conn_frame, text="Status: Déconnecté", foreground=self.DANGER_COLOR); self.status_label.pack()

        self.notebook = ttk.Notebook(main_frame); self.notebook.pack(fill=tk.BOTH, expand=True, pady=(10,0)); self.notebook.bind("<<NotebookTabChanged>>", self.on_passage_type_change)
        
        bottom_bar = ttk.Frame(main_frame, padding=(0, 20, 0, 0)); bottom_bar.pack(fill=tk.X, side=tk.BOTTOM)
        ttk.Button(bottom_bar, text="Nouvelle Pesée (+)", style='Success.TButton', command=self.add_weighing_tab).pack(side=tk.LEFT, padx=5)
        
        if self.current_user == 'admin':
            ttk.Button(bottom_bar, text="Historique", style='Secondary.TButton', command=self.show_history_window).pack(side=tk.LEFT, padx=5)
            ttk.Button(bottom_bar, text="Rapports", style='Secondary.TButton', command=self.show_report_window).pack(side=tk.LEFT, padx=5)
            ttk.Button(bottom_bar, text="Importer Données", style='Secondary.TButton', command=self.show_importer_window).pack(side=tk.LEFT, padx=5)
            ttk.Button(bottom_bar, text="Gérer les Utilisateurs", style='Secondary.TButton', command=self.show_user_mgmt_window).pack(side=tk.LEFT, padx=5)

        self._initialize_ticket_counter(); self.add_weighing_tab()

    def _initialize_ticket_counter(self):
        try:
            cursor = self.db_conn.cursor(); cursor.execute("SELECT ticket_no FROM weighings ORDER BY CAST(ticket_no AS INTEGER) DESC LIMIT 1")
            last_ticket = cursor.fetchone()
            self.next_ticket_counter = int(last_ticket[0]) + 1 if last_ticket else 1000
        except: self.next_ticket_counter = 1000

    def add_weighing_tab(self):
        tab_frame = WeighingTab(self.notebook, self); next_ticket = str(self.next_ticket_counter)
        self.notebook.add(tab_frame, text=f"Ticket #{next_ticket}"); self.notebook.select(tab_frame)
        tab_frame.entries['ticket_no'].config(state='normal'); tab_frame.entries['ticket_no'].insert(0, next_ticket); tab_frame.entries['ticket_no'].config(state='readonly')
        self.next_ticket_counter += 1; self.on_passage_type_change()
        
    def get_active_tab(self):
        try: return self.notebook.nametowidget(self.notebook.select()) if self.notebook.select() else None
        except tk.TclError: return None

    def on_passage_type_change(self, event=None):
        active_tab = self.get_active_tab()
        if not active_tab: self.capture_btn_1.config(text="Capturer Poids 1"); self.capture_btn_2.config(text="Capturer Poids 2"); return
        passage_type = active_tab.type_passage_var.get()
        if passage_type == "Réception": self.capture_btn_1.config(text="Capturer Poids 1 (Brut)"); self.capture_btn_2.config(text="Capturer Poids 2 (Tare)")
        else: self.capture_btn_1.config(text="Capturer Poids 1 (Tare)"); self.capture_btn_2.config(text="Capturer Poids 2 (Brut)")

    def capture_weight_1_on_active_tab(self):
        active_tab = self.get_active_tab()
        if not active_tab: messagebox.showwarning("Aucun Onglet", "Veuillez créer un onglet de pesée."); return
        if active_tab.type_passage_var.get() == "Réception": active_tab.capture_gross()
        else: active_tab.capture_tare()

    def capture_weight_2_on_active_tab(self):
        active_tab = self.get_active_tab()
        if not active_tab: messagebox.showwarning("Aucun Onglet", "Veuillez créer un onglet de pesée."); return
        if active_tab.type_passage_var.get() == "Réception": active_tab.capture_tare()
        else: active_tab.capture_gross()

    def update_combobox_values(self, target_tab=None):
        combobox_fields_map = {"produit": "produit", "vehicule": "vehicule", "chauffeur": "chauffeur", "lieu_charge": "lieu_charge", "lieu_decharge": "lieu_decharge", "client": "client", "license_plate": "license_plate"}
        cursor = self.db_conn.cursor()
        for key, db_column in combobox_fields_map.items():
            try:
                cursor.execute(f"SELECT DISTINCT {db_column} FROM weighings WHERE {db_column} IS NOT NULL AND {db_column} != ''")
                values = [row[0] for row in cursor.fetchall()]
                if target_tab: target_tab.entries[key]['values'] = values
            except sqlite3.Error as e: print(f"Could not update combobox for {key}: {e}")

    def save_record(self, tab_instance):
        data = {key: widget.get() for key, widget in tab_instance.entries.items()}
        if not data.get('ticket_no'): messagebox.showwarning("Input Error", "Le champ 'Ticket N°' est obligatoire."); return
        data['recorded_at'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S"); data['operator'] = self.current_user
        try:
            cursor = self.db_conn.cursor()
            query = """INSERT INTO weighings (ticket_no, date_pesee_1, date_pesee_2, produit, vehicule, chauffeur, lieu_charge, lieu_decharge, client, poids_brut, poids_tare, poids_net, recorded_at, operator, license_plate, type_passage) 
                       VALUES (:ticket_no, :date_pesee_1, :date_pesee_2, :produit, :vehicule, :chauffeur, :lieu_charge, :lieu_decharge, :client, :poids_brut, :poids_tare, :poids_net, :recorded_at, :operator, :license_plate, :type_passage)"""
            cursor.execute(query, data); self.db_conn.commit()
            self.show_post_save_options(data); tab_instance.close_tab()
            for tab_id in self.notebook.tabs(): self.update_combobox_values(self.notebook.nametowidget(tab_id))
        except sqlite3.IntegrityError: messagebox.showerror("Database Error", f"Le Ticket N° '{data['ticket_no']}' existe déjà.")
        except sqlite3.Error as e: messagebox.showerror("Database Error", f"Failed to save record: {e}")

    def on_closing(self):
        if self.is_reading: self.disconnect_serial()
        if self.db_conn: self.db_conn.close()
        self.root.destroy()
    
    def generate_pdf(self, record_data, filepath):
        """Delegates PDF generation to the PdfGenerator class."""
        self.pdf_generator.generate_pdf(record_data, filepath)

    def show_user_mgmt_window(self):
        if self.user_mgmt_window and self.user_mgmt_window.winfo_exists(): self.user_mgmt_window.lift(); return
        self.user_mgmt_window = tk.Toplevel(self.root); self.user_mgmt_window.title("Gestion des Utilisateurs"); self.user_mgmt_window.geometry("600x400"); self.user_mgmt_window.grab_set()
        list_frame = ttk.LabelFrame(self.user_mgmt_window, text="Utilisateurs Existants", padding=10); list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.user_tree = ttk.Treeview(list_frame, columns=("username",), show="headings"); self.user_tree.heading("username", text="Nom d'utilisateur"); self.user_tree.pack(fill=tk.BOTH, expand=True); self.load_users()
        mgmt_frame = ttk.Frame(self.user_mgmt_window, padding=10); mgmt_frame.pack(fill=tk.X)
        add_frame = ttk.LabelFrame(mgmt_frame, text="Ajouter un Nouvel Utilisateur", padding=10); add_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Label(add_frame, text="Nom d'utilisateur:").grid(row=0, column=0, sticky=tk.W); new_user_entry = ttk.Entry(add_frame); new_user_entry.grid(row=0, column=1, sticky=tk.EW, padx=5)
        ttk.Label(add_frame, text="Mot de passe:").grid(row=1, column=0, sticky=tk.W); new_pass_entry = ttk.Entry(add_frame, show="*"); new_pass_entry.grid(row=1, column=1, sticky=tk.EW, padx=5); add_frame.columnconfigure(1, weight=1)
        ttk.Button(add_frame, text="Ajouter", style='Success.TButton', command=lambda: self.add_user(new_user_entry.get(), new_pass_entry.get())).grid(row=2, column=0, columnspan=2, pady=10)
        ttk.Button(mgmt_frame, text="Supprimer l'Utilisateur\nSélectionné", style='Danger.TButton', command=self.delete_selected_user).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    def load_users(self):
        for item in self.user_tree.get_children(): self.user_tree.delete(item)
        cursor = self.db_conn.cursor(); cursor.execute("SELECT username FROM users ORDER BY username")
        for row in cursor.fetchall(): self.user_tree.insert("", tk.END, values=row)
    def add_user(self, username, password):
        if not username or not password: messagebox.showerror("Erreur", "Le nom d'utilisateur et le mot de passe ne peuvent pas être vides.", parent=self.user_mgmt_window); return
        try:
            cursor = self.db_conn.cursor(); cursor.execute("INSERT INTO users (username, password_hash) VALUES (?, ?)", (username, self._hash_password(password))); self.db_conn.commit()
            messagebox.showinfo("Succès", f"L'utilisateur '{username}' a été ajouté.", parent=self.user_mgmt_window); self.load_users()
        except sqlite3.IntegrityError: messagebox.showerror("Erreur", f"L'utilisateur '{username}' existe déjà.", parent=self.user_mgmt_window)
        except sqlite3.Error as e: messagebox.showerror("Erreur de base de données", f"Impossible d'ajouter l'utilisateur: {e}", parent=self.user_mgmt_window)
    def delete_selected_user(self):
        selected_items = self.user_tree.selection()
        if not selected_items: messagebox.showwarning("Aucune sélection", "Veuillez sélectionner un utilisateur à supprimer.", parent=self.user_mgmt_window); return
        username = self.user_tree.item(selected_items[0])['values'][0]
        if username == 'admin': messagebox.showerror("Action Interdite", "Le compte 'admin' ne peut pas être supprimé.", parent=self.user_mgmt_window); return
        if messagebox.askyesno("Confirmer", f"Êtes-vous sûr de vouloir supprimer l'utilisateur '{username}'?", parent=self.user_mgmt_window):
            try:
                cursor = self.db_conn.cursor(); cursor.execute("DELETE FROM users WHERE username = ?", (username,)); self.db_conn.commit()
                messagebox.showinfo("Succès", f"L'utilisateur '{username}' a été supprimé.", parent=self.user_mgmt_window); self.load_users()
            except sqlite3.Error as e: messagebox.showerror("Erreur de base de données", f"Impossible de supprimer l'utilisateur: {e}", parent=self.user_mgmt_window)
    def show_importer_window(self):
        if self.importer_window and self.importer_window.winfo_exists(): self.importer_window.lift(); return
        self.importer_window = tk.Toplevel(self.root); self.importer_window.title("Importer des Données"); self.importer_window.geometry("600x250"); self.importer_window.grab_set()
        frame = ttk.Frame(self.importer_window, padding=20); frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frame, text="Type de fichier:").grid(row=0, column=0, sticky=tk.W, pady=5)
        file_type_combo = ttk.Combobox(frame, values=["Fichier SQLite (.db)", "Fichier dBase (.dbf)", "Fichier CSV"], state="readonly"); file_type_combo.grid(row=0, column=1, columnspan=2, sticky=tk.EW, pady=5); file_type_combo.set("Fichier SQLite (.db)")
        ttk.Label(frame, text="Chemin du fichier:").grid(row=1, column=0, sticky=tk.W, pady=5)
        file_path_entry = ttk.Entry(frame, width=50); file_path_entry.grid(row=1, column=1, sticky=tk.EW, pady=5)
        ttk.Button(frame, text="...", command=lambda: self.browse_file(file_path_entry, file_type_combo.get())).grid(row=1, column=2, sticky=tk.W, padx=5)
        progress_bar = ttk.Progressbar(frame, orient='horizontal', mode='determinate'); progress_bar.grid(row=2, column=0, columnspan=3, sticky=tk.EW, pady=10)
        ttk.Button(frame, text="Démarrer l'importation", style='Info.TButton', command=lambda: self.start_import(file_path_entry.get(), file_type_combo.get(), progress_bar)).grid(row=3, column=0, columnspan=3, pady=10)
    def browse_file(self, entry_widget, file_type):
        filetypes = [("dBase files", "*.dbf")] if "dBase" in file_type else [("CSV files", "*.csv")] if "CSV" in file_type else [("SQLite files", "*.db")] if "SQLite" in file_type else [("All files", "*.*")]
        filepath = filedialog.askopenfilename(title="Sélectionner le fichier", filetypes=filetypes)
        if filepath: entry_widget.delete(0, tk.END); entry_widget.insert(0, filepath)
    def start_import(self, filepath, file_type, progress_bar):
        if not os.path.exists(filepath): messagebox.showerror("Erreur", "Le fichier spécifié n'existe pas."); return
        threading.Thread(target=self._run_import_logic, args=(filepath, file_type, progress_bar), daemon=True).start()
    def _run_import_logic(self, filepath, file_type, progress_bar):
        try:
            records = self._read_dbf(filepath) if "dBase" in file_type else self._read_csv(filepath) if "CSV" in file_type else self._read_db(filepath) if "SQLite" in file_type else []
            if not records: messagebox.showinfo("Information", "Aucun enregistrement à importer trouvé."); return
            cursor = self.db_conn.cursor(); total_records = len(records); progress_bar['maximum'] = total_records
            inserted_count, skipped_count = 0, 0
            for i, rec in enumerate(records):
                try:
                    query = "INSERT OR IGNORE INTO weighings (ticket_no, date_pesee_1, date_pesee_2, produit, vehicule, chauffeur, lieu_charge, lieu_decharge, client, poids_brut, poids_tare, poids_net, license_plate, recorded_at, operator) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                    rec_list = list(rec)
                    rec_list.extend([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "import"])
                    cursor.execute(query, rec_list)
                    if cursor.rowcount > 0: inserted_count += 1
                    else: skipped_count += 1
                except (sqlite3.Error, IndexError) as e: print(f"Skipping record due to error: {e}, Record: {rec}"); skipped_count += 1
                progress_bar['value'] = i + 1; self.importer_window.update_idletasks()
            self.db_conn.commit(); messagebox.showinfo("Importation Terminée", f"Importation terminée.\n\nEnregistrements ajoutés: {inserted_count}\nEnregistrements ignorés: {skipped_count}")
        except Exception as e: messagebox.showerror("Erreur d'importation", f"Une erreur s'est produite: {e}")
        finally: progress_bar['value'] = 0
    def _read_dbf(self, filepath):
        records = []; table = dbf.Table(filepath, codepage='cp1252'); table.open(dbf.READ_ONLY)
        for record in table: records.append(list(record))
        table.close(); return records
    def _read_csv(self, filepath):
        records = []
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            reader = csv.reader(f); next(reader, None)
            for row in reader: records.append(row)
        return records
    def _read_db(self, filepath):
        records = []
        try:
            conn_old = sqlite3.connect(filepath); cursor_old = conn_old.cursor()
            cursor_old.execute("SELECT ticket_no, date_pesee_1, date_pesee_2, produit, vehicule, chauffeur, lieu_charge, lieu_decharge, client, poids_brut, poids_tare, poids_net, license_plate FROM weighings")
            records = cursor_old.fetchall(); conn_old.close()
        except sqlite3.Error as e: messagebox.showerror("Erreur d'importation DB", f"Impossible de lire la base de données SQLite: {e}")
        return records
    def show_report_window(self):
        if self.report_window and self.report_window.winfo_exists(): self.report_window.lift(); return
        self.report_window = tk.Toplevel(self.root); self.report_window.title("Générateur de Rapports"); self.report_window.geometry("950x700")
        controls_frame = ttk.Frame(self.report_window, padding=10); controls_frame.pack(fill=tk.X)
        ttk.Label(controls_frame, text="Type de Rapport:").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        report_type_combo = ttk.Combobox(controls_frame, values=["Résumé par Produit", "Historique par Produit", "Historique par Véhicule", "Historique par Client"], state="readonly"); report_type_combo.grid(row=0, column=1, padx=5, pady=5, sticky=tk.EW); report_type_combo.set("Résumé par Produit")
        ttk.Label(controls_frame, text="Terme de Recherche:").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        search_term_entry = ttk.Entry(controls_frame); search_term_entry.grid(row=0, column=3, padx=5, pady=5, sticky=tk.EW)
        ttk.Label(controls_frame, text="Date de début:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        start_date_entry = DateEntry(controls_frame, date_pattern='dd/mm/yyyy', width=12); start_date_entry.grid(row=1, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Label(controls_frame, text="Date de fin:").grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        end_date_entry = DateEntry(controls_frame, date_pattern='dd/mm/yyyy', width=12); end_date_entry.grid(row=1, column=3, padx=5, pady=5, sticky=tk.W)
        controls_frame.columnconfigure(1, weight=1); controls_frame.columnconfigure(3, weight=1)
        ttk.Button(controls_frame, text="Générer Rapport", style='Info.TButton', command=lambda: self.generate_report(report_type_combo.get(), search_term_entry.get(), start_date_entry.get_date(), end_date_entry.get_date())).grid(row=2, column=0, columnspan=4, pady=10)
        results_frame = ttk.LabelFrame(self.report_window, text="Résumé du Rapport", padding=10); results_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.report_tree = ttk.Treeview(results_frame); self.report_tree.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar = ttk.Scrollbar(results_frame, orient="vertical", command=self.report_tree.yview); scrollbar.pack(side=tk.RIGHT, fill="y"); self.report_tree.configure(yscrollcommand=scrollbar.set)
        self.report_total_label = ttk.Label(self.report_window, text="", font=('Segoe UI', 11, 'bold')); self.report_total_label.pack(pady=5, padx=10, anchor='e')
        export_frame = ttk.Frame(self.report_window, padding=10); export_frame.pack(pady=10)
        ttk.Button(export_frame, text="Exporter en PDF", style='Success.TButton', command=self.export_report_to_pdf).pack(side=tk.LEFT, padx=5)
        ttk.Button(export_frame, text="Exporter en Excel", style='Success.TButton', command=self.export_report_to_excel).pack(side=tk.LEFT, padx=5)

    def generate_report(self, report_type, search_term, start_date, end_date):
        for item in self.report_tree.get_children(): self.report_tree.delete(item)
        self.report_tree["columns"] = []; self.report_total_label.config(text="")
        self.last_report_data, self.last_report_headers = None, None
        start_date_str, end_date_str = start_date.strftime('%Y-%m-%d 00:00:00'), end_date.strftime('%Y-%m-%d 23:59:59')
        try:
            cursor = self.db_conn.cursor()
            if report_type == "Résumé par Produit":
                self.last_report_headers = ["Produit", "Nombre de Tickets", "Poids Net Total (Kg)"]
                query, params = "SELECT produit, COUNT(id), SUM(poids_net) FROM weighings WHERE recorded_at BETWEEN ? AND ? GROUP BY produit ORDER BY produit", (start_date_str, end_date_str)
            else:
                if not search_term: messagebox.showwarning("Terme manquant", "Veuillez entrer un terme de recherche.", parent=self.report_window); return
                column = {"Historique par Produit": "produit", "Historique par Véhicule": "license_plate", "Historique par Client": "client"}[report_type]
                self.last_report_headers = ["Ticket", "Date", "Produit", "Véhicule", "Client", "Brut", "Tare", "Net"]
                query, params = f"SELECT ticket_no, recorded_at, produit, vehicule, client, poids_brut, poids_tare, poids_net FROM weighings WHERE {column} LIKE ? AND recorded_at BETWEEN ? AND ? ORDER BY id", (f"%{search_term}%", start_date_str, end_date_str)
            
            cursor.execute(query, params); self.last_report_data = cursor.fetchall()
            self.report_tree["columns"] = self.last_report_headers; self.report_tree.column("#0", width=0, stretch=tk.NO)
            for header in self.last_report_headers: self.report_tree.column(header, anchor=tk.W, width=120); self.report_tree.heading(header, text=header, anchor=tk.W)
            
            if not self.last_report_data: self.report_tree.insert(parent="", index="end", text="", values=("Aucune donnée trouvée.",)); return
            
            grand_total_net = 0
            for row in self.last_report_data:
                formatted_row = [f"{item:.2f}" if isinstance(item, float) else item for item in row]
                self.report_tree.insert(parent="", index="end", values=formatted_row)
                net_idx = self.last_report_headers.index("Net") if "Net" in self.last_report_headers else self.last_report_headers.index("Poids Net Total (Kg)") if "Poids Net Total (Kg)" in self.last_report_headers else -1
                if net_idx != -1 and row[net_idx] is not None: grand_total_net += float(row[net_idx])
            self.report_total_label.config(text=f"Total Net Général: {grand_total_net:,.2f} Kg")
        except sqlite3.Error as e: messagebox.showerror("Erreur de base de données", f"Impossible de générer le rapport: {e}")

    def export_report_to_pdf(self):
        if not self.last_report_data or not self.last_report_headers: messagebox.showwarning("Rapport Vide", "Veuillez d'abord générer un rapport.", parent=self.report_window if self.report_window else self.root); return
        title = self.report_window.title() if self.report_window else "Rapport de Pesage"
        self.pdf_generator.export_report_to_pdf(self.last_report_headers, self.last_report_data, title)

    def export_report_to_excel(self):
        if not self.last_report_data: messagebox.showwarning("Rapport Vide", "Veuillez d'abord générer un rapport.", parent=self.report_window); return
        filepath = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx")], initialfile="Rapport_de_Pesage.xlsx", title="Enregistrer le Rapport Excel")
        if not filepath: return
        try:
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Rapport de Pesage"
            ws.append(self.last_report_headers)
            for row in self.last_report_data: ws.append(row)
            wb.save(filepath)
            messagebox.showinfo("Succès", f"Rapport Excel enregistré avec succès:\n{filepath}", parent=self.report_window)
        except Exception as e: messagebox.showerror("Erreur Excel", f"Impossible de générer le fichier Excel: {e}", parent=self.report_window)

    def show_history_window(self):
        if self.history_window and self.history_window.winfo_exists(): self.history_window.lift(); return
        self.history_window = tk.Toplevel(self.root); self.history_window.title("Historique des Pesées"); self.history_window.geometry("900x600")
        search_frame = ttk.Frame(self.history_window, padding=10); search_frame.pack(fill=tk.X)
        ttk.Label(search_frame, text="Rechercher:").pack(side=tk.LEFT, padx=(0, 5))
        search_entry = ttk.Entry(search_frame); search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(search_frame, text="Chercher", command=lambda: self.search_records(search_entry.get())).pack(side=tk.LEFT, padx=5)
        ttk.Button(search_frame, text="Actualiser", command=self.search_records).pack(side=tk.LEFT)
        tree_frame = ttk.Frame(self.history_window, padding=10); tree_frame.pack(fill=tk.BOTH, expand=True)
        columns = ("id", "ticket_no", "date_pesee_1", "vehicule", "produit", "poids_net")
        self.history_tree = ttk.Treeview(tree_frame, columns=columns, show="headings")
        for col, width in [("id", 50), ("ticket_no", 100), ("date_pesee_1", 150), ("vehicule", 150), ("produit", 150), ("poids_net", 100)]:
            self.history_tree.heading(col, text=col.replace('_', ' ').title()); self.history_tree.column(col, width=width, anchor=tk.CENTER if col in ["id", "ticket_no"] else tk.E if "poids" in col else tk.W)
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.history_tree.yview); self.history_tree.configure(yscroll=scrollbar.set); scrollbar.pack(side=tk.RIGHT, fill=tk.Y); self.history_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        action_frame = ttk.Frame(self.history_window, padding=10); action_frame.pack(fill=tk.X)
        ttk.Button(action_frame, text="Ré-imprimer", command=self.reprint_selected_ticket).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Modifier", style='Info.TButton', command=self.edit_selected_ticket).pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Supprimer", style='Danger.TButton', command=self.delete_selected_ticket).pack(side=tk.LEFT, padx=5)
        self.search_records()
    def search_records(self, query=""):
        for item in self.history_tree.get_children(): self.history_tree.delete(item)
        cursor = self.db_conn.cursor()
        if not query:
            cursor.execute("SELECT id, ticket_no, date_pesee_1, vehicule, produit, poids_net FROM weighings ORDER BY id DESC")
        else:
            search_term = f"%{query}%"
            cursor.execute("SELECT id, ticket_no, date_pesee_1, vehicule, produit, poids_net FROM weighings WHERE ticket_no LIKE ? OR vehicule LIKE ? OR produit LIKE ? ORDER BY id DESC", (search_term, search_term, search_term))
        for row in cursor.fetchall(): self.history_tree.insert("", tk.END, values=row)
    def _get_selected_record_data(self):
        selected_items = self.history_tree.selection()
        if not selected_items: messagebox.showwarning("Aucune sélection", "Veuillez sélectionner un ticket dans la liste."); return None
        record_id = self.history_tree.item(selected_items[0])['values'][0]
        cursor = self.db_conn.cursor(); cursor.execute("SELECT * FROM weighings WHERE id = ?", (record_id,)); record = cursor.fetchone()
        if not record: messagebox.showerror("Erreur", "Impossible de trouver le ticket."); return None
        return dict(zip([desc[0] for desc in cursor.description], record))
    def reprint_selected_ticket(self):
        record_data = self._get_selected_record_data()
        if record_data: self.show_post_save_options(record_data)
    def delete_selected_ticket(self):
        record_data = self._get_selected_record_data()
        if not record_data: return
        if messagebox.askyesno("Confirmer", f"Supprimer le ticket N° {record_data['ticket_no']}?"):
            try:
                cursor = self.db_conn.cursor(); cursor.execute("DELETE FROM weighings WHERE id = ?", (record_data['id'],)); self.db_conn.commit()
                messagebox.showinfo("Succès", "Le ticket a été supprimé."); self.search_records()
            except sqlite3.Error as e: messagebox.showerror("Erreur DB", f"Impossible de supprimer: {e}")
    def edit_selected_ticket(self):
        if self.edit_window and self.edit_window.winfo_exists(): self.edit_window.lift(); return
        record_data = self._get_selected_record_data()
        if not record_data: return
        self.edit_window = tk.Toplevel(self.root); self.edit_window.title(f"Modifier Ticket N° {record_data['ticket_no']}"); self.edit_window.geometry("500x450"); self.edit_window.grab_set()
        frame = ttk.Frame(self.edit_window, padding=20); frame.pack(fill=tk.BOTH, expand=True)
        editable_fields = ["ticket_no", "produit", "vehicule", "chauffeur", "lieu_charge", "lieu_decharge", "client", "poids_brut", "poids_tare"]
        edit_entries = {}
        for i, field in enumerate(editable_fields):
            ttk.Label(frame, text=f"{field.replace('_', ' ').capitalize()}:").grid(row=i, column=0, sticky=tk.W, pady=2)
            entry = ttk.Entry(frame, width=40); entry.grid(row=i, column=1, sticky=tk.EW, pady=2)
            entry.insert(0, record_data.get(field, '')); edit_entries[field] = entry
        frame.columnconfigure(1, weight=1)
        ttk.Button(frame, text="Sauvegarder", style='Success.TButton', command=lambda: self.save_edits(record_data['id'], edit_entries)).grid(row=len(editable_fields), column=0, columnspan=2, pady=20)
    def save_edits(self, record_id, edit_entries):
        updated_data = {key: entry.get() for key, entry in edit_entries.items()}
        try:
            brut, tare = float(updated_data.get('poids_brut', 0)), float(updated_data.get('poids_tare', 0))
            updated_data['poids_net'] = abs(brut - tare)
        except (ValueError, TypeError): messagebox.showerror("Erreur de format", "Les poids doivent être des nombres."); return
        try:
            cursor = self.db_conn.cursor()
            query = "UPDATE weighings SET ticket_no=?, produit=?, vehicule=?, chauffeur=?, lieu_charge=?, lieu_decharge=?, client=?, poids_brut=?, poids_tare=?, poids_net=? WHERE id = ?"
            values = (updated_data['ticket_no'], updated_data['produit'], updated_data['vehicule'], updated_data['chauffeur'], updated_data['lieu_charge'], updated_data['lieu_decharge'], updated_data['client'], updated_data['poids_brut'], updated_data['poids_tare'], updated_data['poids_net'], record_id)
            cursor.execute(query, values); self.db_conn.commit()
            messagebox.showinfo("Succès", "Modifications enregistrées."); self.edit_window.destroy(); self.search_records()
        except sqlite3.Error as e: messagebox.showerror("Erreur DB", f"Impossible d'enregistrer: {e}")
    def show_post_save_options(self, record_data):
        options_window = tk.Toplevel(self.root); options_window.title("Action pour Ticket"); options_window.geometry("400x200"); options_window.transient(self.root); options_window.grab_set()
        main_frame = ttk.Frame(options_window, padding=20); main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text=f"Ticket {record_data.get('ticket_no', 'N/A')}", font=('Segoe UI', 12, 'bold')).pack(pady=(0, 20))
        button_frame = ttk.Frame(main_frame); button_frame.pack(fill=tk.X, expand=True)
        ttk.Button(button_frame, text="Télécharger en PDF", style='Info.TButton', command=lambda: self.download_pdf(record_data, options_window)).pack(side=tk.LEFT, expand=True, padx=5)
        ttk.Button(button_frame, text="Imprimer", style='Success.TButton', command=lambda: self.print_ticket(record_data, options_window)).pack(side=tk.LEFT, expand=True, padx=5)
    def download_pdf(self, record_data, window_to_close):
        window_to_close.destroy()
        filepath = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF Documents", "*.pdf")], initialfile=f"Ticket_{record_data.get('ticket_no', 'NA')}.pdf", title="Enregistrer le ticket PDF")
        if filepath: self.generate_pdf(record_data, filepath); messagebox.showinfo("Succès", f"PDF généré avec succès à:\n{filepath}")
    def print_ticket(self, record_data, window_to_close):
        window_to_close.destroy()
        try:
            fd, filepath = tempfile.mkstemp(suffix=".pdf"); os.close(fd) 
            self.generate_pdf(record_data, filepath)
            if os.name == 'nt': os.startfile(filepath, "print")
            elif sys.platform == "darwin": subprocess.run(["lpr", filepath], check=True)
            else: subprocess.run(["lp", filepath], check=True)
        except FileNotFoundError: messagebox.showerror("Erreur d'impression", "Commande d'impression non trouvée.")
        except Exception as e: messagebox.showerror("Erreur d'impression", f"Impossible d'imprimer le fichier.\nErreur: {e}")
    def toggle_connection(self):
        if self.serial_port and self.serial_port.is_open: self.disconnect_serial()
        else: self.connect_serial()
    def connect_serial(self):
        com_port = self.com_port_entry.get()
        try:
            self.serial_port = serial.Serial(com_port, 9600, timeout=1)
            self.is_reading = True
            self.serial_thread = threading.Thread(target=self.read_from_port, daemon=True); self.serial_thread.start()
            self.status_label.config(text="Status: Connecté", foreground=self.SUCCESS_COLOR)
            self.connect_btn.config(text="Déconnecter", style='Danger.TButton')
        except serial.SerialException as e: messagebox.showerror("Connection Error", f"Failed to connect to {com_port}: {e}")
    def disconnect_serial(self):
        if self.serial_port and self.serial_port.is_open:
            self.is_reading = False; time.sleep(0.2); self.serial_port.close(); self.serial_port = None
            self.status_label.config(text="Status: Déconnecté", foreground=self.DANGER_COLOR)
            self.connect_btn.config(text="Connecter", style='Success.TButton')
            self.current_weight.set(0.0)
    def read_from_port(self):
        """Reads data from the serial port in a loop. This version is more robust."""
        while self.is_reading:
            if not self.serial_port or not self.serial_port.is_open: break
            try:
                line = self.serial_port.readline().decode('utf-8', errors='ignore').strip()
                if line:
                    match = re.search(r'[-+]?\s*\d+[\s\d,.]*\d+', line)
                    if match:
                        cleaned_number_str = match.group(0).replace(' ', '').replace(',', '.')
                        weight = float(cleaned_number_str)
                        self.current_weight.set(round(weight, 2))
            except serial.SerialException as e: print(f"Serial port error: {e}. Disconnecting."); self.disconnect_serial(); break
            except (ValueError, TypeError): pass
            except Exception as e: print(f"An error occurred while reading from port: {e}")
            time.sleep(0.1)

if __name__ == "__main__":
    root = tk.Tk()
    app = WeighbridgeApp(root)
    root.mainloop()
