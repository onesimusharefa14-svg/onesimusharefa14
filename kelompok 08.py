# Affine Cipher - Professional Modern GUI Application
# Supports text input, Word files, Excel files
# No database required

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import math
from pathlib import Path
import os

# Try to import optional libraries for file handling
try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from openpyxl import Workbook, load_workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


# ============================================================================
# AFFINE CIPHER FUNCTIONS
# ============================================================================

def mod_inverse(a, m):
    """Menghitung invers modula dari a mod m"""
    a = a % m
    for x in range(1, m):
        if (a * x) % m == 1:
            return x
    return None


def encrypt_affine(text, a, b):
    """Enkripsi teks menggunakan Affine Cipher"""
    if math.gcd(a, 26) != 1:
        raise ValueError("Key 'a' tidak valid: gcd(a, 26) harus = 1")
    
    hasil = ""
    for char in text:
        if char.isalpha():
            x = ord(char.upper()) - 65
            e = (a * x + b) % 26
            hasil += chr(e + 65) if char.isupper() else chr(e + 65).lower()
        else:
            hasil += char
    return hasil


def decrypt_affine(cipher_text, a, b):
    """Deskripsi teks menggunakan Affine Cipher"""
    a_inv = mod_inverse(a, 26)
    if a_inv is None:
        raise ValueError("Invers modula tidak ada")
    
    hasil = ""
    for char in cipher_text:
        if char.isalpha():
            y = ord(char.upper()) - 65
            d = (a_inv * (y - b)) % 26
            hasil += chr(d + 65) if char.isupper() else chr(d + 65).lower()
        else:
            hasil += char
    return hasil


def validate_key_a(a):
    """Validasi key 'a' harus coprime dengan 26"""
    try:
        a = int(a)
        if math.gcd(a, 26) != 1:
            return False, f"Key 'a' tidak valid. gcd({a}, 26) ≠ 1"
        return True, ""
    except:
        return False, "Key 'a' harus berupa angka"


def read_word_file(filepath):
    """Membaca teks dari file Word (.docx)"""
    if not DOCX_AVAILABLE:
        raise ImportError("Library 'python-docx' tidak terinstall")
    
    doc = Document(filepath)
    text = "\n".join([para.text for para in doc.paragraphs])
    return text


def read_excel_file(filepath):
    """Membaca teks dari file Excel (.xlsx)"""
    if not OPENPYXL_AVAILABLE:
        raise ImportError("Library 'openpyxl' tidak terinstall")
    
    wb = load_workbook(filepath)
    ws = wb.active
    text = ""
    for row in ws.iter_rows(values_only=True):
        for cell in row:
            if cell:
                text += str(cell) + " "
        text += "\n"
    return text.strip()


def save_to_word_file(text, filepath):
    """Menyimpan teks ke file Word (.docx)"""
    if not DOCX_AVAILABLE:
        raise ImportError("Library 'python-docx' tidak terinstall")
    
    doc = Document()
    doc.add_paragraph(text)
    doc.save(filepath)


def save_to_excel_file(text, filepath):
    """Menyimpan teks ke file Excel (.xlsx)"""
    if not OPENPYXL_AVAILABLE:
        raise ImportError("Library 'openpyxl' tidak terinstall")
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Result"
    
    rows = text.split("\n")
    for idx, row_text in enumerate(rows, 1):
        ws[f'A{idx}'] = row_text
    
    wb.save(filepath)


# ============================================================================
# GUI APPLICATION CLASS
# ============================================================================

class AffineCipherGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("🔐 Affine Cipher - Encryption & Decryption")
        self.root.geometry("1000x800")
        self.root.resizable(True, True)
        
        # Modern Color Palette - Contemporary Design
        self.bg_color = "#0f172a"              # Deep navy background
        self.secondary_bg = "#1e293b"          # Slightly lighter navy
        self.card_bg = "#1a2844"               # Card background
        self.primary_color = "#0ea5e9"         # Sky blue
        self.accent_color = "#06b6d4"          # Cyan accent
        self.success_color = "#10b981"         # Emerald green
        self.warning_color = "#f59e0b"         # Amber
        self.error_color = "#ef4444"           # Red
        self.text_color = "#f1f5f9"            # Light text
        self.muted_text = "#cbd5e1"            # Muted text
        self.border_color = "#334155"          # Border color
        
        self.root.configure(bg=self.bg_color)
        
        # Set window icon color and style
        self.root.configure(bg=self.bg_color)
        
        self.setup_styles()
        self.create_widgets()
        self.center_window()
        
    def center_window(self):
        """Center window on screen"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        
    def setup_styles(self):
        """Setup ttk styles untuk tampilan modern dengan custom colors"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Main background
        style.configure('TFrame', background=self.bg_color)
        style.configure('Card.TFrame', background=self.card_bg, 
                       relief='flat', borderwidth=0)
        
        # Labels
        style.configure('TLabel', background=self.bg_color, 
                       foreground=self.text_color, font=('Segoe UI', 10))
        style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'),
                       background=self.bg_color, foreground=self.primary_color)
        style.configure('Subtitle.TLabel', font=('Segoe UI', 12, 'bold'),
                       background=self.card_bg, foreground=self.primary_color)
        style.configure('Muted.TLabel', font=('Segoe UI', 9),
                       background=self.card_bg, foreground=self.muted_text)
        
        # Primary Button
        style.configure('Primary.TButton', font=('Segoe UI', 10, 'bold'),
                       background=self.primary_color, foreground='white')
        style.map('Primary.TButton',
                 background=[('active', self.accent_color), ('pressed', '#0284c7')])
        
        # Success Button
        style.configure('Success.TButton', font=('Segoe UI', 10, 'bold'),
                       background=self.success_color, foreground='white')
        style.map('Success.TButton',
                 background=[('active', '#059669'), ('pressed', '#047857')])
        
        # Secondary Button
        style.configure('Secondary.TButton', font=('Segoe UI', 10),
                       background=self.secondary_bg, foreground=self.text_color,
                       relief='solid', borderwidth=1)
        style.map('Secondary.TButton',
                 background=[('active', self.card_bg), ('pressed', self.secondary_bg)],
                 foreground=[('active', self.primary_color)])
        
        # Frame with border
        style.configure('BorderFrame.TFrame', background=self.card_bg,
                       relief='flat', borderwidth=2)
        
        # Notebook (Tabs)
        style.configure('TNotebook', background=self.bg_color, 
                       foreground=self.text_color, borderwidth=0)
        style.configure('TNotebook.Tab', padding=[20, 12], font=('Segoe UI', 10),
                       background=self.secondary_bg, foreground=self.muted_text)
        style.map('TNotebook.Tab', 
                 background=[('selected', self.card_bg), ('active', self.secondary_bg)],
                 foreground=[('selected', self.primary_color)])
        
        # LabelFrame
        style.configure('TLabelframe', background=self.card_bg, 
                       foreground=self.primary_color, font=('Segoe UI', 11, 'bold'),
                       relief='flat', borderwidth=0)
        style.configure('TLabelframe.Label', background=self.card_bg,
                       foreground=self.primary_color, font=('Segoe UI', 11, 'bold'))
        
        # Entry
        style.configure('TEntry', font=('Segoe UI', 10), 
                       fieldbackground=self.secondary_bg, foreground=self.text_color,
                       borderwidth=1, relief='solid')
        style.map('TEntry',
                 background=[('active', self.card_bg), ('focus', self.card_bg)],
                 foreground=[('active', self.primary_color)])
        
    def create_widgets(self):
        """Membuat semua widget GUI dengan desain modern"""
        # Main container
        main_container = tk.Frame(self.root, bg=self.bg_color)
        main_container.pack(fill=tk.BOTH, expand=True)
        
        # Header Frame
        header_frame = tk.Frame(main_container, bg=self.card_bg, height=100)
        header_frame.pack(fill=tk.X, padx=0, pady=0)
        header_frame.pack_propagate(False)
        
        # Header content
        header_content = tk.Frame(header_frame, bg=self.card_bg)
        header_content.pack(fill=tk.BOTH, expand=True, padx=30, pady=20)
        
        title_label = ttk.Label(header_content, text="🔐 AFFINE CIPHER KELOMPOK 08",
                               style='Title.TLabel')
        title_label.pack(anchor=tk.CENTER)
        
        subtitle_label = ttk.Label(header_content, 
                                  text="ONESIMUS HAREFA - 2302050024 | ENJEL DEBORA SILITONGA - 2302050014",
                                  style='Muted.TLabel')
        subtitle_label.pack(anchor=tk.CENTER, pady=(8, 0))
        
        # Separator
        separator = tk.Frame(main_container, height=1, bg=self.border_color)
        separator.pack(fill=tk.X, padx=0, pady=0)
        
        # Content area dengan padding yang konsisten
        content_frame = tk.Frame(main_container, bg=self.bg_color)
        content_frame.pack(fill=tk.BOTH, expand=True, padx=25, pady=25)
        
        # Create notebook (tabs)
        notebook = ttk.Notebook(content_frame)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # Tab 1: Text Processing
        text_tab = tk.Frame(notebook, bg=self.bg_color)
        notebook.add(text_tab, text="   📝 Text Input   ")
        self.create_text_tab(text_tab)
        
        # Tab 2: File Processing
        file_tab = tk.Frame(notebook, bg=self.bg_color)
        notebook.add(file_tab, text="   📁 File Processing   ")
        self.create_file_tab(file_tab)
        
    def create_text_tab(self, parent):
        """Tab untuk input teks dengan desain modern"""
        parent.configure(bg=self.bg_color)
        
        # Wrapper frame untuk content
        wrapper = tk.Frame(parent, bg=self.bg_color)
        wrapper.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        
        # ===== KEYS SECTION =====
        keys_frame = tk.Frame(wrapper, bg=self.card_bg, relief='solid', bd=1)
        keys_frame.pack(fill=tk.X, pady=(0, 15))
        keys_frame.configure(bg=self.card_bg, highlightthickness=0)
        
        keys_title = ttk.Label(keys_frame, text="🔑 Encryption Keys", 
                              style='Subtitle.TLabel')
        keys_title.pack(anchor=tk.W, padx=15, pady=(12, 10))
        
        # Keys input row
        keys_input_frame = tk.Frame(keys_frame, bg=self.card_bg)
        keys_input_frame.pack(fill=tk.X, padx=15, pady=(0, 12))
        
        # Key A
        key_a_label = ttk.Label(keys_input_frame, text="Key A:", 
                               style='Subtitle.TLabel')
        key_a_label.pack(side=tk.LEFT, padx=(0, 10))
        
        self.key_a_var = tk.StringVar(value="5")
        self.key_a_entry = ttk.Entry(keys_input_frame, textvariable=self.key_a_var, 
                                     width=8)
        self.key_a_entry.pack(side=tk.LEFT, padx=(0, 25))
        
        # Key B
        key_b_label = ttk.Label(keys_input_frame, text="Key B:", 
                               style='Subtitle.TLabel')
        key_b_label.pack(side=tk.LEFT, padx=(0, 10))
        
        self.key_b_var = tk.StringVar(value="8")
        self.key_b_entry = ttk.Entry(keys_input_frame, textvariable=self.key_b_var, 
                                     width=8)
        self.key_b_entry.pack(side=tk.LEFT)
        
        # Valid keys info
        valid_label = ttk.Label(keys_frame, text="Valid Key A: 1,3,5,7,9,11,15,17,19,21,23,25",
                               style='Muted.TLabel')
        valid_label.pack(anchor=tk.W, padx=15, pady=(0, 12))
        
        # ===== INPUT SECTION =====
        input_section = tk.Frame(wrapper, bg=self.bg_color)
        input_section.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        input_label = ttk.Label(input_section, text="✏️ Input Text", 
                               style='Subtitle.TLabel')
        input_label.pack(anchor=tk.W, pady=(0, 10))
        
        self.input_text = scrolledtext.ScrolledText(
            input_section, height=8, wrap=tk.WORD,
            bg=self.secondary_bg, fg=self.text_color,
            font=('Consolas', 10), insertbackground=self.primary_color,
            relief='solid', borderwidth=1
        )
        self.input_text.pack(fill=tk.BOTH, expand=True)
        self.input_text.insert(tk.END, "Masukkan teks untuk dienkripsi...")
        
        # ===== ACTION BUTTONS =====
        action_frame = tk.Frame(wrapper, bg=self.bg_color)
        action_frame.pack(fill=tk.X, pady=(0, 15))
        
        ttk.Button(action_frame, text="🔒 Encrypt", 
                  command=self.encrypt_text, style='Success.TButton').pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="🔓 Decrypt", 
                  command=self.decrypt_text, style='Primary.TButton').pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="🗑️ Clear", 
                  command=self.clear_input, style='Secondary.TButton').pack(side=tk.LEFT)
        
        # ===== OUTPUT SECTION =====
        output_section = tk.Frame(wrapper, bg=self.bg_color)
        output_section.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        output_label = ttk.Label(output_section, text="📤 Output Result", 
                                style='Subtitle.TLabel')
        output_label.pack(anchor=tk.W, pady=(0, 10))
        
        self.output_text = scrolledtext.ScrolledText(
            output_section, height=8, wrap=tk.WORD,
            bg=self.secondary_bg, fg=self.text_color,
            font=('Consolas', 10), insertbackground=self.primary_color,
            relief='solid', borderwidth=1
        )
        self.output_text.pack(fill=tk.BOTH, expand=True)
        
        # ===== SAVE BUTTONS =====
        save_frame = tk.Frame(wrapper, bg=self.bg_color)
        save_frame.pack(fill=tk.X)
        
        ttk.Button(save_frame, text="💾 Save as Word", 
                  command=self.save_output_word, style='Primary.TButton').pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(save_frame, text="💾 Save as Excel", 
                  command=self.save_output_excel, style='Primary.TButton').pack(side=tk.LEFT)
        
    def create_file_tab(self, parent):
        """Tab untuk pemrosesan file dengan desain modern"""
        parent.configure(bg=self.bg_color)
        
        # Wrapper frame untuk content
        wrapper = tk.Frame(parent, bg=self.bg_color)
        wrapper.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        
        # ===== FILE SELECTION SECTION =====
        file_frame = tk.Frame(wrapper, bg=self.card_bg, relief='solid', bd=1)
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        file_title = ttk.Label(file_frame, text="📂 Select Input File", 
                              style='Subtitle.TLabel')
        file_title.pack(anchor=tk.W, padx=15, pady=(12, 10))
        
        file_input_frame = tk.Frame(file_frame, bg=self.card_bg)
        file_input_frame.pack(fill=tk.X, padx=15, pady=(0, 12))
        
        self.file_path_var = tk.StringVar(value="No file selected")
        file_label = tk.Label(file_input_frame, textvariable=self.file_path_var,
                             bg=self.secondary_bg, fg=self.muted_text,
                             font=('Segoe UI', 9), padx=10, pady=6,
                             relief='solid', bd=1, anchor='w')
        file_label.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        
        ttk.Button(file_input_frame, text="🔍 Browse", 
                  command=self.select_file, style='Primary.TButton').pack(side=tk.LEFT)
        
        # ===== KEYS SECTION =====
        keys_frame = tk.Frame(wrapper, bg=self.card_bg, relief='solid', bd=1)
        keys_frame.pack(fill=tk.X, pady=(0, 15))
        
        keys_title = ttk.Label(keys_frame, text="🔑 Encryption Keys", 
                              style='Subtitle.TLabel')
        keys_title.pack(anchor=tk.W, padx=15, pady=(12, 10))
        
        keys_input = tk.Frame(keys_frame, bg=self.card_bg)
        keys_input.pack(fill=tk.X, padx=15, pady=(0, 12))
        
        ttk.Label(keys_input, text="Key A:", style='Subtitle.TLabel').pack(side=tk.LEFT, padx=(0, 10))
        self.file_key_a_var = tk.StringVar(value="5")
        ttk.Entry(keys_input, textvariable=self.file_key_a_var, width=8).pack(side=tk.LEFT, padx=(0, 25))
        
        ttk.Label(keys_input, text="Key B:", style='Subtitle.TLabel').pack(side=tk.LEFT, padx=(0, 10))
        self.file_key_b_var = tk.StringVar(value="8")
        ttk.Entry(keys_input, textvariable=self.file_key_b_var, width=8).pack(side=tk.LEFT)
        
        # ===== ACTION BUTTONS =====
        action_frame = tk.Frame(wrapper, bg=self.bg_color)
        action_frame.pack(fill=tk.X, pady=(0, 15))
        
        ttk.Button(action_frame, text="🔒 Encrypt File", 
                  command=self.encrypt_file, style='Success.TButton').pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="🔓 Decrypt File", 
                  command=self.decrypt_file, style='Primary.TButton').pack(side=tk.LEFT)
        
        # ===== PREVIEW SECTION =====
        preview_section = tk.Frame(wrapper, bg=self.bg_color)
        preview_section.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        preview_label = ttk.Label(preview_section, text="👁️ Preview & Result", 
                                 style='Subtitle.TLabel')
        preview_label.pack(anchor=tk.W, pady=(0, 10))
        
        self.file_output_text = scrolledtext.ScrolledText(
            preview_section, height=12, wrap=tk.WORD,
            bg=self.secondary_bg, fg=self.text_color,
            font=('Consolas', 10), insertbackground=self.primary_color,
            relief='solid', borderwidth=1
        )
        self.file_output_text.pack(fill=tk.BOTH, expand=True)
        
        # ===== SAVE BUTTONS =====
        save_frame = tk.Frame(wrapper, bg=self.bg_color)
        save_frame.pack(fill=tk.X)
        
        ttk.Button(save_frame, text="💾 Save as Word", 
                  command=self.save_file_result_word, style='Primary.TButton').pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(save_frame, text="💾 Save as Excel", 
                  command=self.save_file_result_excel, style='Primary.TButton').pack(side=tk.LEFT)
    
    # Text Tab Functions
    def encrypt_text(self):
        """Enkripsi teks dari input"""
        try:
            text = self.input_text.get("1.0", tk.END).strip()
            if not text or text == "Masukkan teks untuk dienkripsi...":
                messagebox.showwarning("Warning", "Silakan masukkan teks terlebih dahulu!")
                return
            
            a = int(self.key_a_var.get())
            b = int(self.key_b_var.get())
            
            is_valid, msg = validate_key_a(a)
            if not is_valid:
                messagebox.showerror("Error", msg)
                return
            
            result = encrypt_affine(text, a, b)
            self.output_text.delete("1.0", tk.END)
            self.output_text.insert(tk.END, result)
            messagebox.showinfo("Success", "Enkripsi berhasil!")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def decrypt_text(self):
        """Deskripsi teks dari input"""
        try:
            text = self.input_text.get("1.0", tk.END).strip()
            if not text or text == "Masukkan teks untuk dienkripsi...":
                messagebox.showwarning("Warning", "Silakan masukkan teks terlebih dahulu!")
                return
            
            a = int(self.key_a_var.get())
            b = int(self.key_b_var.get())
            
            is_valid, msg = validate_key_a(a)
            if not is_valid:
                messagebox.showerror("Error", msg)
                return
            
            result = decrypt_affine(text, a, b)
            self.output_text.delete("1.0", tk.END)
            self.output_text.insert(tk.END, result)
            messagebox.showinfo("Success", "Deskripsi berhasil!")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def clear_input(self):
        """Bersihkan input"""
        self.input_text.delete("1.0", tk.END)
        self.output_text.delete("1.0", tk.END)
    
    def save_output_word(self):
        """Simpan output ke file Word"""
        try:
            if not DOCX_AVAILABLE:
                messagebox.showerror("Error", "Library 'python-docx' tidak terinstall.\n"
                                    "Jalankan: pip install python-docx")
                return
            
            output = self.output_text.get("1.0", tk.END).strip()
            if not output:
                messagebox.showwarning("Warning", "Tidak ada output untuk disimpan!")
                return
            
            filepath = filedialog.asksaveasfilename(defaultextension=".docx",
                                                   filetypes=[("Word files", "*.docx"), ("All files", "*.*")])
            if filepath:
                save_to_word_file(output, filepath)
                messagebox.showinfo("Success", f"File berhasil disimpan:\n{filepath}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def save_output_excel(self):
        """Simpan output ke file Excel"""
        try:
            if not OPENPYXL_AVAILABLE:
                messagebox.showerror("Error", "Library 'openpyxl' tidak terinstall.\n"
                                    "Jalankan: pip install openpyxl")
                return
            
            output = self.output_text.get("1.0", tk.END).strip()
            if not output:
                messagebox.showwarning("Warning", "Tidak ada output untuk disimpan!")
                return
            
            filepath = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                   filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
            if filepath:
                save_to_excel_file(output, filepath)
                messagebox.showinfo("Success", f"File berhasil disimpan:\n{filepath}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    # File Tab Functions
    def select_file(self):
        """Pilih file Word atau Excel"""
        filepath = filedialog.askopenfilename(filetypes=[("Word files", "*.docx"), 
                                                         ("Excel files", "*.xlsx"),
                                                         ("All files", "*.*")])
        if filepath:
            self.file_path_var.set(filepath)
            self.selected_file = filepath
    
    def encrypt_file(self):
        """Enkripsi file"""
        try:
            if not hasattr(self, 'selected_file'):
                messagebox.showwarning("Warning", "Silakan pilih file terlebih dahulu!")
                return
            
            a = int(self.file_key_a_var.get())
            b = int(self.file_key_b_var.get())
            
            is_valid, msg = validate_key_a(a)
            if not is_valid:
                messagebox.showerror("Error", msg)
                return
            
            file_ext = Path(self.selected_file).suffix.lower()
            
            if file_ext == '.docx':
                if not DOCX_AVAILABLE:
                    raise ImportError("Library 'python-docx' tidak terinstall")
                text = read_word_file(self.selected_file)
            elif file_ext == '.xlsx':
                if not OPENPYXL_AVAILABLE:
                    raise ImportError("Library 'openpyxl' tidak terinstall")
                text = read_excel_file(self.selected_file)
            else:
                raise ValueError("Format file tidak didukung. Gunakan .docx atau .xlsx")
            
            result = encrypt_affine(text, a, b)
            self.file_output_text.delete("1.0", tk.END)
            self.file_output_text.insert(tk.END, result)
            self.current_result = result
            messagebox.showinfo("Success", "Enkripsi file berhasil!")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def decrypt_file(self):
        """Deskripsi file"""
        try:
            if not hasattr(self, 'selected_file'):
                messagebox.showwarning("Warning", "Silakan pilih file terlebih dahulu!")
                return
            
            a = int(self.file_key_a_var.get())
            b = int(self.file_key_b_var.get())
            
            is_valid, msg = validate_key_a(a)
            if not is_valid:
                messagebox.showerror("Error", msg)
                return
            
            file_ext = Path(self.selected_file).suffix.lower()
            
            if file_ext == '.docx':
                if not DOCX_AVAILABLE:
                    raise ImportError("Library 'python-docx' tidak terinstall")
                text = read_word_file(self.selected_file)
            elif file_ext == '.xlsx':
                if not OPENPYXL_AVAILABLE:
                    raise ImportError("Library 'openpyxl' tidak terinstall")
                text = read_excel_file(self.selected_file)
            else:
                raise ValueError("Format file tidak didukung. Gunakan .docx atau .xlsx")
            
            result = decrypt_affine(text, a, b)
            self.file_output_text.delete("1.0", tk.END)
            self.file_output_text.insert(tk.END, result)
            self.current_result = result
            messagebox.showinfo("Success", "Deskripsi file berhasil!")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def save_file_result_word(self):
        """Simpan hasil file ke Word"""
        try:
            if not DOCX_AVAILABLE:
                messagebox.showerror("Error", "Library 'python-docx' tidak terinstall.\n"
                                    "Jalankan: pip install python-docx")
                return
            
            if not hasattr(self, 'current_result'):
                messagebox.showwarning("Warning", "Tidak ada hasil untuk disimpan!")
                return
            
            filepath = filedialog.asksaveasfilename(defaultextension=".docx",
                                                   filetypes=[("Word files", "*.docx"), ("All files", "*.*")])
            if filepath:
                save_to_word_file(self.current_result, filepath)
                messagebox.showinfo("Success", f"File berhasil disimpan:\n{filepath}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")
    
    def save_file_result_excel(self):
        """Simpan hasil file ke Excel"""
        try:
            if not OPENPYXL_AVAILABLE:
                messagebox.showerror("Error", "Library 'openpyxl' tidak terinstall.\n"
                                    "Jalankan: pip install openpyxl")
                return
            
            if not hasattr(self, 'current_result'):
                messagebox.showwarning("Warning", "Tidak ada hasil untuk disimpan!")
                return
            
            filepath = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                   filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
            if filepath:
                save_to_excel_file(self.current_result, filepath)
                messagebox.showinfo("Success", f"File berhasil disimpan:\n{filepath}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error: {str(e)}")


# ============================================================================
# MAIN APPLICATION
# ============================================================================

if __name__ == "__main__":
    root = tk.Tk()
    app = AffineCipherGUI(root)
    root.mainloop()
