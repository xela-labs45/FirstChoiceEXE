import tkinter as tk
from tkinter import messagebox, ttk, filedialog
from docx import Document
from docx.shared import Cm
import os
import sys
import datetime
import threading

def get_resource_path(filename):
    """Get the correct path for bundled resources when running as exe."""
    if getattr(sys, 'frozen', False):
        
        base_path = sys._MEIPASS
    else:
        
        base_path = os.path.dirname(os.path.abspath(__file__)) 
    return os.path.join(base_path, filename)

def start_generation_process():
    name = entry_name.get().strip().upper()
    surname = entry_surname.get().strip().upper()
    form_number = entry_form_num.get().strip()
    class_name = combo_class.get().strip().upper()
    year = spin_year.get().strip()
    selected_choice = combo_subject.get().upper()
    curriculum = curriculum_var.get()

    if not name or not surname:
        messagebox.showerror("Error", "Please enter Student Name and Surname.")
        return
    if not form_number or not class_name:
        messagebox.showerror("Error", "Please select both a Form number and Class.")
        return
    if not curriculum:
        messagebox.showerror("Error", "Please select a curriculum (ZIMSEC or CAMBRIDGE).")
        return

    form = f"{form_number} {class_name}"

    if curriculum == "ZIMSEC":
        template_name = "template_zimsec.docx"
    else:
        template_name = "template_cambridge.docx"

    template_path = get_resource_path(template_name)
    if not os.path.exists(template_path):
        messagebox.showerror("Error", f"Template not found: {template_name}\nPlease ensure the template file is in the same folder as the program.")
        return

    # Prompt user for output directory (default to ~/Documents)
    default_path = os.path.expanduser("~/Documents")
    output_folder = filedialog.askdirectory(
        title="Select Folder to Save Cover Pages",
        initialdir=default_path
    )
    if not output_folder:
        return  # User cancelled

    # UI updates prior to threading
    btn.config(state="disabled", text="✦   GENERATING...")
    progress_var.set(0)
    progress_bar.pack(fill="x", padx=28, pady=(0, 10))

    thread = threading.Thread(
        target=worker_thread_logic, 
        args=(name, surname, form, year, selected_choice, template_path, output_folder),
        daemon=True
    )
    thread.start()

def worker_thread_logic(name, surname, form, year, selected_choice, template_path, output_folder):
    SCHOOL_NAME = "FIRST CHOICE PRIVATE SCHOOL" 
    SUBJECT_LIST = [
        "ENGLISH", "SHONA", "MATHEMATICS", "AGRICULTURE", 
        "ARTIFICIAL INTELLIGENCE", "COMPUTER SCIENCE", "B.E.S", 
        "CHINESE", "FRENCH", "HISTORY","HERITAGE STUDIES", 
        "COMBINED SCIENCE", "GEOGRAPHY"
    ]
    STANDARD_BOOKS = ["NOTES", "ASSIGNMENT", "EXERCISE", "TEST"]
    SPECIAL_BOOKS = {
        "GEOGRAPHY": ["PRACTICEBOOK"],
        "MATHEMATICS": ["WORKSHEET 1", "WORKSHEET 2"],
        "ENGLISH": ["COMPREHENSION", "COMPOSITION"],
        "SHONA": ["NZWISISO", "RONDEDZERO", "MUTAURO"]
    }

    try:
        template_doc = Document(template_path)
        paragraph_recipes = []
        for p in template_doc.paragraphs:
            recipe = {
                'text': p.text.upper(), 
                'alignment': p.alignment,
                'font_name': p.runs[0].font.name if p.runs else "Times New Roman",
                'font_size': p.runs[0].font.size if p.runs else None,
                'bold': p.runs[0].bold if p.runs else False
            }
            paragraph_recipes.append(recipe)

        master_doc = Document(template_path)
        for p in master_doc.paragraphs:
            if p._element.getparent() is not None:
                p._element.getparent().remove(p._element)

        if selected_choice == "ALL":
            subjects_to_print = SUBJECT_LIST
        else:
            subjects_to_print = [selected_choice]

        # Calculate total books for progress bar
        total_books = 0
        for sub in subjects_to_print:
            current_book_list = STANDARD_BOOKS.copy()
            if sub in SPECIAL_BOOKS:
                current_book_list.extend(SPECIAL_BOOKS[sub])
            total_books += len(current_book_list)
            
        if selected_choice == "ALL":
            total_books += 2 # JOTTER BOOK and REMEDIALS LESSONS

        books_processed = 0

        is_first_page = True
        
        for sub in subjects_to_print:
            current_book_list = STANDARD_BOOKS.copy()
            if sub in SPECIAL_BOOKS:
                current_book_list.extend(SPECIAL_BOOKS[sub])

            for book in current_book_list:
                if not is_first_page:
                    master_doc.add_page_break()
                
                current_subject_text = f"{sub} {book}"
                _append_cover_page(master_doc, paragraph_recipes, surname, name, current_subject_text, form, SCHOOL_NAME, year)
                is_first_page = False
                
                books_processed += 1
                progress = int((books_processed / total_books) * 100)
                root.after(0, progress_var.set, progress)

        # Add JOTTER BOOK and REMEDIALS LESSONS once at the end for the full set only
        if selected_choice == "ALL":
            for special_book in ["JOTTER BOOK", "REMEDIALS LESSONS"]:
                master_doc.add_page_break()
                current_subject_text = special_book
                _append_cover_page(master_doc, paragraph_recipes, surname, name, current_subject_text, form, SCHOOL_NAME, year)
                
                books_processed += 1
                progress = int((books_processed / total_books) * 100)
                root.after(0, progress_var.set, progress)

        if selected_choice == "ALL":
            save_name = f"{name}_{surname}_{form}_FULL_SET.docx"
        else:
            save_name = f"{name}_{surname}_{selected_choice}.docx"
            
        save_path = os.path.join(output_folder, save_name)
        
        try:
            master_doc.save(save_path)
            root.after(0, reset_ui_success, save_name, output_folder)
        except PermissionError:
            root.after(0, reset_ui_error, "Permission Error", f"Could not save the file because it is currently open in another program (like Microsoft Word).\n\nPlease close '{save_name}' and try again.")
        except Exception as save_error:
            root.after(0, reset_ui_error, "Save Error", f"An error occurred while saving the document:\n{str(save_error)}")

    except Exception as e:
        root.after(0, reset_ui_error, "Generation Error", f"An unexpected error occurred during generation:\n{str(e)}")

def _append_cover_page(master_doc, paragraph_recipes, surname, name, current_subject_text, form, SCHOOL_NAME, year):
    for recipe in paragraph_recipes:
        new_p = master_doc.add_paragraph()
        new_p.alignment = recipe['alignment']
        new_p.paragraph_format.line_spacing = 1.5

        COLON_POSITION = Cm(5.5)  
        TEXT_POSITION  = Cm(6.0)  

        if ":" in recipe['text']:
            new_p.paragraph_format.left_indent = TEXT_POSITION
            new_p.paragraph_format.first_line_indent = -TEXT_POSITION
            
            tab_stops = new_p.paragraph_format.tab_stops
            tab_stops.add_tab_stop(COLON_POSITION) 
            tab_stops.add_tab_stop(TEXT_POSITION)

            if "SURNAME" in recipe['text']:
                new_p.add_run(f"SURNAME\t:\t{surname}").bold = True
            elif "NAME" in recipe['text']:
                new_p.add_run(f"NAME\t:\t{name}").bold = True
            elif "SUBJECT" in recipe['text']:
                new_p.add_run(f"SUBJECT\t:\t{current_subject_text}").bold = True
            elif "CLASS" in recipe['text'] or "FORM" in recipe['text']:
                new_p.add_run(f"CLASS\t:\t{form}").bold = True
            elif "SCHOOL" in recipe['text']:
                new_p.add_run(f"SCHOOL\t:\t{SCHOOL_NAME}").bold = True
            elif "YEAR" in recipe['text']:
                new_p.add_run(f"YEAR\t:\t{year}").bold = True
            
            if new_p.runs:
                new_p.runs[0].font.name = recipe['font_name']
                if recipe['font_size']:
                    new_p.runs[0].font.size = recipe['font_size']
        else:
            run = new_p.add_run(recipe['text'].upper())
            run.font.name = recipe['font_name']
            if recipe['font_size']:
                run.font.size = recipe['font_size']
            run.bold = recipe['bold']

def reset_ui_success(save_name, output_folder):
    messagebox.showinfo("Success", f"Cover pages generated successfully!\n\nFile: {save_name}\nLocation: {output_folder}")
    btn.config(state="normal", text="✦   GENERATE COVERS")
    progress_bar.pack_forget()
    progress_var.set(0)

def reset_ui_error(title, message):
    messagebox.showerror(title, message)
    btn.config(state="normal", text="✦   GENERATE COVERS")
    progress_bar.pack_forget()
    progress_var.set(0)

# ─── Color Palette ───────────────────────────────────────────────────────────
NAVY       = "#0f1a2e"
NAVY_LIGHT = "#1b2a4a"
ACCENT     = "#3b82f6"
ACCENT_HOV = "#2563eb"
BG         = "#f1f5f9"
CARD_BG    = "#ffffff"
TEXT_PRI   = "#0f172a"
TEXT_SEC   = "#64748b"
BORDER     = "#e2e8f0"
ENTRY_BG   = "#f8fafc"
SUCCESS    = "#10b981"
ERROR_CLR  = "#ef4444"

# ─── Root Window ─────────────────────────────────────────────────────────────
root = tk.Tk()
root.title("FCGS Cover Page Generator")
root.geometry("480x800")
root.minsize(460, 780)
root.configure(bg=BG)
root.resizable(False, False)

# ─── Variables ──────────────────────────────────────────────────────────────
curriculum_var = tk.StringVar(value="")
progress_var = tk.IntVar(value=0)

# ─── Custom ttk Styles ──────────────────────────────────────────────────────
style = ttk.Style()
style.theme_use("clam")

style.configure("Card.TFrame", background=CARD_BG)
style.configure("BG.TFrame", background=BG)

style.configure("Header.TLabel",
    background=NAVY, foreground="#ffffff",
    font=("Segoe UI", 18, "bold"), anchor="center")
style.configure("SubHeader.TLabel",
    background=NAVY, foreground="#94a3b8",
    font=("Segoe UI", 9), anchor="center")

style.configure("FieldLabel.TLabel",
    background=CARD_BG, foreground=TEXT_SEC,
    font=("Segoe UI", 9, "bold"))
style.configure("SectionTitle.TLabel",
    background=CARD_BG, foreground=TEXT_PRI,
    font=("Segoe UI", 12, "bold"))

style.configure("Modern.TEntry",
    fieldbackground=ENTRY_BG, foreground=TEXT_PRI,
    borderwidth=1, relief="solid",
    padding=(10, 8))
style.map("Modern.TEntry",
    bordercolor=[("focus", ACCENT), ("!focus", BORDER)],
    lightcolor=[("focus", ACCENT)],
    darkcolor=[("focus", ACCENT)])

style.configure("Modern.TCombobox",
    fieldbackground=ENTRY_BG, foreground=TEXT_PRI,
    borderwidth=1, padding=(10, 8),
    arrowsize=14)
style.map("Modern.TCombobox",
    bordercolor=[("focus", ACCENT), ("!focus", BORDER)],
    lightcolor=[("focus", ACCENT)],
    darkcolor=[("focus", ACCENT)],
    selectbackground=[("readonly", ENTRY_BG)],
    selectforeground=[("readonly", TEXT_PRI)])

style.configure("Status.TLabel",
    background=BG, foreground=TEXT_SEC,
    font=("Segoe UI", 8))

style.configure("Modern.TRadiobutton",
    background=CARD_BG, foreground=TEXT_PRI,
    font=("Segoe UI", 10))

style.configure("Modern.Horizontal.TProgressbar",
    background=ACCENT, troughcolor=ENTRY_BG,
    bordercolor=BORDER, lightcolor=ACCENT, darkcolor=ACCENT)

# ─── Header ──────────────────────────────────────────────────────────────────
header_frame = tk.Frame(root, bg=NAVY, height=100)
header_frame.pack(fill="x")
header_frame.pack_propagate(False)

header_inner = tk.Frame(header_frame, bg=NAVY)
header_inner.place(relx=0.5, rely=0.5, anchor="center")

# School icon (unicode book)
tk.Label(header_inner, text="📘", font=("Segoe UI", 22),
         bg=NAVY, fg="#ffffff").pack(side="left", padx=(0, 12))

header_text = tk.Frame(header_inner, bg=NAVY)
header_text.pack(side="left")

tk.Label(header_text, text="FCGS COVER PAGE",
         font=("Segoe UI", 16, "bold"), bg=NAVY, fg="#ffffff",
         anchor="w").pack(anchor="w")
tk.Label(header_text, text="First Choice Group of Schools",
         font=("Segoe UI", 9), bg=NAVY, fg="#94a3b8",
         anchor="w").pack(anchor="w")

# ─── Accent stripe ──────────────────────────────────────────────────────────
tk.Frame(root, bg=ACCENT, height=3).pack(fill="x")

# ─── Card Container ─────────────────────────────────────────────────────────
card_outer = ttk.Frame(root, style="BG.TFrame")
card_outer.pack(fill="both", expand=True, padx=24, pady=20)

card = tk.Frame(card_outer, bg=CARD_BG, bd=0,
                highlightbackground=BORDER, highlightthickness=1)
card.pack(fill="both", expand=True)

# Section title inside card
title_frame = tk.Frame(card, bg=CARD_BG)
title_frame.pack(fill="x", padx=28, pady=(22, 4))
ttk.Label(title_frame, text="Student Details",
          style="SectionTitle.TLabel").pack(anchor="w")
tk.Frame(title_frame, bg=ACCENT, height=2, width=40).pack(anchor="w", pady=(4, 0))

# ─── Form Fields ─────────────────────────────────────────────────────────────
form_frame = tk.Frame(card, bg=CARD_BG)
form_frame.pack(fill="both", expand=True, padx=28, pady=(10, 20))

def add_field(parent, label, default="", row=0):
    """Create a labeled entry field with modern styling."""
    ttk.Label(parent, text=label, style="FieldLabel.TLabel").grid(
        row=row * 2, column=0, sticky="w", pady=(10, 3))
    e = ttk.Entry(parent, style="Modern.TEntry", font=("Segoe UI", 11))
    e.insert(0, default)
    e.grid(row=row * 2 + 1, column=0, sticky="ew", ipady=2)
    return e

form_frame.columnconfigure(0, weight=1)

entry_name    = add_field(form_frame, "STUDENT NAME", row=0)
entry_surname = add_field(form_frame, "STUDENT SURNAME", row=1)

# ─── Numeric-only validation callback ────────────────────────────────────────
def validate_numeric(value):
    """Allow only digits (or empty for backspace)."""
    return value == "" or value.isdigit()

vcmd_num = (root.register(validate_numeric), "%P")

# ─── CURRICULUM row: radio buttons ──────────────────────────────────────────
ttk.Label(form_frame, text="CURRICULUM", style="FieldLabel.TLabel").grid(
    row=4, column=0, sticky="w", pady=(10, 3))

radio_frame = tk.Frame(form_frame, bg=CARD_BG)
radio_frame.grid(row=5, column=0, sticky="ew")

ttk.Radiobutton(radio_frame, text="ZIMSEC", variable=curriculum_var, value="ZIMSEC",
                style="Modern.TRadiobutton").pack(side="left", padx=(0, 15))
ttk.Radiobutton(radio_frame, text="CAMBRIDGE", variable=curriculum_var, value="CAMBRIDGE",
                style="Modern.TRadiobutton").pack(side="left")

# ─── FORM row: numeric entry + class dropdown ───────────────────────────────
form_row_label = tk.Frame(form_frame, bg=CARD_BG)
form_row_label.grid(row=6, column=0, sticky="w", pady=(10, 3))
ttk.Label(form_row_label, text="FORM & CLASS", style="FieldLabel.TLabel").pack(anchor="w")

form_row = tk.Frame(form_frame, bg=CARD_BG)
form_row.grid(row=7, column=0, sticky="ew")
form_row.columnconfigure(0, weight=1)
form_row.columnconfigure(1, weight=2)

# Form number (numeric only)
entry_form_num = ttk.Entry(form_row, style="Modern.TEntry", font=("Segoe UI", 11),
                           validate="key", validatecommand=vcmd_num, width=6)
entry_form_num.insert(0, "1")
entry_form_num.grid(row=0, column=0, sticky="ew", padx=(0, 8), ipady=2)

# Class dropdown (alphabetically sorted)
class_options = sorted(["EMERALD", "GOLD", "GUNNET", "IVORY", "PLATINUM", "SAPPHIRE"])
combo_class = ttk.Combobox(form_row, values=class_options,
                           state="readonly", font=("Segoe UI", 11),
                           style="Modern.TCombobox")
combo_class.set("GOLD")
combo_class.grid(row=0, column=1, sticky="ew", ipady=2)

# ─── YEAR row: spinbox picker ────────────────────────────────────────────────
ttk.Label(form_frame, text="YEAR", style="FieldLabel.TLabel").grid(
    row=8, column=0, sticky="w", pady=(10, 3))

current_year = datetime.datetime.now().year

style.configure("Modern.TSpinbox",
    fieldbackground=ENTRY_BG, foreground=TEXT_PRI,
    borderwidth=1, padding=(10, 8), arrowsize=14)
style.map("Modern.TSpinbox",
    bordercolor=[("focus", ACCENT), ("!focus", BORDER)],
    lightcolor=[("focus", ACCENT)],
    darkcolor=[("focus", ACCENT)])

spin_year = ttk.Spinbox(form_frame, from_=2020, to=2040,
                        font=("Segoe UI", 11), state="readonly",
                        style="Modern.TSpinbox", wrap=True)
spin_year.set(current_year)
spin_year.grid(row=9, column=0, sticky="ew", ipady=2)

# Subject dropdown
ttk.Label(form_frame, text="SUBJECT", style="FieldLabel.TLabel").grid(
    row=10, column=0, sticky="w", pady=(14, 3))

dropdown_options = ["ALL"] + [
    "ENGLISH", "SHONA", "MATHEMATICS", "AGRICULTURE",
    "ARTIFICIAL INTELLIGENCE", "COMPUTER SCIENCE", "B.E.S",
    "CHINESE", "FRENCH", "HISTORY", "HERITAGE STUDIES",
    "COMBINED SCIENCE", "GEOGRAPHY"
]

combo_subject = ttk.Combobox(form_frame, values=dropdown_options,
                             state="readonly", font=("Segoe UI", 11),
                             style="Modern.TCombobox")
combo_subject.set("ALL")
combo_subject.grid(row=11, column=0, sticky="ew", ipady=2)

# ─── Generate Button ────────────────────────────────────────────────────────
btn_frame = tk.Frame(card, bg=CARD_BG)
btn_frame.pack(fill="x", padx=28, pady=(0, 24))

progress_bar = ttk.Progressbar(btn_frame, variable=progress_var, maximum=100, 
                               mode="determinate", style="Modern.Horizontal.TProgressbar")

btn = tk.Button(
    btn_frame,
    text="✦   GENERATE COVERS",
    command=start_generation_process,
    bg=ACCENT, fg="#ffffff", activebackground=ACCENT_HOV, activeforeground="#ffffff",
    font=("Segoe UI", 11, "bold"),
    bd=0, relief="flat", cursor="hand2",
    padx=20, pady=14
)
btn.pack(fill="x")

# Hover animation
def on_enter(e):
    btn.config(bg=ACCENT_HOV)
def on_leave(e):
    btn.config(bg=ACCENT)
btn.bind("<Enter>", on_enter)
btn.bind("<Leave>", on_leave)

# ─── Status Bar ──────────────────────────────────────────────────────────────
status_frame = tk.Frame(root, bg=BG, height=28)
status_frame.pack(fill="x", side="bottom")
ttk.Label(status_frame, text="Ready  •  Output → Generated Cover Pages/",
          style="Status.TLabel").pack(side="left", padx=16, pady=6)
ttk.Label(status_frame, text="v1.0",
          style="Status.TLabel").pack(side="right", padx=16, pady=6)

# ─── Run ─────────────────────────────────────────────────────────────────────
root.mainloop()