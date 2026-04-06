# FCGS Cover Page Generator

A professional desktop application designed for **First Choice Group of Schools** to automate the generation of student book cover pages. This tool simplifies the process for teachers and staff by creating a full set of standardized, correctly formatted cover pages in Microsoft Word format.

![UI Mockup](https://via.placeholder.com/480x800.png?text=FCGS+Cover+Page+Generator+UI)

## 🌟 Features

- **Automated Generation**: Generate cover pages for multiple subjects (English, Mathematics, Science, etc.) in one click.
- **Dual Curriculum Support**: Switch between **ZIMSEC** and **CAMBRIDGE** formatting instantly.
- **Smart Subject Logic**: Automatically includes specialized book types (e.g., Note Books, Assignment Books, Exercise Books, and Test Books) plus subject-specific books like *Comprehension/Composition* for English or *Nzwisiso/Rondedzero* for Shona.
- **Modern User Interface**: Built with a sleek, responsive Navy/Blue themed GUI using Tkinter and custom `ttk` styling.
- **Responsive & Multithreaded**: The application remains responsive during the generation process, providing a real-time progress bar.
- **Portable Design**: Can be bundled into a standalone executable for easy distribution.

## 📋 Prerequisites

To run this application from source, you will need:
- **Python 3.8+**
- **Microsoft Word** (to view the generated `.docx` files)

## 🚀 Installation

1. **Clone the repository**:
   ```bash
   git clone https://github.com/your-username/FirstChoiceGUI_Anotida.git
   cd FirstChoiceGUI_Anotida
   ```

2. **Create a virtual environment (optional but recommended)**:
   ```bash
   python -m venv .venv
   source .venv/bin/activate  # Linux/macOS
   # .venv\Scripts\activate   # Windows
   ```

3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## 🛠️ Usage

1. **Launch the application**:
   ```bash
   python main.py
   ```

2. **Fill in the Student Details**:
   - Enter Student Name and Surname.
   - Select the **Curriculum** (ZIMSEC or CAMBRIDGE).
   - Enter **Form** number and select **Class**.
   - Pick the **Year** and either a specific **Subject** or "ALL" for a full set.

3. **Generate**:
   - Click **GENERATE COVERS**.
   - Select the folder where you want to save the document.
   - Wait for the success confirmation!

## 📄 Templates

The application relies on two template files located in the root directory:
- `template_zimsec.docx`
- `template_cambridge.docx`

These templates define the layout and styling. The application dynamically injects student data into placeholders like `NAME:`, `SURNAME:`, `SUBJECT:`, etc.

## 📦 Building Executable

If you wish to build a standalone `.exe` for Windows:
```bash
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --add-data "template_zimsec.docx;." --add-data "template_cambridge.docx;." main.py
```

## ⚖️ License

Distributed under the MIT License. See `LICENSE` for more information.

---
*Developed for Anotida - First Choice Group of Schools.*
