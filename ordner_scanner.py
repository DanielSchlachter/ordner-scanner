#!/usr/bin/env python3
"""
Ordner-Scanner – Erstellt eine Excel-Übersicht aller Dateien in einem Ordner.
Powered by Daniel Schlachter Unternehmensberatung
"""

import os
import sys
import platform
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime
from pathlib import Path
import base64
import io

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

# --- Brand Colors ---
DARK = "#16232A"
LIME = "#E5FF2B"
GRAY = "#898A8D"
LIGHT_GRAY = "#69727D"
OFF_WHITE = "#FCFCFC"
WHITE = "#FFFFFF"

# --- Embedded Logo (base64) ---
LOGO_B64 = None
LOGO_PATH = None


def find_logo():
    """Find logo.png relative to script or executable."""
    global LOGO_PATH
    if getattr(sys, 'frozen', False):
        base = sys._MEIPASS
    else:
        base = os.path.dirname(os.path.abspath(__file__))

    candidate = os.path.join(base, "logo.png")
    if os.path.exists(candidate):
        LOGO_PATH = candidate
        return True
    return False


def get_creation_date(filepath):
    """Get file creation date, cross-platform."""
    try:
        stat = os.stat(filepath)
        if platform.system() == "Darwin":
            timestamp = stat.st_birthtime
        elif platform.system() == "Windows":
            timestamp = stat.st_ctime
        else:
            timestamp = min(stat.st_mtime, stat.st_ctime)
        return datetime.fromtimestamp(timestamp).strftime("%d.%m.%Y %H:%M")
    except Exception:
        return "Unbekannt"


def scan_folder(folder_path):
    """Scan folder and return list of file metadata."""
    files = []
    try:
        for entry in os.scandir(folder_path):
            if entry.is_file() and not entry.name.startswith('.'):
                name_parts = os.path.splitext(entry.name)
                filename = name_parts[0]
                extension = name_parts[1] if name_parts[1] else "(keine)"
                creation_date = get_creation_date(entry.path)
                files.append((filename, extension, creation_date))
    except PermissionError:
        messagebox.showerror("Fehler", f"Kein Zugriff auf den Ordner:\n{folder_path}")
        return None

    files.sort(key=lambda x: x[0].lower())
    return files


def create_excel(folder_path, files, output_path):
    """Create styled Excel file with file listing."""
    wb = Workbook()
    ws = wb.active

    folder_name = os.path.basename(folder_path)
    ws.title = "Dateiübersicht"

    dark_fill = PatternFill(start_color="16232A", end_color="16232A", fill_type="solid")
    lime_fill = PatternFill(start_color="E5FF2B", end_color="E5FF2B", fill_type="solid")
    light_fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FCFCFC")
    title_font = Font(name="Calibri", size=14, bold=True, color="16232A")
    subtitle_font = Font(name="Calibri", size=10, color="898A8D")
    data_font = Font(name="Calibri", size=10, color="16232A")

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    ws.merge_cells('A1:D1')
    title_cell = ws['A1']
    title_cell.value = f"📁 Dateiübersicht: {folder_name}"
    title_cell.font = title_font
    title_cell.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 35

    ws.merge_cells('A2:D2')
    subtitle_cell = ws['A2']
    subtitle_cell.value = f"Erstellt am {datetime.now().strftime('%d.%m.%Y um %H:%M Uhr')} | {len(files)} Dateien"
    subtitle_cell.font = subtitle_font
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[3].height = 10

    headers = ["Lfd. Nr.", "Dateiname", "Dateiformat", "Erstellungsdatum"]
    header_row = 4
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = dark_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
    ws.row_dimensions[header_row].height = 28

    for idx, (filename, extension, creation_date) in enumerate(files, 1):
        row = header_row + idx
        fill = light_fill if idx % 2 == 0 else white_fill

        values = [idx, filename, extension, creation_date]
        alignments = ['center', 'left', 'center', 'center']

        for col_idx, (value, align) in enumerate(zip(values, alignments), 1):
            cell = ws.cell(row=row, column=col_idx, value=value)
            cell.font = data_font
            cell.fill = fill
            cell.alignment = Alignment(horizontal=align, vertical='center')
            cell.border = thin_border

    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 22

    footer_row = header_row + len(files) + 2
    ws.merge_cells(f'A{footer_row}:D{footer_row}')
    footer_cell = ws.cell(row=footer_row, column=1)
    footer_cell.value = "Powered by Daniel Schlachter Unternehmensberatung | Erstellt mit KI-Unterstützung (Claude)"
    footer_cell.font = Font(name="Calibri", size=8, color="898A8D", italic=True)
    footer_cell.alignment = Alignment(horizontal='center')

    wb.save(output_path)
    return output_path


class OrdnerScannerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Ordner-Scanner")
        self.root.configure(bg=DARK)
        self.root.resizable(False, False)

        window_width = 520
        window_height = 620
        screen_w = root.winfo_screenwidth()
        screen_h = root.winfo_screenheight()
        x = (screen_w - window_width) // 2
        y = (screen_h - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")

        self.selected_folder = None
        self.output_folder = None
        self.logo_image = None

        self.build_ui()

    def build_ui(self):
        main_frame = tk.Frame(self.root, bg=DARK)
        main_frame.pack(fill='both', expand=True, padx=20, pady=15)

        # --- Title ---
        title_label = tk.Label(
            main_frame, text="ORDNER-SCANNER", font=("Helvetica", 22, "bold"),
            fg=LIME, bg=DARK
        )
        title_label.pack(pady=(10, 2))

        subtitle_label = tk.Label(
            main_frame, text="Dateiübersicht als Excel exportieren",
            font=("Helvetica", 11), fg=GRAY, bg=DARK
        )
        subtitle_label.pack(pady=(0, 20))

        # --- Folder Selection ---
        select_frame = tk.Frame(main_frame, bg=DARK)
        select_frame.pack(fill='x', pady=(0, 5))

        self.folder_label = tk.Label(
            select_frame, text="Kein Ordner ausgewählt",
            font=("Helvetica", 10), fg=LIGHT_GRAY, bg="#1E2D36",
            anchor='w', padx=12, pady=10, relief='flat'
        )
        self.folder_label.pack(fill='x', ipady=4)

        btn_frame = tk.Frame(main_frame, bg=DARK)
        btn_frame.pack(fill='x', pady=(8, 0))

        self.select_btn = tk.Button(
            btn_frame, text="📂  Ordner auswählen", font=("Helvetica", 12, "bold"),
            fg=DARK, bg=LIME, activebackground="#D4EE26", activeforeground=DARK,
            relief='flat', padx=20, pady=10, cursor="hand2",
            command=self.select_folder
        )
        self.select_btn.pack(fill='x', ipady=2)

        self.output_btn = tk.Button(
            btn_frame, text="💾  Speicherort auswählen", font=("Helvetica", 12, "bold"),
            fg=DARK, bg=LIME, activebackground="#D4EE26", activeforeground=DARK,
            relief='flat', padx=20, pady=10, cursor="hand2",
            command=self.select_output
        )
        self.output_btn.pack(fill='x', ipady=2, pady=(8, 0))

        self.output_label = tk.Label(
            main_frame, text="Speicherort: Desktop",
            font=("Helvetica", 10), fg=LIGHT_GRAY, bg="#1E2D36",
            anchor='w', padx=12, pady=10, relief='flat'
        )
        self.output_label.pack(fill='x', pady=(5, 0))

        self.scan_btn = tk.Button(
            btn_frame, text="Scannen & Excel erstellen", font=("Helvetica", 12, "bold"),
            fg=DARK, bg=LIME, activebackground="#D4EE26", activeforeground=DARK,
            relief='flat', padx=20, pady=10, cursor="hand2",
            state='disabled', command=self.run_scan
        )
        self.scan_btn.pack(fill='x', ipady=2, pady=(8, 0))

        # --- Status ---
        self.status_label = tk.Label(
            main_frame, text="", font=("Helvetica", 10), fg=GRAY, bg=DARK,
            wraplength=460
        )
        self.status_label.pack(pady=(15, 0))

        # --- Help Button ---
        help_btn = tk.Button(
            main_frame, text="ℹ️  Gebrauchsanweisung", font=("Helvetica", 10),
            fg=DARK, bg=LIME, activebackground="#D4EE26", activeforeground=DARK,
            relief='flat', cursor="hand2", bd=0,
            command=self.show_help
        )
        help_btn.pack(pady=(15, 0))

        # --- Footer (packed top-down at bottom) ---
        footer_frame = tk.Frame(main_frame, bg=DARK)
        footer_frame.pack(side='bottom', fill='x', pady=(10, 0))

        ki_label = tk.Label(
            footer_frame, text="Erstellt mit KI-Unterstützung (Claude by Anthropic)",
            font=("Helvetica", 8), fg=LIGHT_GRAY, bg=DARK
        )
        ki_label.pack(side='bottom', pady=(2, 0))

        find_logo()
        if LOGO_PATH:
            try:
                from PIL import Image, ImageTk
                img = Image.open(LOGO_PATH).convert("RGBA")
                bg = Image.new("RGBA", img.size, (22, 35, 42, 255))
                bg.paste(img, mask=img.split()[3])
                bg = bg.resize((140, 40), Image.LANCZOS)
                self.logo_image = ImageTk.PhotoImage(bg)

                logo_container = tk.Frame(footer_frame, bg=DARK)
                logo_container.pack(side='bottom', pady=(5, 0))

                powered_label = tk.Label(
                    logo_container, text="Powered & made by",
                    font=("Helvetica", 8), fg=LIGHT_GRAY, bg=DARK
                )
                powered_label.pack()

                logo_label = tk.Label(logo_container, image=self.logo_image, bg=DARK)
                logo_label.pack(pady=(2, 0))
            except ImportError:
                self._text_footer(footer_frame)
        else:
            self._text_footer(footer_frame)

    def _text_footer(self, parent):
        powered_label = tk.Label(
            parent, text="Powered & made by Daniel Schlachter Unternehmensberatung",
            font=("Helvetica", 9), fg=GRAY, bg=DARK
        )
        powered_label.pack(side='bottom', pady=(5, 0))

    def select_folder(self):
        folder = filedialog.askdirectory(title="Ordner auswählen")
        if folder:
            self.selected_folder = folder
            display_name = folder
            if len(display_name) > 55:
                display_name = "..." + display_name[-52:]
            self.folder_label.config(text=f"📁  {display_name}", fg=OFF_WHITE)
            self.scan_btn.config(state='normal')
            self.status_label.config(text="")

    def select_output(self):
        folder = filedialog.askdirectory(title="Speicherort auswählen")
        if folder:
            self.output_folder = folder
            display_name = folder
            if len(display_name) > 45:
                display_name = "..." + display_name[-42:]
            self.output_label.config(text=f"💾  {display_name}", fg=OFF_WHITE)

    def run_scan(self):
        if not self.selected_folder:
            return

        self.status_label.config(text="⏳ Scanne Ordner...", fg=LIME)
        self.root.update()

        files = scan_folder(self.selected_folder)
        if files is None:
            self.status_label.config(text="❌ Fehler beim Scannen", fg="#CC3366")
            return

        if len(files) == 0:
            self.status_label.config(text="⚠️ Keine Dateien im Ordner gefunden.", fg=GRAY)
            return

        folder_name = os.path.basename(self.selected_folder)
        safe_name = "".join(c for c in folder_name if c.isalnum() or c in (' ', '-', '_')).strip()
        if not safe_name:
            safe_name = "Dateiuebersicht"

        if self.output_folder:
            save_dir = self.output_folder
        else:
            save_dir = os.path.join(os.path.expanduser("~"), "Desktop")
            if not os.path.exists(save_dir):
                save_dir = os.path.expanduser("~")

        output_filename = f"{safe_name}_Dateiübersicht.xlsx"
        output_path = os.path.join(save_dir, output_filename)

        counter = 1
        while os.path.exists(output_path):
            output_path = os.path.join(save_dir, f"{safe_name}_Dateiübersicht_{counter}.xlsx")
            counter += 1

        try:
            create_excel(self.selected_folder, files, output_path)
            self.status_label.config(
                text=f"✅ Fertig! {len(files)} Dateien erfasst.\n"
                     f"Excel gespeichert unter:\n{output_path}",
                fg=LIME
            )
        except Exception as e:
            self.status_label.config(text=f"❌ Fehler: {str(e)}", fg="#CC3366")

    def show_help(self):
        help_window = tk.Toplevel(self.root)
        help_window.title("Gebrauchsanweisung")
        help_window.configure(bg=DARK)
        help_window.resizable(False, False)

        hw = 460
        hh = 420
        x = self.root.winfo_x() + 30
        y = self.root.winfo_y() + 30
        help_window.geometry(f"{hw}x{hh}+{x}+{y}")
        help_window.transient(self.root)
        help_window.grab_set()

        title = tk.Label(
            help_window, text="📖 Gebrauchsanweisung",
            font=("Helvetica", 16, "bold"), fg=LIME, bg=DARK
        )
        title.pack(pady=(15, 10))

        instructions = [
            ("1.", 'Klicke auf "Ordner auswählen" und navigiere\n   zum gewünschten Ordner auf deinem Rechner.'),
            ("2.", 'Klicke auf "Scannen & Excel erstellen".\n   Die App liest nur Dateinamen und Erstellungs-\n   daten - keine Dateiinhalte.'),
            ("3.", "Die Excel-Datei wird automatisch auf deinem\n   Desktop gespeichert. Der Dateiname entspricht\n   dem Ordnernamen."),
        ]

        text_frame = tk.Frame(help_window, bg=DARK)
        text_frame.pack(fill='x', padx=25, pady=(5, 10))

        for num, text in instructions:
            row = tk.Frame(text_frame, bg=DARK)
            row.pack(fill='x', pady=6, anchor='w')

            num_label = tk.Label(
                row, text=num, font=("Helvetica", 12, "bold"),
                fg=LIME, bg=DARK, width=3, anchor='ne'
            )
            num_label.pack(side='left', anchor='n', padx=(0, 5))

            txt_label = tk.Label(
                row, text=text, font=("Helvetica", 11),
                fg=OFF_WHITE, bg=DARK, anchor='w', justify='left'
            )
            txt_label.pack(side='left', fill='x')

        note_label = tk.Label(
            help_window,
            text="💡 Tipp: Die App liest keine Dateiinhalte,\n"
                 "sondern nur Metadaten. Auch große Ordner\n"
                 "mit vielen GB werden schnell verarbeitet.",
            font=("Helvetica", 10), fg=GRAY, bg="#1E2D36",
            padx=15, pady=10, justify='left'
        )
        note_label.pack(fill='x', padx=25, pady=(5, 15))

        close_btn = tk.Button(
            help_window, text="Verstanden ✓", font=("Helvetica", 11, "bold"),
            fg=DARK, bg=LIME, activebackground="#D4EE26",
            relief='flat', padx=20, pady=6, cursor="hand2",
            command=help_window.destroy
        )
        close_btn.pack(pady=(0, 15))


def main():
    root = tk.Tk()
    app = OrdnerScannerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
