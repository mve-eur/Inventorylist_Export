import sys
import traceback
import subprocess
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ============================================================
# REQUIREMENTS
# ============================================================

def ensure_package(module_name, package_name=None):
    if package_name is None:
        package_name = module_name

    try:
        __import__(module_name)
        
    except ImportError:
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", package_name],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL
            )

        except Exception as e:
            messagebox.showerror(
                "Foutmelding - ontbrekende packages",
                f"Vereiste packages kunnen niet geïnstalleerd worden.\n\nInstalleer handmatig met:\npip install openpyxl python-docx\n\nFout:{e}"
            )
            sys.exit(1)

ensure_package("openpyxl")
ensure_package("docx", "python-docx")

from openpyxl import load_workbook
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_LINE_SPACING

# ============================================================
# WORD OPMAAK
# ============================================================

def configure_styles(doc):
    # NORMAL
    normal = doc.styles['Normal']
    normal.font.name = 'Aptos (Body)'
    normal.font.size = Pt(11)

    normal_pf = normal.paragraph_format
    normal_pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal_pf.line_spacing = 1.16
    normal_pf.space_after = Pt(8)

    # HEADING 2
    heading2 = doc.styles['Heading 2']
    heading2.font.name = 'Aptos (Body)'
    heading2.font.size = Pt(16)
    heading2.font.bold = False

    heading2_pf = heading2.paragraph_format
    heading2_pf.space_before = Pt(12)
    heading2_pf.space_after = Pt(6)
    heading2_pf.keep_with_next = True

    # HEADING 3
    heading3 = doc.styles['Heading 3']
    heading3.base_style = normal
    heading3.font.bold = False

    heading3.font.name = 'Aptos (Body)'
    heading3.font.size = Pt(14)

    heading3_pf = heading3.paragraph_format
    heading3_pf.space_before = Pt(8)
    heading3_pf.space_after = Pt(4)
    heading3_pf.keep_with_next = True
    heading3_pf.keep_together = True

    # LIST BULLET
    bullet = doc.styles['List Bullet']

    bullet.font.name = 'Aptos (Body)'
    bullet.font.size = Pt(11)

    bullet_pf = bullet.paragraph_format
    bullet_pf.left_indent = Cm(1.27)

# ============================================================
# EXCEL NAAR WORD
# ============================================================

def export_to_word(
        excel_path,
        output_path,
        selected_sheets,
        page_breaks
):
    wb = load_workbook(excel_path, data_only=True)

    try:
        doc = Document()
        configure_styles(doc)
        
        first_sheet = True

        # Tabbladen in oorspronkelijke Excel-volgorde
        for ws in wb.worksheets:
            if ws.title not in selected_sheets:
                continue

            # Nieuwe pagina indien geselecteerd
            if page_breaks and not first_sheet:
                doc.add_page_break()

            first_sheet = False

            # TABBLADNAAM - HEADING 2
            heading = doc.add_heading(level=2)

            run = heading.add_run(ws.title)
            run.font.name = "Aptos (Body)"
            run.font.size = Pt(16)
            run.bold = False

            # HEADERS
            headers = [
                ws.cell(1, col).value
                for col in range(2, ws.max_column + 1)
            ]

            # RECORDS
            for row in ws.iter_rows(min_row=2):
                
                referentie = row[0].value
                
                if referentie is None or str(referentie).strip() == "":
                    continue

                # HEADING 3
                heading = doc.add_heading(level=3)

                run = heading.add_run(str(referentie))
                run.font.name = "Aptos (Body)"
                run.font.size = Pt(14)
                run.bold = False

                # METADATA
                for i, cell in enumerate(row[1:]):
                    waarde = cell.value

                    if waarde is None or str(waarde).strip() == "":
                        continue

                    header = headers[i]

                    p = doc.add_paragraph(style="List Bullet")

                    label = p.add_run(f"{header}: ")
                    label.bold = True
                    label.font.name = "Aptos (Body)"

                    waarde_run = p.add_run(str(waarde))
                    waarde_run.font.name = "Aptos (Body)"
                
        doc.save(output_path)

    finally:
        wb.close()

# ============================================================
# APPLICATIE
# ============================================================

class InventarisApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Inventarislijst Excel naar Word")
        self.root.geometry("650x500")
        self.root.minsize(550, 480)

        self.excel_path = None
        self.sheet_vars = {}

        self.output_path = tk.StringVar()
        self.page_breaks = tk.BooleanVar(value=False)

        self.current_step = 1
        self.steps = {}

        self.create_interface()
        self.show_step(1)

    # --------------------------------------------------------
    # INTERFACE
    # --------------------------------------------------------

    def create_interface(self):

        # NAVIGATIECONTAINER
        navigation = ttk.Frame(self.root, padding=20)
        navigation.pack(side="bottom", fill="x")

        # HOOFDCONTAINER
        main = ttk.Frame(self.root, padding=20)
        main.pack(side="top", fill="both", expand=True)

        # TITEL
        ttk.Label(
            main,
            text="Inventarislijst Excel naar Word",
            font=("Aptos", 18, "bold")
        ).pack(anchor="w", pady=(0, 15))

        # VOORTGANG
        self.progress_text = tk.StringVar()

        ttk.Label(
            main,
            textvariable=self.progress_text,
            font=("Aptos", 11)
        ).pack(anchor="w", pady=(0, 20))

        # DRIE STAPPEN
        self.steps[1] = ttk.Frame(main)
        self.steps[2] = ttk.Frame(main)
        self.steps[3] = ttk.Frame(main)

        # =====================================================
        # STAP 1 - EXCELBESTAND SELECTEREN
        # =====================================================

        step1 = self.steps[1]

        ttk.Label(
            step1,
            text="Excelbestand selecteren",
            font=("Aptos", 14, "bold")
        ).pack(anchor="w", pady=(0, 15))

        ttk.Button(
            step1,
            text="Bladeren...",
            command=self.select_excel
        ).pack(anchor="w", pady=8)

        self.file_label = ttk.Label(
            step1,
            text="Geen bestand geselecteerd",
            wraplength=570
        )
        self.file_label.pack(anchor="w", pady=10)

        # =====================================================
        # STAP 2 - VERWERKINGSINSTELLINGEN
        # =====================================================

        step2 = self.steps[2]

        # De tabbladlijst krijgt de flexibel schaalbare rij
        step2.grid_columnconfigure(0, weight=1)
        step2.grid_rowconfigure(2, weight=1, minsize=100)


        # TITEL
        ttk.Label(
            step2,
            text="Verwerkingsinstellingen",
            font=("Aptos", 14, "bold")
        ).grid(
            row=0,
            column=0,
            sticky="w",
            pady=(0, 15)
        )


        # UITLEG
        ttk.Label(
            step2,
            text="Selecteer de tabbladen die je wilt verwerken:"
        ).grid(
            row=1,
            column=0,
            sticky="w",
            pady=(0, 10)
        )


        # SCROLLBARE TABBLADLIJST
        list_container = ttk.Frame(step2)

        list_container.grid(
            row=2,
            column=0,
            sticky="nsew"
        )

        list_container.grid_rowconfigure(0, weight=1)
        list_container.grid_columnconfigure(0, weight=1)


        self.canvas = tk.Canvas(
            list_container,
            height=100,
            highlightthickness=0
        )

        self.canvas.grid(
            row=0,
            column=0,
            sticky="nsew"
        )


        scrollbar = ttk.Scrollbar(
            list_container,
            orient="vertical",
            command=self.canvas.yview
        )

        scrollbar.grid(
            row=0,
            column=1,
            sticky="ns"
        )


        self.sheet_frame = ttk.Frame(self.canvas)

        self.sheet_window = self.canvas.create_window(
            (0, 0),
            window=self.sheet_frame,
            anchor="nw"
        )


        self.sheet_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            )
        )


        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfigure(
                self.sheet_window,
                width=e.width
            )
        )


        self.canvas.configure(
            yscrollcommand=scrollbar.set
        )


        # MUISWIEL
        self.canvas.bind("<MouseWheel>", self.on_mousewheel)
        self.sheet_frame.bind("<MouseWheel>", self.on_mousewheel)


        # SELECTIEKNOPPEN
        selection_frame = ttk.Frame(step2)

        selection_frame.grid(
            row=3,
            column=0,
            sticky="w",
            pady=(10, 5)
        )


        ttk.Button(
            selection_frame,
            text="Alles selecteren",
            command=self.select_all
        ).pack(side="left")


        ttk.Button(
            selection_frame,
            text="Alles deselecteren",
            command=self.deselect_all
        ).pack(side="left", padx=8)


        # PAGINA-INSTELLING
        ttk.Checkbutton(
            step2,
            text="Elk tabblad op een nieuwe pagina beginnen",
            variable=self.page_breaks
        ).grid(
            row=4,
            column=0,
            sticky="w",
            pady=(5, 10)
        )
        # =====================================================
        # STAP 3 - EXPORTEREN
        # =====================================================

        step3 = self.steps[3]

        ttk.Label(
            step3,
            text="Exporteren",
            font=("Aptos", 14, "bold")
        ).pack(anchor="w", pady=(0, 15))

        ttk.Label(
            step3,
            text="Selecteer de locatie en naam voor het Word-bestand:"
        ).pack(anchor="w", pady=(0, 10))

        output_frame = ttk.Frame(step3)
        output_frame.pack(fill="x")

        ttk.Entry(
            output_frame,
            textvariable=self.output_path
        ).pack(side="left", fill="x", expand=True)

        ttk.Button(
            output_frame,
            text="Bladeren...",
            command=self.select_output
        ).pack(side="left", padx=(8, 0))

        # =====================================================
        # NAVIGATIE
        # =====================================================

        self.back_button = ttk.Button(
            navigation,
            text="Vorige",
            command=self.previous_step
        )

        self.next_button = ttk.Button(
            navigation,
            text="Volgende",
            command=self.next_step,
            state="disabled"
        )

        self.export_button = ttk.Button(
            navigation,
            text="Exporteren naar Word",
            command=self.export
        )

    # ============================================================
    # WIZARD NAVIGATIE
    # ============================================================

    def show_step(self, step):

        # Alle stappen verbergen
        for frame in self.steps.values():
            frame.pack_forget()

        self.current_step = step

        # Geselecteerde stap tonen
        self.steps[step].pack(
            fill="both",
            expand=True
        )

        # Voortgang bijwerken
        step_names = {
            1: "Excelbestand selecteren",
            2: "Verwerkingsinstellingen",
            3: "Exporteren"
        }

        self.progress_text.set(
            f"Stap {step} van 3: {step_names[step]}"
        )

        # Navigatieknoppen verbergen
        self.back_button.pack_forget()
        self.next_button.pack_forget()
        self.export_button.pack_forget()

        # Vorige
        if step > 1:
            self.back_button.pack(side="left")

        # Volgende
        if step < 3:

            if step == 1:
                enabled = bool(self.excel_path)

            elif step == 2:
                enabled = any(
                    var.get()
                    for var in self.sheet_vars.values()
                )

            else:
                enabled = False

            self.next_button.config(
                state="normal" if enabled else "disabled"
            )

            self.next_button.pack(side="right")

        # Exporteren
        else:
            self.export_button.pack(side="right")


    def next_step(self):

        # Controle stap 1
        if self.current_step == 1:

            if not self.excel_path:
                messagebox.showwarning(
                    "Geen Excelbestand",
                    "Selecteer eerst een Excelbestand."
                )
                return

        # Controle stap 2
        elif self.current_step == 2:

            selected = [
                name
                for name, var in self.sheet_vars.items()
                if var.get()
            ]

            if not selected:
                messagebox.showwarning(
                    "Geen tabbladen",
                    "Selecteer minimaal één tabblad."
                )
                return

        if self.current_step < 3:
            self.show_step(self.current_step + 1)


    def previous_step(self):

        if self.current_step > 1:
            self.show_step(self.current_step - 1)

    # --------------------------------------------------------
    # EXCEL SELECTEREN
    # --------------------------------------------------------

    def on_mousewheel(self, event):

        if event.delta:
            self.canvas.yview_scroll(
                -int(event.delta / 120),
                "units"
            )

    def select_excel(self):

        path = filedialog.askopenfilename(
            title="Selecteer Excelbestand",
            filetypes=[("Excel bestanden", "*.xlsx")]
        )

        if not path:
            return
        
        try:
            wb = load_workbook(path, read_only=True)

            try:
                sheet_names = list(wb.sheetnames)
            finally:
                wb.close()

        except Exception as e:
            messagebox.showerror(
                "Foutmelding",
                f"Kan het Excelbestand niet openen.\n\nFout: {e}"
            )
            return
        
        self.excel_path = path

        self.file_label.config(
            text=Path(path).name
        )

        # Standaard output naast Excel
        excel_file = Path(path)

        output = excel_file.with_name(
            excel_file.stem + "_verwerkt.docx"
        )

        self.output_path.set(str(output))

        # Oude tabbladen verwijderen
        for widget in self.sheet_frame.winfo_children():
            widget.destroy()

        self.sheet_vars.clear()

        # Nieuwe tabbladen toevoegen
        for sheet in sheet_names:
            var = tk.BooleanVar(value=True)
            self.sheet_vars[sheet] = var

            checkbox = ttk.Checkbutton(
                self.sheet_frame,
                text=sheet,
                variable=var,
                command=self.update_next_button
            )

            checkbox.pack(anchor="w", pady=2)

            checkbox.bind("<MouseWheel>", self.on_mousewheel)

        self.next_button.config(state="normal")

    # --------------------------------------------------------
    # TABBLADSELECTIE
    # --------------------------------------------------------

    def update_next_button(self):

        if self.current_step == 2:

            selected = any(
                var.get()
                for var in self.sheet_vars.values()
            )

            self.next_button.config(
                state="normal" if selected else "disabled"
            )

    def select_all(self):
        for var in self.sheet_vars.values():
            var.set(True)
        self.update_next_button()

    def deselect_all(self):
        for var in self.sheet_vars.values():
            var.set(False)
        self.update_next_button()

    # --------------------------------------------------------
    # OPSLAGLOCATIE SELECTEREN
    # --------------------------------------------------------

    def select_output(self):

        if not self.excel_path:
            messagebox.showwarning(
                "Waarschuwing",
                "Selecteer eerst een Excelbestand."
            )
            return
        
        path = filedialog.asksaveasfilename(
            title="Document opslaan als",
            defaultextension=".docx",
            initialdir=str(Path(self.excel_path).parent),
            initialfile=Path(self.output_path.get()).name,
            filetypes=[("Word documenten", "*.docx")],
        )

        if path:
            self.output_path.set(path)

    # --------------------------------------------------------
    # EXPORTEREN
    # --------------------------------------------------------

    def export(self):

        if not self.excel_path:
            messagebox.showwarning(
                "Foutmelding: Geen bestand",
                "Selecteer eerst een Excelbestand."
            )
            return

        selected = [
            name
            for name, var in self.sheet_vars.items()
            if var.get()
        ]

        if not selected:
            messagebox.showwarning(
                "Foutmelding: Geen tabbladen",
                "Selecteer minstens één tabblad om te verwerken."
            )
            return
        
        output_path = self.output_path.get().strip()

        if not output_path:
            messagebox.showwarning(
                "Foutmelding: Geen opslaglocatie",
                "Selecteer eerst een opslaglocatie voor het Word-bestand."
            )
            return
        
        if Path(output_path).suffix.lower() != ".docx":
            messagebox.showwarning(
                "Foutmelding: Ongeldig bestandstype",
                "Het outputbestand moet een .docx bestand zijn."
            )
            return
        
        if Path(output_path).exists():
            overwrite = messagebox.askyesno(
                "Bestand bestaat al",
                f"Het bestand '{Path(output_path).name}' bestaat al.\n\nWil je het overschrijven?"
            )

            if not overwrite:
                return
            
        try:
            self.export_button.config(state="disabled")
            self.root.config(cursor="watch")
            self.root.update_idletasks()

            export_to_word(
                self.excel_path,
                output_path,
                selected,
                self.page_breaks.get()
            )

            messagebox.showinfo(
                "Gereed",
                f"Het Word-document is succesvol aangemaakt:\n\n{output_path}"
            )

        except Exception as e:
            messagebox.showerror(
                "Foutmelding: Export mislukt",
                f"Er is een fout opgetreden tijdens het exporteren.\n\nFout: {e}"
            )

        finally:
            self.root.config(cursor="")
            self.export_button.config(state="normal")

# ============================================================
# START APPLICATIE
# ============================================================

if __name__ == "__main__":

    try:
        root = tk.Tk()

        app = InventarisApp(root)

        root.mainloop()

    except Exception:
        messagebox.showerror(
            "Foutmelding: Applicatiefout",
            "Er is een onverwachte fout opgetreden:\n\n"
            + traceback.format_exc()
        )  