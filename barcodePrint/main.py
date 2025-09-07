# =====================
# Fin du script : interface graphique uniquement
# =====================
# =====================
# Import des modules
# =====================
import barcode
from barcode.writer import ImageWriter
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from io import BytesIO
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import win32print
import os
import sys

def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)

class BarcodeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Impression Code-Barres emplacement")
        self.root.geometry("540x160")  # Fenêtre plus compacte
        self.root.iconbitmap(resource_path("barcode.ico"))  # Icône personnalisée compatible PyInstaller
        self.filename = None
        self.codes = None
        self.format_ok = False
        self.create_widgets()

    def create_widgets(self):
        font_medium = ("Helvetica", 12)
        btn_width = 12
        btn_height = 1
        self.label_emplacement = tk.Label(self.root, text="Emplacement :", font=font_medium)
        self.label_emplacement.grid(row=0, column=0, padx=(20,10), pady=10)
        self.entry_emplacement = tk.Entry(self.root, width=24, font=font_medium)
        self.entry_emplacement.grid(row=0, column=1, padx=10, pady=10)
        self.entry_emplacement.bind('<KeyRelease>', self.format_emplacement)

        self.picking_var = tk.BooleanVar()
        self.picking_check = tk.Checkbutton(self.root, text="Picking", variable=self.picking_var, font=font_medium)
        self.picking_check.grid(row=1, column=1, padx=10, pady=(0,10), sticky="w")

        self.btn_import = tk.Button(self.root, text="Importer fichier", command=self.import_file, font=font_medium, width=btn_width, height=btn_height)
        self.btn_import.grid(row=0, column=2, padx=10, pady=10)

        self.btn_imprimer = tk.Button(self.root, text="Imprimer", command=self.imprimer, state=tk.DISABLED, font=font_medium, width=btn_width, height=btn_height)
        self.btn_imprimer.grid(row=2, column=0, padx=(20,10), pady=20)

        self.btn_zpl = tk.Button(self.root, text="Fichier ZPL", command=self.generer_zpl, state=tk.DISABLED, font=font_medium, width=btn_width, height=btn_height)
        self.btn_zpl.grid(row=2, column=1, padx=10, pady=20)

        self.btn_pdf = tk.Button(self.root, text="PDF", command=self.generer_pdf, state=tk.DISABLED, font=font_medium, width=btn_width, height=btn_height)
        self.btn_pdf.grid(row=2, column=2, padx=10, pady=20)

    def format_emplacement(self, event=None):
        value = self.entry_emplacement.get()
        # Retirer les tirets pour ne garder que les caractères
        raw = value.replace('-', '')
        raw = raw[:8]
        # Gestion du backspace : si on efface un tiret, ne pas le remettre
        if event and event.keysym == 'BackSpace':
            # Si le curseur est juste après un tiret, on laisse l'utilisateur effacer
            self.entry_emplacement.delete(0, tk.END)
            self.entry_emplacement.insert(0, value)
            self.check_entry()
            return
        # Formatage automatique avec tirets
        formatted = ''
        if len(raw) >= 1:
            formatted += raw[:3]
            if len(raw) >= 3:
                formatted += '-'
        if len(raw) >= 4:
            formatted += raw[3:5]
            if len(raw) >= 5:
                formatted += '-'
        if len(raw) >= 6:
            formatted += raw[5]
            if len(raw) >= 6:
                formatted += '-'
        if len(raw) >= 7:
            formatted += raw[6]
        if len(raw) == 8:
            formatted += raw[7]
        self.entry_emplacement.delete(0, tk.END)
        self.entry_emplacement.insert(0, formatted)
        self.check_entry()

    def check_entry(self, event=None):
        text = self.entry_emplacement.get()
        if len(text) == 10 and not self.filename:
            self.btn_imprimer.config(state=tk.NORMAL)
            self.btn_zpl.config(state=tk.NORMAL)
            self.btn_pdf.config(state=tk.NORMAL)
        else:
            self.btn_imprimer.config(state=tk.DISABLED)
            self.btn_zpl.config(state=tk.DISABLED)
            self.btn_pdf.config(state=tk.DISABLED)

    def import_file(self):
        filename = filedialog.askopenfilename(title="Choisir le fichier Excel", filetypes=[("Excel files", "*.xlsx;*.xls")])
        if not filename:
            return
        try:
            df = pd.read_excel(filename, dtype=str)
            codes = df.iloc[:, 0].dropna().tolist()
            if not codes or not isinstance(codes[0], str):
                raise ValueError("Le fichier doit contenir des codes dans la colonne A.")
            self.filename = filename
            self.codes = codes
            self.format_ok = True
            self.entry_emplacement.config(state=tk.DISABLED)
            self.btn_imprimer.config(state=tk.NORMAL)
            self.btn_zpl.config(state=tk.NORMAL)
            self.btn_pdf.config(state=tk.NORMAL)
            messagebox.showinfo("Fichier importé", f"{len(codes)} codes trouvés dans le fichier.")
        except Exception as e:
            messagebox.showerror("Erreur de format", f"Format de fichier incorrect : {e}")
            self.filename = None
            self.codes = None
            self.format_ok = False
            self.entry_emplacement.config(state=tk.NORMAL)
            self.btn_imprimer.config(state=tk.DISABLED)
            self.btn_zpl.config(state=tk.DISABLED)
            self.btn_pdf.config(state=tk.DISABLED)

    def imprimer(self):
        # Sélection de l'imprimante locale via une fenêtre avec liste déroulante
        printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        if not printers:
            messagebox.showerror("Erreur", "Aucune imprimante locale trouvée.")
            return
        printer_window = tk.Toplevel(self.root)
        printer_window.title("Sélectionnez l'imprimante")
        tk.Label(printer_window, text="Choisissez l'imprimante :").pack(padx=10, pady=10)
        printer_var = tk.StringVar()
        printer_combo = ttk.Combobox(printer_window, textvariable=printer_var, values=printers, state="readonly", width=40)
        printer_combo.pack(padx=10, pady=10)
        printer_combo.current(0)
        def valider():
            selected_printer = printer_var.get()
            printer_window.destroy()
            if self.format_ok and self.codes:
                codes = self.codes
            else:
                code = self.entry_emplacement.get()
                if len(code) == 10:
                    codes = [code]
                else:
                    messagebox.showerror("Erreur", "Le champ doit contenir exactement 10 caractères.")
                    return
            # Générer le contenu ZPL
            zpl_content = ""
            for code in codes:
                zpl_etiquette = f"^XA\n^FO100,100^BCN,100,Y,N,N\n^FD{code}^FS\n^XZ\n"
                zpl_content += zpl_etiquette
            try:
                hPrinter = win32print.OpenPrinter(selected_printer)
                try:
                    job = win32print.StartDocPrinter(hPrinter, 1, ("ZPL Print", None, "RAW"))
                    win32print.StartPagePrinter(hPrinter)
                    win32print.WritePrinter(hPrinter, zpl_content.encode("utf-8"))
                    win32print.EndPagePrinter(hPrinter)
                    win32print.EndDocPrinter(hPrinter)
                    messagebox.showinfo("Impression", f"ZPL envoyé à l'imprimante : {selected_printer}")
                finally:
                    win32print.ClosePrinter(hPrinter)
            except Exception as e:
                messagebox.showerror("Erreur d'impression", f"Erreur lors de l'envoi à l'imprimante : {e}")
        btn_valider = tk.Button(printer_window, text="Valider", command=valider)
        btn_valider.pack(pady=10)
        printer_window.transient(self.root)
        printer_window.grab_set()
        self.root.wait_window(printer_window)

    def generer_zpl(self):
        # Génération du fichier ZPL avec option Picking
        if self.format_ok and self.codes:
            codes = self.codes
        else:
            code = self.entry_emplacement.get()
            if len(code) == 10:
                codes = [code]
            else:
                messagebox.showerror("Erreur", "Le champ doit contenir exactement 10 caractères.")
                return
        label_width = 800
        label_height = 1200
        barcode_width = 500
        barcode_height = 1160
        barcode_x = 280
        barcode_y = 80
        text_x = 40
        text_size = 150
        text_y = 140
        zpl_content = ""
        for code in codes:
            code = str(code).strip()
            if self.picking_var.get():
                picking_size = 90  # même taille que le texte sous le code-barres
                picking_y = 340     # même Y que le texte sous le code-barres
                picking_x = 650  # tout à droite
                barcode_width_picking = 360
                barcode_x_picking = 280
                zpl_etiquette = f"""^XA
^PW{label_width}
^LL{label_height}
^FO{picking_x},{picking_y}^A0R,{picking_size + 40},{text_size}^FDPicking^FS
^FO{barcode_x_picking},{barcode_y}^BY7,3,{barcode_height-200}^BCR,{barcode_width_picking},N,N,N
^FD{code}^FS
^FO{text_x},{text_y}^A0R,{text_size + 40},{text_size}^FD{code}^FS
^XZ
"""
            else:
                zpl_etiquette = f"""^XA
^PW{label_width}
^LL{label_height}
^FO{barcode_x},{barcode_y}^BY7,3,{barcode_height}^BCR,{barcode_width},N,N,N
^FD{code}^FS
^FO{text_x},{text_y}^A0R,{text_size + 40},{text_size}^FD{code}^FS
^XZ
"""
            zpl_content += zpl_etiquette
        file_path = filedialog.asksaveasfilename(defaultextension=".zpl", filetypes=[("ZPL files", "*.zpl")], title="Enregistrer le fichier ZPL")
        if file_path:
            with open(file_path, "w", encoding="utf-8") as f:
                f.write(zpl_content)
            messagebox.showinfo("Fichier ZPL", f"Fichier ZPL enregistré : {file_path}")
        else:
            messagebox.showinfo("Annulé", "Enregistrement du fichier ZPL annulé.")

    def imprimer(self):
        # Impression directe Zebra avec option Picking
        import win32print
        printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        if not printers:
            messagebox.showerror("Erreur", "Aucune imprimante locale trouvée.")
            return
        printer_window = tk.Toplevel(self.root)
        printer_window.title("Sélectionnez l'imprimante")
        tk.Label(printer_window, text="Choisissez l'imprimante :").pack(padx=10, pady=10)
        printer_var = tk.StringVar()
        printer_combo = ttk.Combobox(printer_window, textvariable=printer_var, values=printers, state="readonly", width=40)
        printer_combo.pack(padx=10, pady=10)
        printer_combo.current(0)
        def valider():
            selected_printer = printer_var.get()
            printer_window.destroy()
            if self.format_ok and self.codes:
                codes = self.codes
            else:
                code = self.entry_emplacement.get()
                if len(code) == 10:
                    codes = [code]
                else:
                    messagebox.showerror("Erreur", "Le champ doit contenir exactement 10 caractères.")
                    return
            label_width = 800
            label_height = 1200
            barcode_width = 500
            barcode_height = 1160
            barcode_x = 280
            barcode_y = 80
            text_x = 40
            text_size = 150
            text_y = 140
            zpl_content = ""
            for code in codes:
                code = str(code).strip()
                if self.picking_var.get():
                    picking_size = 90  # même taille que le texte sous le code-barres
                    picking_y = 340     # même Y que le texte sous le code-barres
                    picking_x = 650  # tout à droite
                    barcode_width_picking = 360
                    barcode_x_picking = 280
                    zpl_etiquette = f"""^XA
    ^PW{label_width}
    ^LL{label_height}
    ^FO{picking_x},{picking_y}^A0R,{picking_size + 40},{text_size}^FDPicking^FS
    ^FO{barcode_x_picking},{barcode_y}^BY7,3,{barcode_height-200}^BCR,{barcode_width_picking},N,N,N
    ^FD{code}^FS
    ^FO{text_x},{text_y}^A0R,{text_size + 40},{text_size}^FD{code}^FS
    ^XZ
    """
                else:
                    zpl_etiquette = f"""^XA
    ^PW{label_width}
    ^LL{label_height}
    ^FO{barcode_x},{barcode_y}^BY7,3,{barcode_height}^BCR,{barcode_width},N,N,N
    ^FD{code}^FS
    ^FO{text_x},{text_y}^A0R,{text_size + 40},{text_size}^FD{code}^FS
    ^XZ
    """
                zpl_content += zpl_etiquette
            try:
                hPrinter = win32print.OpenPrinter(selected_printer)
                try:
                    job = win32print.StartDocPrinter(hPrinter, 1, ("ZPL Print", None, "RAW"))
                    win32print.StartPagePrinter(hPrinter)
                    win32print.WritePrinter(hPrinter, zpl_content.encode("utf-8"))
                    win32print.EndPagePrinter(hPrinter)
                    win32print.EndDocPrinter(hPrinter)
                    messagebox.showinfo("Impression", f"ZPL envoyé à l'imprimante : {selected_printer}")
                finally:
                    win32print.ClosePrinter(hPrinter)
            except Exception as e:
                messagebox.showerror("Erreur d'impression", f"Erreur lors de l'envoi à l'imprimante : {e}")
        btn_valider = tk.Button(printer_window, text="Valider", command=valider)
        btn_valider.pack(pady=10)
        printer_window.transient(self.root)
        printer_window.grab_set()
        self.root.wait_window(printer_window)

    def generer_pdf(self):
        # Génération du fichier PDF avec mise en page 2x2 étiquettes
        if self.format_ok and self.codes:
            codes = self.codes
        else:
            code = self.entry_emplacement.get()
            if len(code) == 10:
                codes = [code]
            else:
                messagebox.showerror("Erreur", "Le champ doit contenir exactement 10 caractères.")
                return
        file_path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")], title="Enregistrer le fichier PDF")
        if not file_path:
            messagebox.showinfo("Annulé", "Enregistrement du fichier PDF annulé.")
            return
        try:
            page_width, page_height = landscape(A4)
            marge_x, marge_y = 5, 20
            etiquette_width = (page_width - 3*marge_x)/2   # 2 colonnes
            etiquette_height = (page_height - 3*marge_y)/2 # 2 lignes
            texte_font_size = 65
            c = canvas.Canvas(file_path, pagesize=landscape(A4))
            x_positions = [marge_x, marge_x + etiquette_width + marge_x]
            y_positions = [page_height - marge_y - etiquette_height, page_height - 2*marge_y - 2*etiquette_height]
            idx = 0
            for code in codes:
                code = str(code)
                writer = ImageWriter()
                # Si Picking coché, hauteur ajustée
                if self.picking_var.get():
                    writer.set_options({
                        'module_height': 4.5,
                        'quiet_zone': 0.0,
                    })
                    barre_height = 165
                else:
                    writer.set_options({
                        'module_height': 8.0,
                        'quiet_zone': 0.0,
                    })
                    barre_height = 200
                code128 = barcode.get('code128', code, writer=writer)
                options = {
                    'write_text': False,
                }
                image_bytes = BytesIO()
                code128.write(image_bytes, options)
                image_bytes.seek(0)
                img = ImageReader(image_bytes)
                col = idx % 2
                row = (idx // 2) % 2
                x = x_positions[col]
                y = y_positions[row]
                # Espacement sous le code-barres toujours identique
                if self.picking_var.get():
                    c.setFont("Helvetica-Bold", 40)
                    c.drawCentredString(x + etiquette_width / 2, y + 240, "Picking")
                    # Décaler le code-barres vers le bas pour ne pas rogner le texte du haut
                    barre_y = y + 60
                else:
                    barre_y = y + 60
                c.drawImage(img, x, barre_y, width=etiquette_width, height=barre_height)
                c.setFont("Helvetica-Bold", texte_font_size)
                c.drawCentredString(x + etiquette_width / 2, y + 5, code)
                idx += 1
                if idx % 4 == 0:
                    c.showPage()
            if idx % 4 != 0:
                c.showPage()
            c.save()
            messagebox.showinfo("PDF", f"Fichier PDF enregistré : {file_path}")
        except Exception as e:
            messagebox.showerror("Erreur PDF", f"Erreur lors de la génération du PDF : {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = BarcodeApp(root)
    root.mainloop()