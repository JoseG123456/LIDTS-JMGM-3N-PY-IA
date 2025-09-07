import os
import csv
import shutil
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Optional deps
MISSING = []
try:
    from PIL import Image, ImageTk
except Exception:
    MISSING.append("pillow")
    Image = None
    ImageTk = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
except Exception:
    MISSING.append("openpyxl")
    Workbook = None
    Font = Alignment = PatternFill = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
except Exception:
    MISSING.append("reportlab")
    A4 = None

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.normpath(os.path.join(APP_DIR, "..", "Data"))
PHOTOS_DIR = os.path.join(DATA_DIR, "Photos")
CSV_PATH = os.path.join(DATA_DIR, "historial.csv")
XLSX_PATH = os.path.join(DATA_DIR, "historial.xlsx")
PDF_PATH = os.path.join(DATA_DIR, "historial.pdf")

os.makedirs(PHOTOS_DIR, exist_ok=True)

HEADERS = ["ID", "Timestamp", "Nombre", "Apellido", "Telefono", "Estatura", "Edad", "Genero", "Foto"]

def now_iso():
    return time.strftime("%Y-%m-%d %H:%M:%S")

def is_number(txt):
    try:
        float(txt)
        return True
    except:
        return False

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("3NLIDTS-JoseGrajales-04.1")
        self.geometry("1000x640")
        self.resizable(False, False)

        # Modern-ish style
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except:
            pass
        style.configure("Treeview.Heading", font=("Arial", 10, "bold"))
        style.configure("TButton", font=("Arial", 9))
        style.configure("TLabel", font=("Arial", 9))
        style.configure("TEntry", font=("Arial", 9))

        self.photo_path = None
        self.records = []  # list of dicts with HEADERS keys

        self._build_form()
        self._build_toolbar()
        self._build_table()
        self._load_csv()

        if MISSING:
            messagebox.showwarning(
                "Dependencias faltantes",
                "Faltan librerias: {}\nInstala con:\n  pip install pillow openpyxl reportlab".format(", ".join(sorted(set(MISSING))))
            )

        self.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------- UI BUILD ----------
    def _lbl(self, text, r, c):
        lbl = ttk.Label(self, text=text)
        lbl.grid(row=r, column=c, sticky="w", padx=10, pady=4)
        return lbl

    def _entry(self, r, c, width=28):
        e = ttk.Entry(self, width=width)
        e.grid(row=r, column=c, sticky="w", padx=10, pady=4)
        return e

    def _build_form(self):
        # Campos
        self._lbl("Nombre", 0, 0);  self.ent_nombre = self._entry(0, 1)
        self._lbl("Apellido", 1, 0); self.ent_apellido = self._entry(1, 1)
        self._lbl("Telefono", 2, 0); self.ent_tel = self._entry(2, 1)
        self._lbl("Estatura", 3, 0); self.ent_est = self._entry(3, 1)  # metros o cm, libre
        self._lbl("Edad", 4, 0);     self.ent_edad = self._entry(4, 1)

        # Genero
        self._lbl("Genero", 5, 0)
        self.genero = tk.StringVar(value="")
        rb1 = ttk.Radiobutton(self, text="Masculino", variable=self.genero, value="Masculino")
        rb2 = ttk.Radiobutton(self, text="Femenino", variable=self.genero, value="Femenino")
        rb1.grid(row=5, column=1, sticky="w", padx=10)
        rb2.grid(row=5, column=1, sticky="w", padx=120)

        # Foto
        self._lbl("Foto de perfil", 0, 2)
        self.img_label = ttk.Label(self, text="(sin foto)", relief="solid", width=24)
        self.img_label.grid(row=1, column=2, rowspan=4, padx=10, pady=4, sticky="n")
        btn_foto = ttk.Button(self, text="Cargar foto", command=self.cargar_foto)
        btn_foto.grid(row=5, column=2, sticky="n", padx=10)

    def _build_toolbar(self):
        # Botonera
        btn_guardar = ttk.Button(self, text="Guardar", command=self.guardar)
        btn_borrar = ttk.Button(self, text="Borrar", command=self.borrar_campos)
        btn_exportar = ttk.Button(self, text="Exportar", command=self.exportar)
        btn_eliminar = ttk.Button(self, text="Eliminar seleccion", command=self.eliminar_seleccion)
        btn_salir = ttk.Button(self, text="Salir", command=self.on_close)

        btn_guardar.grid(row=6, column=1, sticky="w", padx=10, pady=8)
        btn_borrar.grid(row=6, column=1, sticky="w", padx=100, pady=8)
        btn_exportar.grid(row=6, column=1, sticky="w", padx=190, pady=8)
        btn_eliminar.grid(row=6, column=1, sticky="w", padx=280, pady=8)
        btn_salir.grid(row=6, column=1, sticky="w", padx=430, pady=8)

        # Buscador
        ttk.Separator(self, orient="horizontal").grid(row=7, column=0, columnspan=4, sticky="ew", padx=10, pady=6)
        self._lbl("Buscar", 8, 0)
        self.ent_buscar = ttk.Entry(self, width=30)
        self.ent_buscar.grid(row=8, column=1, sticky="w", padx=10)
        self.ent_buscar.bind("<KeyRelease>", self._on_search)

    def _build_table(self):
        cols = tuple(HEADERS)
        self.tree = ttk.Treeview(self, columns=cols, show="headings", height=14)
        for c in cols:
            self.tree.heading(c, text=c)
        # tamanos
        self.tree.column("ID", width=80, anchor="w")
        self.tree.column("Timestamp", width=130, anchor="w")
        self.tree.column("Nombre", width=120, anchor="w")
        self.tree.column("Apellido", width=120, anchor="w")
        self.tree.column("Telefono", width=110, anchor="w")
        self.tree.column("Estatura", width=90, anchor="w")
        self.tree.column("Edad", width=70, anchor="w")
        self.tree.column("Genero", width=100, anchor="w")
        self.tree.column("Foto", width=220, anchor="w")

        self.tree.grid(row=9, column=0, columnspan=3, padx=10, pady=6, sticky="nsew")
        self.grid_rowconfigure(9, weight=1)
        self.grid_columnconfigure(2, weight=1)

        # Scrollbars
        scroll_y = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll_x = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        scroll_y.grid(row=9, column=3, sticky="ns")
        scroll_x.grid(row=10, column=0, columnspan=3, sticky="ew", padx=10)

    # ---------- HELPERS ----------
    def _validate_inputs(self):
        nombre = self.ent_nombre.get().strip()
        apellido = self.ent_apellido.get().strip()
        edad = self.ent_edad.get().strip()
        estatura = self.ent_est.get().strip()
        tel = self.ent_tel.get().strip()

        # Requeridos
        if not nombre or not apellido or not edad:
            messagebox.showerror("Error", "Nombre, Apellido y Edad son obligatorios")
            return False

        # Numericos
        if not edad.isdigit() or int(edad) < 0 or int(edad) > 120:
            messagebox.showerror("Error", "Edad debe ser un entero valido (0-120)")
            return False

        if estatura and not is_number(estatura):
            messagebox.showerror("Error", "Estatura debe ser numero")
            return False

        # Telefono simple (solo digitos, opcional)
        if tel and not tel.replace("+", "", 1).replace("-", "").isdigit():
            messagebox.showerror("Error", "Telefono invalido (solo digitos, +, -)")
            return False

        return True

    def _next_id(self):
        if not self.records:
            return 1
        try:
            return max(int(r["ID"]) for r in self.records) + 1
        except:
            return len(self.records) + 1

    def _apply_filter(self, text):
        text = text.lower()
        # limpiar
        for item in self.tree.get_children():
            self.tree.delete(item)
        # filtrar
        for r in self.records:
            row_str = " ".join([str(r[k]) for k in ["Nombre", "Apellido", "Telefono"]])
            if text in row_str.lower():
                self.tree.insert("", "end", values=[r[h] for h in HEADERS])

    def _refresh_tree_full(self):
        self._apply_filter("")  # recarga todo

    # ---------- ACTIONS ----------
    def cargar_foto(self):
        path = filedialog.askopenfilename(
            title="Seleccionar imagen",
            filetypes=[("Imagen", "*.png;*.jpg;*.jpeg;*.bmp")]
        )
        if not path:
            return
        dest = os.path.join(PHOTOS_DIR, os.path.basename(path))
        try:
            shutil.copy2(path, dest)
        except Exception as e:
            messagebox.showerror("Error", "No se pudo copiar la imagen: {}".format(e))
            return
        self.photo_path = dest
        if Image is not None:
            try:
                im = Image.open(dest)
                im.thumbnail((200, 200))
                self.tkimg = ImageTk.PhotoImage(im)
                self.img_label.configure(image=self.tkimg, text="")
            except Exception:
                self.img_label.configure(text=os.path.basename(dest))
        else:
            self.img_label.configure(text=os.path.basename(dest))

    def guardar(self):
        if not self._validate_inputs():
            return

        row = {
            "ID": str(self._next_id()),
            "Timestamp": now_iso(),
            "Nombre": self.ent_nombre.get().strip(),
            "Apellido": self.ent_apellido.get().strip(),
            "Telefono": self.ent_tel.get().strip(),
            "Estatura": self.ent_est.get().strip(),
            "Edad": self.ent_edad.get().strip(),
            "Genero": self.genero.get().strip(),
            "Foto": self.photo_path or ""
        }
        self.records.append(row)
        self.tree.insert("", "end", values=[row[h] for h in HEADERS])
        self._save_csv()
        messagebox.showinfo("OK", "Valores registrados")

    def borrar_campos(self):
        self.ent_nombre.delete(0, "end")
        self.ent_apellido.delete(0, "end")
        self.ent_tel.delete(0, "end")
        self.ent_est.delete(0, "end")
        self.ent_edad.delete(0, "end")
        self.genero.set("")
        self.photo_path = None
        self.img_label.configure(image="", text="(sin foto)")

    def eliminar_seleccion(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Info", "No hay seleccion")
            return
        ids_a_borrar = set()
        for item in sel:
            vals = self.tree.item(item, "values")
            if vals:
                ids_a_borrar.add(vals[0])  # ID
        # borra de memoria
        self.records = [r for r in self.records if r["ID"] not in ids_a_borrar]
        # refresca vista y CSV
        self._refresh_tree_full()
        self._save_csv()
        messagebox.showinfo("OK", "Registro(s) eliminado(s)")

    def exportar(self):
        try:
            self._export_xlsx()
            self._export_pdf()
            messagebox.showinfo("OK", "Exportado a XLSX y PDF en la carpeta Data")
        except Exception as e:
            messagebox.showerror("Error", "Error al exportar: {}".format(e))

    def _on_search(self, event=None):
        text = self.ent_buscar.get().strip()
        self._apply_filter(text)

    # ---------- PERSISTENCIA ----------
    def _load_csv(self):
        if not os.path.exists(CSV_PATH):
            return
        with open(CSV_PATH, "r", newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                # Backfill por si vienen CSVs viejos sin columnas nuevas
                for h in HEADERS:
                    if h not in row:
                        row[h] = ""
                self.records.append(row)
        self._refresh_tree_full()

    def _save_csv(self):
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(CSV_PATH, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=HEADERS)
            writer.writeheader()
            writer.writerows(self.records)

    # ---------- EXPORTS ----------
    def _export_xlsx(self):
        if Workbook is None:
            raise RuntimeError("Falta libreria openpyxl")
        wb = Workbook()
        ws = wb.active
        ws.title = "Historial"

        # headers
        ws.append(HEADERS)
        # rows
        for r in self.records:
            ws.append([r[h] for h in HEADERS])

        # estilos basicos
        if Font and Alignment:
            # bold headers
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="left", vertical="center")
            # zebra
            if PatternFill:
                for idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
                    if idx % 2 == 0:
                        for c in row:
                            c.fill = PatternFill(start_color="FFF5F5F5", end_color="FFF5F5F5", fill_type="solid")

        # autofit simple y autofiltro
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = max(12, min(50, max_len + 2))
        ws.auto_filter.ref = ws.dimensions

        wb.save(XLSX_PATH)

    def _export_pdf(self):
        if A4 is None:
            raise RuntimeError("Falta libreria reportlab")
        doc = SimpleDocTemplate(PDF_PATH, pagesize=A4, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
        styles = getSampleStyleSheet()
        story = [Paragraph("Historial", styles["Title"]), Spacer(1, 12)]

        data = [HEADERS] + [[r[h] for h in HEADERS] for r in self.records]
        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
            ("ALIGN", (0,0), (-1,-1), "LEFT"),
        ]))
        # zebra rows
        for i in range(1, len(data)):
            if i % 2 == 0:
                table.setStyle(TableStyle([("BACKGROUND", (0,i), (-1,i), colors.whitesmoke)]))

        story.append(table)
        doc.build(story)

    # ---------- MISC ----------
    def on_close(self):
        # confirma cerrar
        self.destroy()

if __name__ == "__main__":
    App().mainloop()

