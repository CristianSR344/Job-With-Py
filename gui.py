import tkinter as tk
from tkinter import filedialog, Menu, Text, Scrollbar, messagebox, END
import os
import re
import tabula
from PyPDF2 import PdfReader, PdfWriter

class GUI:
    def __init__(self, master):
        self.master = master
        self.master.title("Seguros de Vida")
        self.master.geometry("1080x600")

        self.current_file = ""

        self.frame_buttons = tk.Frame(master)
        self.frame_buttons.pack(side="top", fill="x")

        self.frame_main = tk.Frame(master)
        self.frame_main.pack(expand=True, fill="both")

        self.frame_editor = tk.Frame(self.frame_main)
        self.frame_editor.pack(side="left", expand=True, fill="both")

        self.frame_output = tk.Frame(self.frame_main, bg="#1e1e1e")
        self.frame_output.pack(side="right", fill="y")

        self.text_box = Text(self.frame_editor, wrap="word", font=("Consolas", 12), bg="white")
        self.text_box.pack(expand=True, fill="both")

        self.scroll_bar = Scrollbar(self.text_box)
        self.scroll_bar.pack(side="right", fill="y")
        self.text_box.config(yscrollcommand=self.scroll_bar.set)
        self.scroll_bar.config(command=self.text_box.yview)

        self.console = Text(self.frame_output, height=10, bg="black", fg="white", font=("Consolas", 10))
        self.console.pack(expand=True, fill="both")
        self.console.insert(END, "Consola de salida...\n")
        self.console.config(state="disabled")


        tk.Button(self.frame_buttons, text="Abrir", command=self.open_file).pack(side="left")
        tk.Button(self.frame_buttons, text="Guardar", command=self.save_file).pack(side="left")
        
    def append_console(self, message, color="white"):
        self.console.config(state="normal")
        self.console.insert(END, message + "\n")
        self.console.tag_configure(color, foreground=color)
        self.console.tag_add(color, "end-2l", "end-1l")
        self.console.see("end")
        self.console.config(state="disabled")

    def extract_insured_name_from_pdf(self, pdf_path: str) -> str | None:
        """
        Intenta extraer 'Nombre del Asegurado' del texto del PDF.
        1) Usa PyPDF2 para extraer texto de todas las páginas.
        2) Busca con regex el valor después de 'Nombre del Asegurado'.
        3) Si no encuentra, como respaldo intenta con Tabula (por si viene en tabla).
        """
        # --- Primer intento: texto crudo con PyPDF2
        try:
            reader = PdfReader(pdf_path)
            full_text = ""
            for page in reader.pages:
                full_text += (page.extract_text() or "") + "\n"

            # Variantes del rótulo (con/ sin acentos, mayúsculas)
            patrones = [
                r"Nombre\s+del\s+Asegurado\s*[:\-]?\s*(.+)",
                r"Nombre\s+de+l?\s+asegurad[oa]\s*[:\-]?\s*(.+)",  # tolerante a “de el”
            ]
            for pat in patrones:
                m = re.search(pat, full_text, flags=re.IGNORECASE)
                if m:
                    # Toma una sola línea (hasta salto) y límpiala
                    nombre = m.group(1).splitlines()[0].strip()
                    # A veces el PDF deja colas de palabras; corta en mayúsculas largas si hay ruido
                    return nombre
        except Exception:
            pass
   
        # --- Respaldo: intentar con Tabula por si viene tabulado
        try:
            dfs = tabula.read_pdf(pdf_path, pages="all", multiple_tables=True)
            for df in dfs:
                for col in df.columns:
                    # Busca nombre del rótulo en columnas
                    if isinstance(col, str) and "nombre" in col.lower() and "asegur" in col.lower():
                        # Toma la primera fila no vacía de esa columna
                        serie = df[col].dropna().astype(str)
                        if not serie.empty:
                            return serie.iloc[0].strip()
                # O buscar por celdas sueltas
                for _, row in df.iterrows():
                    for val in row.astype(str).values:
                        if re.search(r"Nombre\s+del\s+Asegurado", val, flags=re.IGNORECASE):
                            # Si la celda es tipo "Nombre del Asegurado   SAENZ ..."
                            tail = re.sub(r"(?i)Nombre\s+del\s+Asegurado\s*[:\-]?\s*", "", val).strip()
                            if tail:
                                return tail
        except Exception:
            pass

        return None

    def save_two_pages_with_name(self, src_pdf: str, insured_name: str):
        """
        Copia las 2 primeras páginas a un nuevo PDF y lo nombra con el asegurado.
        """
        try:
            reader = PdfReader(src_pdf)
            writer = PdfWriter()

            # Asegura que tenga al menos 2 páginas (tu documento tiene 2)
            n = min(2, len(reader.pages))
            for i in range(n):
                writer.add_page(reader.pages[i])

            # Sanitiza el nombre para el filename
            safe_name = re.sub(r'[\\/*?:"<>|]+', "_", insured_name).strip()
            base_dir = os.path.dirname(src_pdf)
            out_path = os.path.join(base_dir, f"{safe_name}.pdf")

            with open(out_path, "wb") as f:
                writer.write(f)

            self.append_console(f"PDF guardado: {out_path}", "green")
        except Exception as e:
            self.append_console(f"Error al guardar PDF: {e}", "red")

    def open_file(self):
        file = filedialog.askopenfilename(
            title="Selecciona un archivo",
            filetypes=(("Archivos PDF", "*.pdf"), ("Todos los archivos", "*.*"))
        )
        if file:
            self.current_file = file
            try:
                # 1) Extrae el nombre del asegurado
                insured_name = self.extract_insured_name_from_pdf(file)

                # 2) Muestra en el editor y en consola
                self.text_box.delete(1.0, END)
                if insured_name:
                    self.text_box.insert(END, f"Nombre del Asegurado: {insured_name}\n")
                    self.append_console(f"Nombre del Asegurado: {insured_name}", "green")
                else:
                    self.text_box.insert(END, "No se pudo encontrar el 'Nombre del Asegurado'.\n")
                    self.append_console("No se encontró el 'Nombre del Asegurado'.", "red")
                    return

                # 3) Genera un nuevo PDF con las 2 páginas y el nombre en el filename
                self.save_two_pages_with_name(file, insured_name)

            except Exception as e:
                self.append_console(f"Error al procesar el PDF: {str(e)}", "red")
    def save_file(self):
        if self.current_file:
            with open(self.current_file, "w", encoding="utf-8") as f:
                content = self.text_box.get(1.0, END)
                f.write(content)
            self.append_console("Archivo guardado.", "green")
        else:
            messagebox.showwarning("Guardar", "No hay un archivo abierto para guardar.")
    
