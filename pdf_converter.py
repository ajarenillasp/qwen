import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
from pdf2image import convert_from_path
import pytesseract
from PIL import Image
import io
import pdfplumber
from docx import Document
from docx.shared import Inches, Pt
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches as PptxInches

# Configuración de Tesseract (ajustar según tu sistema operativo)
# Windows: pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
# Linux/Mac: generalmente no es necesario si está en el PATH

class PDFConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF Converter - OCR")
        self.root.geometry("600x400")
        
        # Variables
        self.pdf_path = tk.StringVar()
        self.output_format = tk.StringVar(value="word")
        self.output_path = tk.StringVar()
        
        self.create_widgets()
    
    def create_widgets(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Selección de archivo PDF
        ttk.Label(main_frame, text="Archivo PDF:").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.pdf_path, width=50).grid(row=0, column=1, pady=5)
        ttk.Button(main_frame, text="Buscar...", command=self.browse_pdf).grid(row=0, column=2, pady=5)
        
        # Selección de formato de salida
        ttk.Label(main_frame, text="Formato de salida:").grid(row=1, column=0, sticky=tk.W, pady=5)
        format_frame = ttk.Frame(main_frame)
        format_frame.grid(row=1, column=1, columnspan=2, sticky=tk.W, pady=5)
        
        ttk.Radiobutton(format_frame, text="Word (.docx)", variable=self.output_format, value="word").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(format_frame, text="Excel (.xlsx)", variable=self.output_format, value="excel").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(format_frame, text="PowerPoint (.pptx)", variable=self.output_format, value="powerpoint").pack(side=tk.LEFT, padx=5)
        
        # Selección de carpeta de salida
        ttk.Label(main_frame, text="Carpeta de salida:").grid(row=2, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.output_path, width=50).grid(row=2, column=1, pady=5)
        ttk.Button(main_frame, text="Buscar...", command=self.browse_output).grid(row=2, column=2, pady=5)
        
        # Botón de conversión
        convert_btn = ttk.Button(main_frame, text="Convertir", command=self.convert_pdf)
        convert_btn.grid(row=3, column=0, columnspan=3, pady=20)
        
        # Barra de progreso
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', length=400)
        self.progress.grid(row=4, column=0, columnspan=3, pady=10)
        
        # Estado
        self.status_label = ttk.Label(main_frame, text="Listo para convertir")
        self.status_label.grid(row=5, column=0, columnspan=3)
    
    def browse_pdf(self):
        filename = filedialog.askopenfilename(
            title="Seleccionar PDF",
            filetypes=[("PDF files", "*.pdf")]
        )
        if filename:
            self.pdf_path.set(filename)
    
    def browse_output(self):
        directory = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if directory:
            self.output_path.set(directory)
    
    def is_scanned_pdf(self, pdf_path):
        """Detecta si un PDF es escaneado (imagen) o tiene texto seleccionable"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages[:3]:  # Revisar primeras 3 páginas
                    if page.extract_text():
                        return False  # Tiene texto, no es escaneado
            return True  # No encontró texto, probablemente escaneado
        except:
            return True  # Si hay error, asumimos que es escaneado
    
    def extract_text_with_ocr(self, pdf_path):
        """Extrae texto usando OCR de imágenes del PDF"""
        pages_text = []
        try:
            images = convert_from_path(pdf_path, dpi=300)
            for i, image in enumerate(images):
                # OCR con soporte para inglés y español
                text = pytesseract.image_to_string(image, lang='eng+spa')
                pages_text.append(text)
        except Exception as e:
            messagebox.showerror("Error OCR", f"Error al procesar OCR: {str(e)}")
            return []
        return pages_text
    
    def extract_text_direct(self, pdf_path):
        """Extrae texto directamente si el PDF tiene texto seleccionable"""
        pages_text = []
        pages_images = []
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    pages_text.append(text)
                    # Extraer imágenes de la página
                    page_images = page.images
                    pages_images.append(page_images)
        except Exception as e:
            messagebox.showerror("Error", f"Error al leer PDF: {str(e)}")
            return [], []
        return pages_text, pages_images
    
    def convert_to_word(self, pages_text, output_file):
        """Convierte texto a documento Word"""
        doc = Document()
        
        for i, text in enumerate(pages_text):
            if text.strip():
                doc.add_heading(f'Página {i+1}', level=1)
                doc.add_paragraph(text)
            if i < len(pages_text) - 1:
                doc.add_page_break()
        
        doc.save(output_file)
    
    def convert_to_excel(self, pages_text, output_file):
        """Convierte texto a hoja de cálculo Excel"""
        wb = Workbook()
        ws = wb.active
        ws.title = "PDF Content"
        
        row = 1
        for i, text in enumerate(pages_text):
            ws.cell(row=row, column=1, value=f"=== Página {i+1} ===")
            row += 1
            
            if text.strip():
                lines = text.split('\n')
                for line in lines:
                    ws.cell(row=row, column=1, value=line)
                    row += 1
            
            row += 1  # Espacio entre páginas
        
        wb.save(output_file)
    
    def convert_to_powerpoint(self, pages_text, output_file):
        """Convierte texto a presentación PowerPoint"""
        prs = Presentation()
        
        for i, text in enumerate(pages_text):
            slide = prs.slides.add_slide(prs.slide_layouts[1])  # Layout de título y contenido
            
            # Título
            title = slide.shapes.title
            title.text = f"Página {i+1}"
            
            # Contenido
            content = slide.placeholders[1]
            if text.strip():
                content.text = text[:2000]  # Limitar texto por diapositiva
        
        prs.save(output_file)
    
    def convert_pdf(self):
        pdf_path = self.pdf_path.get()
        output_dir = self.output_path.get()
        output_format = self.output_format.get()
        
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showerror("Error", "Por favor seleccione un archivo PDF válido")
            return
        
        if not output_dir:
            messagebox.showerror("Error", "Por favor seleccione una carpeta de salida")
            return
        
        # Iniciar proceso
        self.progress.start()
        self.status_label.config(text="Procesando...")
        self.root.update()
        
        try:
            # Determinar si necesita OCR
            needs_ocr = self.is_scanned_pdf(pdf_path)
            
            if needs_ocr:
                self.status_label.config(text="Aplicando OCR...")
                self.root.update()
                pages_text = self.extract_text_with_ocr(pdf_path)
            else:
                self.status_label.config(text="Extrayendo texto...")
                self.root.update()
                pages_text, _ = self.extract_text_direct(pdf_path)
            
            # Generar nombre de archivo de salida
            base_name = os.path.splitext(os.path.basename(pdf_path))[0]
            
            if output_format == "word":
                output_file = os.path.join(output_dir, f"{base_name}.docx")
                self.convert_to_word(pages_text, output_file)
            elif output_format == "excel":
                output_file = os.path.join(output_dir, f"{base_name}.xlsx")
                self.convert_to_excel(pages_text, output_file)
            elif output_format == "powerpoint":
                output_file = os.path.join(output_dir, f"{base_name}.pptx")
                self.convert_to_powerpoint(pages_text, output_file)
            
            self.progress.stop()
            self.status_label.config(text=f"¡Conversión completada!")
            messagebox.showinfo("Éxito", f"Archivo convertido exitosamente:\n{output_file}")
            
        except Exception as e:
            self.progress.stop()
            self.status_label.config(text="Error en la conversión")
            messagebox.showerror("Error", f"Error durante la conversión: {str(e)}")

def main():
    root = tk.Tk()
    app = PDFConverterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
