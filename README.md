# PDF Converter con OCR

Aplicación de escritorio para convertir archivos PDF a Word, Excel o PowerPoint, con soporte OCR automático cuando sea necesario.

## Características

- **Conversión a múltiples formatos**: Word (.docx), Excel (.xlsx), PowerPoint (.pptx)
- **OCR automático**: Detecta si el PDF es escaneado y aplica OCR automáticamente
- **Multilenguaje**: Soporte para inglés y español simultáneamente
- **Interfaz gráfica simple**: Fácil de usar con botones y selectores
- **Procesamiento local**: Todo se ejecuta en tu computadora, sin subir archivos a la nube

## Requisitos previos

### 1. Instalar Tesseract OCR

**Windows:**
- Descargar desde: https://github.com/UB-Mannheim/tesseract/wiki
- Instalar en la ruta predeterminada: `C:\Program Files\Tesseract-OCR`
- Agregar al PATH del sistema o modificar la línea 16 del código

**Linux (Ubuntu/Debian):**
```bash
sudo apt-get install tesseract-ocr
sudo apt-get install tesseract-ocr-spa tesseract-ocr-eng
```

**macOS:**
```bash
brew install tesseract
brew install tesseract-lang
```

### 2. Instalar Poppler (necesario para pdf2image)

**Windows:**
- Descargar desde: http://blog.alivate.com.au/poppler-windows/
- Extraer y agregar la carpeta `bin` al PATH del sistema

**Linux (Ubuntu/Debian):**
```bash
sudo apt-get install poppler-utils
```

**macOS:**
```bash
brew install poppler
```

### 3. Instalar dependencias de Python

```bash
pip install -r requirements.txt
```

## Uso

1. Ejecutar la aplicación:
```bash
python pdf_converter.py
```

2. En la interfaz gráfica:
   - Click en "Buscar..." para seleccionar el archivo PDF
   - Seleccionar el formato de salida deseado (Word, Excel o PowerPoint)
   - Click en "Buscar..." para seleccionar la carpeta de destino
   - Click en "Convertir"

3. La aplicación detectará automáticamente si el PDF necesita OCR y procesará el archivo.

## Notas importantes

- **Primera ejecución**: La primera vez que uses OCR, Tesseract descargará los modelos de lenguaje (inglés y español). Esto puede tomar unos minutos.
- **Rendimiento**: El OCR puede ser lento dependiendo del tamaño del PDF y la potencia de tu computadora.
- **Precisión**: OCR funciona mejor con documentos escaneados en alta resolución (300 DPI o más).
- **Formato**: La aplicación extrae el texto manteniendo la estructura básica, pero el formato visual exacto puede variar.

## Solución de problemas

### Error: "Tesseract no encontrado"
- Verifica que Tesseract esté instalado
- En Windows, descomenta y modifica la línea 16 en `pdf_converter.py`:
  ```python
  pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
  ```

### Error: "poppler not found"
- Verifica que Poppler esté instalado y en el PATH del sistema

### Error: "Language data not found"
- Instala los paquetes de idioma para Tesseract:
  ```bash
  # Linux
  sudo apt-get install tesseract-ocr-spa tesseract-ocr-eng
  
  # macOS
  brew install tesseract-lang
  ```

## Estructura del proyecto

```
/workspace
├── pdf_converter.py      # Aplicación principal
├── requirements.txt      # Dependencias de Python
└── README.md            # Este archivo
```

## Licencia

Este proyecto es de uso libre y puede ser modificado según tus necesidades.
