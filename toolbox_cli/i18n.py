from .config import load_config

_TRANSLATIONS = {
    "en": {
        "goodbye": "Goodbye!",
        "cancelled": "Operation cancelled.",
        "filename": "File",
        "formats": "Formats",
        "grp_docs": "Documents",
        "grp_data": "Data",
        "grp_images": "Images",
        "grp_video": "Video",
        "out_same": "same format",
        "out_other": "another format",
        "out_png_folder": "PNG (folder)",
        "size_smaller": "{pct}% smaller",
        "size_larger": "{pct}% larger",
        "status_legacy": "Opening old Office format: {file}...",
        "status_reading": "Reading sheets: {file}...",
        "err_scan": "Could not read the folder: {e}",
        "err_legacy_os": "{ext} files require Microsoft Office on Windows.",
        "err_libre_output": "LibreOffice could not convert the file.",
        "err_no_libre": "LibreOffice was not found. This tool requires it.",
        "err_missing_lib": "Missing library: {lib}. Please reinstall Toolbox CLI.",
        "pdf_dpi_prompt": "Image quality (1: 300 DPI, recommended, 2: 400 DPI, larger files)",
        "img_comp_prompt_jpg": "Compression mode (2: High compression, 3: Custom)",
        "img_skip_jpg": "Skipped {file}: JPG cannot be compressed without losing quality.",
        "img_not_smaller": "{file} is already optimized: the result was not smaller, so it was discarded.",

        # General UI
        "menu_title": "TOOLBOX CLI - File conversion and compression",
        "menu_subtitle": "Folder",
        "sys_diag": "System Diagnostics",
        "option": "Option",
        "tool_name": "Tool",
        "files_detected": "Files",
        "exit_opt": "Exit",
        "invalid_opt": "Invalid option. Please try again.",
        "press_enter": "Press Enter to return to the menu",
        "success_title": "Success",
        "error_title": "Error",
        
        # Diagnostics
        "diag_ffmpeg": "FFmpeg",
        "diag_office": "MS Word",
        "diag_libre": "LibreOffice",
        "diag_python": "Python",
        "diag_ok": "OK",
        "diag_missing": "NOT DETECTED",
        "diag_missing_libs": "Missing packages",
        
        # Prompts and Lists
        "select_file_prompt": "Files to convert (1,3 or 2-4), A = all, 0 = back",
        "select_menu_prompt": "Select a tool (0-13)",
        "found_files": "Found {count} files matching {exts} for '{tool}'.",
        "summary_msg": "Successfully converted {success} files. Failed: {fail}.",
        
        # Tools Titles and Details
        "t_img_to_ico": "Image to ICO",
        "t_pdf_to_img": "PDF to Images",
        "t_pdf_to_md": "PDF to Markdown",
        "t_ppt_to_md": "PowerPoint to Markdown",
        "t_docx_to_md": "Word to Markdown",
        "t_xls_to_csv": "Excel to CSV",
        "t_csv_to_xls": "CSV to Excel",
        "t_md_to_html": "Markdown to HTML",
        "t_img_conv": "Image Converter",
        "t_img_comp": "Compress Image",
        "t_vid_comp": "Compress Video",
        "t_docx_to_pdf": "Word to PDF",
        "t_pdf_to_docx": "PDF to Word",
        
        # Error & status messages
        "err_no_files": "No matching files found for this tool in the current directory.",
        "err_no_pywin32": "Error: 'pywin32' library is required for Microsoft Office COM conversions.",
        "err_com_init": "Failed to initialize Microsoft Office COM server: {e}",
        "err_general": "Error processing {file}: {e}",
        "status_converting": "Converting: {input} -> {output}...",
        "status_converted": "Converted successfully: {output}",
        "status_extracting_pages": "Extracting high-quality pages from PDF '{input}' into folder '{output}'...",
        "status_extracted_pages": "Successfully extracted {count} images to: {output}",
        "status_com_start": "Starting Microsoft Office COM application in background...",
        
        # Image specific
        "img_conv_prompt": "Select target output format (png/jpg/webp/bmp)",
        "img_comp_prompt": "Compression mode (1: Lossless, PNG and WebP only, 2: High compression, 3: Custom)",
        "img_quality_prompt": "Enter custom quality level (1-100)",
        
        # Video specific
        "vid_codec_prompt": "Select video codec (1: H.265 (Recommended, slower), 2: H.264 (Faster, compatible))",
        "vid_crf_prompt": "Select compression strength (1: Low (High quality), 2: Medium (Balanced), 3: High (Low quality))",
        "vid_err_ffmpeg": "Error: FFmpeg was not found in your system's PATH. Video compression requires FFmpeg."
    },
    "es": {
        "goodbye": "¡Hasta luego!",
        "cancelled": "Operación cancelada.",
        "filename": "Archivo",
        "formats": "Formatos",
        "grp_docs": "Documentos",
        "grp_data": "Datos",
        "grp_images": "Imágenes",
        "grp_video": "Video",
        "out_same": "mismo formato",
        "out_other": "otro formato",
        "out_png_folder": "PNG (carpeta)",
        "size_smaller": "{pct}% menos",
        "size_larger": "{pct}% más",
        "status_legacy": "Abriendo formato antiguo de Office: {file}...",
        "status_reading": "Leyendo hojas: {file}...",
        "err_scan": "No se pudo leer la carpeta: {e}",
        "err_legacy_os": "Los archivos {ext} requieren Microsoft Office en Windows.",
        "err_libre_output": "LibreOffice no pudo convertir el archivo.",
        "err_no_libre": "No se encontró LibreOffice. Esta herramienta lo necesita.",
        "err_missing_lib": "Falta la librería {lib}. Vuelve a instalar Toolbox CLI.",
        "pdf_dpi_prompt": "Calidad de imagen (1: 300 DPI, recomendada, 2: 400 DPI, archivos más grandes)",
        "img_comp_prompt_jpg": "Modo de compresión (2: Alta compresión, 3: Personalizado)",
        "img_skip_jpg": "Se omite {file}: un JPG no se puede comprimir sin perder calidad.",
        "img_not_smaller": "{file} ya está optimizado: el resultado no ocupaba menos y se ha descartado.",

        # Interfaz General
        "menu_title": "TOOLBOX CLI - Conversión y compresión de archivos",
        "menu_subtitle": "Carpeta",
        "sys_diag": "Diagnóstico del Sistema",
        "option": "Opción",
        "tool_name": "Herramienta",
        "files_detected": "Archivos",
        "exit_opt": "Salir",
        "invalid_opt": "Opción no válida. Inténtalo de nuevo.",
        "press_enter": "Pulsa Enter para volver al menú",
        "success_title": "Éxito",
        "error_title": "Error",
        
        # Diagnósticos
        "diag_ffmpeg": "FFmpeg",
        "diag_office": "MS Word",
        "diag_libre": "LibreOffice",
        "diag_python": "Python",
        "diag_ok": "OK",
        "diag_missing": "NO DETECTADO",
        "diag_missing_libs": "Faltan paquetes",
        
        # Prompts y Listas
        "select_file_prompt": "Archivos a convertir (1,3 o 2-4), T = todos, 0 = volver",
        "select_menu_prompt": "Elige una herramienta (0-13)",
        "found_files": "Encontrados {count} archivos que coinciden con {exts} para '{tool}'.",
        "summary_msg": "Convertidos con éxito {success} archivos. Fallidos: {fail}.",
        
        # Títulos y Detalles de Herramientas
        "t_img_to_ico": "Imagen a ICO",
        "t_pdf_to_img": "PDF a Imágenes",
        "t_pdf_to_md": "PDF a Markdown",
        "t_ppt_to_md": "PowerPoint a Markdown",
        "t_docx_to_md": "Word a Markdown",
        "t_xls_to_csv": "Excel a CSV",
        "t_csv_to_xls": "CSV a Excel",
        "t_md_to_html": "Markdown a HTML",
        "t_img_conv": "Conversor de Imagen",
        "t_img_comp": "Comprimir Imagen",
        "t_vid_comp": "Comprimir Video",
        "t_docx_to_pdf": "Word a PDF",
        "t_pdf_to_docx": "PDF a Word",
        
        # Mensajes de error y estado
        "err_no_files": "No se encontraron archivos compatibles para esta herramienta en el directorio actual.",
        "err_no_pywin32": "Error: Se requiere la librería 'pywin32' para realizar conversiones mediante Office COM.",
        "err_com_init": "No se pudo iniciar el servidor Microsoft Office COM: {e}",
        "err_general": "Error al procesar {file}: {e}",
        "status_converting": "Convirtiendo: {input} -> {output}...",
        "status_converted": "Convertido exitosamente: {output}",
        "status_extracting_pages": "Extrayendo páginas en alta calidad del PDF '{input}' en la carpeta '{output}'...",
        "status_extracted_pages": "Se extrajeron con éxito {count} imágenes en: {output}",
        "status_com_start": "Iniciando aplicación Microsoft Office COM en segundo plano...",
        
        # Específico de Imágenes
        "img_conv_prompt": "Selecciona el formato de salida objetivo (png/jpg/webp/bmp)",
        "img_comp_prompt": "Modo de compresión (1: Sin pérdida, solo PNG y WebP, 2: Alta compresión, 3: Personalizado)",
        "img_quality_prompt": "Ingresa el nivel de calidad personalizado (1-100)",
        
        # Específico de Videos
        "vid_codec_prompt": "Selecciona el códec de video (1: H.265 (Recomendado, lento), 2: H.264 (Rápido, compatible))",
        "vid_crf_prompt": "Selecciona la fuerza de compresión (1: Baja (Alta calidad), 2: Media (Equilibrado), 3: Alta (Baja calidad))",
        "vid_err_ffmpeg": "Error: FFmpeg no fue encontrado en el PATH de tu sistema. La compresión de video requiere FFmpeg."
    }
}

def get_text(key, **kwargs):
    """Retrieve translated string with optional interpolation."""
    cfg = load_config()
    lang = cfg.get("language", "en")
    if lang not in _TRANSLATIONS:
        lang = "en"
    text = _TRANSLATIONS[lang].get(key, key)
    if kwargs:
        try:
            return text.format(**kwargs)
        except Exception:
            pass
    return text
