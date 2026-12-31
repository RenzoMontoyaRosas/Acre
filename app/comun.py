# Lo compartido por todo el backend: constantes, respuesta con archivo y vista previa de
# Word como HTML (solo Python: sin LibreOffice ni Word). Los datos viven en base/
# (Excel + txt): ver app/base.py y app/modelo.py.
from pathlib import Path
from urllib.parse import quote

from fastapi import HTTPException
from fastapi.responses import Response

# ---------------------------------------------------------------- constantes
RAIZ = Path(__file__).resolve().parent.parent          # carpeta del proyecto
DIR_FRONTEND = RAIZ / "frontend"
TAMANO_MAXIMO_ARCHIVO = 20 * 1024 * 1024               # 20 MB (PDF/.docx subidos)
MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
PDF = "application/pdf"
HTML = "text/html; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# ---------------------------------------------------------------- formatos oficiales
# Los archivos de la carpeta de formatos de la Escuela, en base/archivos/ con su nombre
# ORIGINAL. El sistema solo los LEE (nunca los modifica ni renombra): para llenar uno, trabaja
# sobre una copia en memoria y entrega el resultado como descarga aparte.
#   código -> (nombre exacto del archivo, descripción corta, pestaña donde se muestra)
FORMATOS = {
    "INSTRUCTIVO":             ("0. Instructivo Docentes 2026 ABET.docx", "Instructivo Docentes 2026 ABET", "guias"),
    "NOMENCLATURA":            ("MANUAL DE NOMENCLATURA FINAL.docx", "Manual de nomenclatura de archivos", "guias"),
    "SILABO_ABET_FORMATO":     ("1. Formato Sílabo ABET.docx", "Formato Sílabo ABET", "silabo"),
    # Ejemplo: el sílabo ABET aprobado de Programación I 2025 (el Word editable sigue este formato).
    "SILABO_ABET_EJEMPLO":     ("1.1 Ejemplo Sílabo ABET Programacion I 2025.pdf", "Ejemplo Sílabo ABET (aprobado)", "silabo"),
    "CV_FORMATO":              ("2. CV Formato ABET.docx", "Formato CV ABET", "curriculum"),
    # Ejemplo: un CV ABET aprobado (2025); el Word editable sigue este formato.
    "CV_EJEMPLO":              ("2.1 Ejemplo CV ABET.pdf", "Ejemplo CV ABET (aprobado)", "curriculum"),
    "RESULTADOS_PLANTILLA":    ("3. Plantilla Medicion de Resultados del Estudiante ABET.xlsx",
                                "Plantilla Excel de medición de Resultados del Estudiante", "resultados"),
    "RESULTADOS_INDICACIONES": ("3.1 Indicaciones Resultados del Estudiante EPIS.docx",
                                "Indicaciones para la medición de Resultados del Estudiante", "resultados"),
    "RESULTADOS_EJEMPLO":      ("3.2 Ejemplo Medicion de Resultados del Estudiante Organización y Métodos 2024.xlsx",
                                "Ejemplo Excel de medición (Organización y Métodos 2024)", "resultados"),
    "MEJORAS_FORMATO":         ("4. Formato de Mejoras realizadas en los cursos durante el semestre.docx",
                                "Formato de Informe de Mejoras", "mejoras"),
    "MEJORAS_EJEMPLO":         ("4.1 Ejemplo de Informe de Mejoras realizadas en los cursos durante el semestre.pdf",
                                "Ejemplo de Informe de Mejoras", "mejoras"),
    "PRUEBA_ENTRADA_FORMATO":  ("5. Formato de Informe de Prueba de Entrada 2024.docx",
                                "Formato de Informe de Prueba de Entrada", "prueba-entrada"),
    "PRUEBA_ENTRADA_EJEMPLO":  ("5.1 Ejemplo de Informe de Prueba de Entrada.pdf",
                                "Ejemplo de Informe de Prueba de Entrada", "prueba-entrada"),
    "FIN_CURSO_FORMATO":       ("6. Formato del Informe de Fin de Curso.docx", "Formato del Informe de Fin de Curso", "fin-curso"),
    "FIN_CURSO_EJEMPLO":       ("6.1 Ejemplo del Informe de fin de curso.pdf", "Ejemplo del Informe de Fin de Curso", "fin-curso"),
}
PLANTILLA_FORMATO_ABET = "SILABO_ABET_FORMATO"         # Word oficial en blanco -> se llena por sección
PLANTILLA_EJEMPLO_ABET = "SILABO_ABET_EJEMPLO"
PLANTILLA_FORMATO_MEJORAS = "MEJORAS_FORMATO"         # Word oficial del doc 04 (Mejoras) en blanco
PLANTILLA_RESULTADOS = "RESULTADOS_PLANTILLA"         # Excel oficial de Medición (doc 03): se llena por sección
PLANTILLA_INDICACIONES = "RESULTADOS_INDICACIONES"    # Word 3.1: sus tablas se llenan con lo del Excel
PLANTILLA_EJEMPLO_MEJORAS = "MEJORAS_EJEMPLO"


def mime_de(nombre: str) -> str:
    n = nombre.lower()
    return PDF if n.endswith(".pdf") else XLSX if n.endswith(".xlsx") else MIME_DOCX


# Respuesta con un archivo: inline (visor) o attachment (descarga).
def respuesta_archivo(contenido: bytes, mime: str, nombre: str | None = None, descargar=False) -> Response:
    disposicion = "attachment" if descargar else "inline"
    if nombre:  # nombres con tildes (p.ej. "1. Formato Sílabo ABET.docx"): RFC 5987
        ascii_ = nombre.encode("ascii", "replace").decode().replace("?", "_").replace('"', "")
        disposicion += f"; filename=\"{ascii_}\"; filename*=UTF-8''{quote(nombre)}"
    return Response(content=contenido, media_type=mime, headers={"Content-Disposition": disposicion})


# Para el visor: el PDF tal cual (el navegador lo muestra), el .docx como página HTML
# (documentos/vista_html.py) y el .xlsx como tablas por hoja (documentos/vista_xlsx.py). Devuelve (contenido, tipo).
def como_vista(contenido: bytes, mime: str, paginas: bool = False) -> tuple[bytes, str]:
    if mime == PDF:
        return contenido, PDF
    if mime == XLSX:
        from documentos.vista_xlsx import xlsx_a_html
        try:
            return xlsx_a_html(contenido), HTML
        except Exception as e:
            raise HTTPException(400, f"No se pudo generar la vista previa del Excel: {e}")
    from documentos.vista_html import docx_a_html
    try:
        return docx_a_html(contenido, paginas), HTML
    except Exception as e:
        raise HTTPException(400, f"No se pudo generar la vista previa del Word: {e}")
