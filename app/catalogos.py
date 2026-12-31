# Datos fijos del sistema. Antes eran tablas (Configuracion, ResultadoEstudiante,
# Carpeta) y una vista (vNombreArchivo); como no cambian por docente ni por ciclo,
# viven aquí. Cambiar una decisión institucional = editar este archivo.
import re

# ---------------------------------------------------------------------
# Encabezado institucional (los 4 documentos)
# ---------------------------------------------------------------------
UNIVERSIDAD = "UNIVERSIDAD CATÓLICA DE SANTA MARÍA"
FACULTAD = "FACULTAD DE CIENCIAS E INGENIERÍAS FÍSICAS Y FORMALES"
ESCUELA = "ESCUELA PROFESIONAL DE INGENIERÍA DE SISTEMAS"

# ---------------------------------------------------------------------
# Decisiones ajustables / pendientes con la Escuela
# ---------------------------------------------------------------------
# '_' => 2026_IMPAR ; '' => 2026IMPAR. El Manual de Nomenclatura se contradice
# (carpeta 01 usa guion bajo; 05 y 11 no). PENDIENTE.
PERIODO_SEPARADOR = "_"

# Nota mínima aprobatoria (escala 0-20) al calcular aprobados/desaprobados desde
# el Excel. CONFIRMAR: en el formato de prueba de entrada "Regular" empieza en 11;
# el instructivo pide mostrar la nota "baja aprobatoria (12)" como muestra.
NOTA_APROBATORIA = 11

# Cumplimiento del sílabo por debajo de este % es incumplimiento (Instructivo 2026).
CUMPLIMIENTO_MINIMO_PCT = 70

# Notación del aporte a SO en la tabla de los documentos: 'A/R' o 'D/I' (pendiente).
NOTACION_APORTE = "A/R"

# Taxonomía de Student Outcomes vigente: 'ABET_7' (9 sub-códigos) o 'EPIS_10'. PENDIENTE.
TAXONOMIA_VIGENTE = "ABET_7"

# ---------------------------------------------------------------------
# Student Outcomes (catálogo de referencia; NO es el doc 03).
# Se imprime como tabla de marcado en los documentos 01, 04 y 06.
# etiqueta = como se imprime; nombre_corto = tablas de mejoras / informe final.
# ---------------------------------------------------------------------
RESULTADOS_ESTUDIANTE = {
    "ABET_7": [
        {"cod": "1", "etiqueta": "1", "nombre": "Solución de Problemas de Ingeniería",
         "nombre_corto": "Solución de problemas",
         "desc": "Identifica, formula y resuelve problemas complejos de ingeniería aplicando principios de ingeniería, ciencias y matemáticas, usando técnicas, métodos, herramientas y normas apropiadas."},
        {"cod": "2", "etiqueta": "2", "nombre": "Diseño en Ingeniería",
         "nombre_corto": "Diseño de ingeniería",
         "desc": "Diseña un sistema, producto o proceso en el campo de la ingeniería que satisface necesidades y requerimientos, considerando salud pública, seguridad y bienestar, así como factores globales, culturales, sociales, ambientales y económicos."},
        {"cod": "3", "etiqueta": "3", "nombre": "Comunicación Efectiva",
         "nombre_corto": "Comunicación efectiva",
         "desc": "Se comunica de manera clara y efectiva en forma oral, escrita y gráfica según los diferentes tipos de interlocutores o audiencias."},
        {"cod": "4a", "etiqueta": "4.a", "nombre": "Ética y Responsabilidad Profesional",
         "nombre_corto": "Ética y responsabilidad profesional",
         "desc": "Desarrolla un comportamiento ético y asume responsabilidad por los proyectos y trabajos realizados, tomando decisiones de manera informada y justa."},
        {"cod": "4b", "etiqueta": "4.b", "nombre": "Impacto de la Ingeniería",
         "nombre_corto": "Impacto de la ingeniería",
         "desc": "Comprende y evalúa el impacto que las soluciones de ingeniería tienen sobre las personas y la sociedad en contextos local, global, económico y ambiental."},
        {"cod": "5a", "etiqueta": "5.a", "nombre": "Trabajo en Equipo",
         "nombre_corto": "Trabajo en equipo",
         "desc": "Se integra y participa efectivamente en equipos de trabajo, aportando con liderazgo para crear un ambiente colaborativo e inclusivo."},
        {"cod": "5b", "etiqueta": "5.b", "nombre": "Gestión de Proyectos",
         "nombre_corto": "Gestión de proyectos",
         "desc": "Dentro del contexto del trabajo en equipo, planifica y gestiona proyectos de ingeniería definiendo objetivos, utilizando efectivamente los recursos y logrando metas."},
        {"cod": "6", "etiqueta": "6", "nombre": "Experimentación y Pruebas",
         "nombre_corto": "Experimentación y pruebas",
         "desc": "Desarrolla y conduce experimentos o pruebas de manera apropiada, analiza datos, interpreta resultados, y aplica criterios de ingeniería para formular conclusiones."},
        {"cod": "7", "etiqueta": "7", "nombre": "Aprendizaje Autónomo",
         "nombre_corto": "Aprendizaje autónomo",
         "desc": "Adquiere y aplica nuevo conocimiento para permanecer vigente y actualizado, usando estrategias de aprendizaje apropiadas."},
    ],
    # "EPIS_10": [...]   # se agrega cuando la Escuela confirme la taxonomía de 10 nombres
}


# Conjunto de códigos válidos ('1','4a',...) de la taxonomía vigente.
def codigos_resultados(taxonomia=None):
    return {r["cod"] for r in RESULTADOS_ESTUDIANTE[taxonomia or TAXONOMIA_VIGENTE]}


# Valida Mejora.cAporte ('1,4a,7') contra el catálogo. Devuelve la lista de códigos.
def validar_aporte(cAporte):
    if not cAporte:
        return []
    codigos = cAporte.split(",")
    invalidos = [c for c in codigos if c not in codigos_resultados()]
    if invalidos:
        raise ValueError(f"Códigos de Student Outcome inexistentes: {invalidos}")
    if len(set(codigos)) != len(codigos):
        raise ValueError("Códigos repetidos en el aporte")
    return codigos


# ---------------------------------------------------------------------
# Las 13 carpetas del portafolio (Instructivo Docente 2026).
# v1 solo genera documentos de las carpetas 01, 04, 05 y 06.
# solo_teoria / solo_seleccionados: reglas para cuando se sumen más carpetas.
# ---------------------------------------------------------------------
CARPETAS = {
    1: ("Course Syllabus", "Sílabo ABET (máx. 3 caras) + sílabo UCSM", False, False),
    2: ("Faculty Vitae", "CV del docente en formato ABET (máx. 2 caras). Fuera de alcance v1", False, False),
    3: ("Contributions to Student Outcomes", "Matriz Excel de medición. Solo cursos seleccionados y capstone. Fuera de alcance v1", False, True),
    4: ("Continuous Improvements", "Informe de mejoras del semestre + evidencia por mejora", False, False),
    5: ("Entrance Examination", "Prueba de entrada en blanco y resuelta + informe + medidas correctivas", True, False),
    6: ("Semester-End Faculty Report", "Informe de fin de curso + Excel de notas", False, False),
    7: ("First-Phase Grades", "Examen F1 blanco/resuelto + notas alta, promedio y baja aprobatoria", True, False),
    8: ("Second-Phase Grades", "Igual que carpeta 07, para la Fase 2", True, False),
    9: ("Third-Phase Grades", "Igual que carpetas 07 y 08, para la Fase 3", True, False),
    10: ("Course Material", "Diapositivas, lecturas y ejemplos numerados por semana", False, False),
    11: ("Laboratory", "Guías de laboratorio + práctica con la nota más alta por guía", False, False),
    12: ("Presentations", "Presentaciones de exposiciones de alumnos", False, False),
    13: ("Ethics", "Ensayos o casos aplicando códigos de ética ACM, IEEE o CIP", False, False),
}

# ---------------------------------------------------------------------
# Manual de Nomenclatura: TIPO[_DETALLE]_CURSO_ABET_PERIODO.ext
# ---------------------------------------------------------------------
_SOLO_MAYUS_ASCII = re.compile(r"^[A-Z0-9_]*$")
_PERIODO = re.compile(r"^\d{4}-(I|II)$")


# '2026-I' -> '2026_IMPAR' (o '2026IMPAR' si el separador es '').
def etiqueta_periodo(cPeriodo, separador=None):
    if not _PERIODO.match(cPeriodo):
        raise ValueError(f"Periodo inválido: {cPeriodo!r} (formato AAAA-I / AAAA-II)")
    sep = PERIODO_SEPARADOR if separador is None else separador
    return cPeriodo[:4] + sep + ("IMPAR" if cPeriodo.endswith("-I") else "PAR")


# Nombre final del archivo según el manual, p. ej.
# nombre_archivo('EVIDENCIA', 'MEJ01', 'LENGUAJE_DE_PROGRAMACION_I', '2025-II')
#   -> 'EVIDENCIA_MEJ01_LENGUAJE_DE_PROGRAMACION_I_ABET_2025_PAR.pdf'
# Rechaza tildes, ñ, minúsculas y espacios (el manual los prohíbe).
def nombre_archivo(tipo, detalle, cNomCorto, cPeriodo, extension="pdf", separador=None):
    for nombre, valor in (("tipo", tipo), ("detalle", detalle or ""), ("nombre corto", cNomCorto)):
        if not _SOLO_MAYUS_ASCII.match(valor):
            raise ValueError(f"{nombre} debe ser MAYÚSCULAS ASCII, dígitos y _ : {valor!r}")
    if not tipo or not cNomCorto:
        raise ValueError("tipo y nombre corto son obligatorios")
    partes = [tipo] + ([detalle] if detalle else []) + [cNomCorto, "ABET", etiqueta_periodo(cPeriodo, separador)]
    return "_".join(partes) + "." + extension.lower()
