# Acre

Aplicación web que ayuda a los docentes a preparar los documentos del portafolio de acreditación ABET de cada curso. Proyecto universitario hecho en grupo para la Escuela Profesional de Ingeniería de Sistemas de la UCSM (Arequipa). No es un sistema oficial de la universidad.

![Pantalla de inicio](docs/inicio.png)

## Qué hace

- **Sílabo ABET:** lee el PDF del sílabo institucional, extrae sus datos y llena el formato de Word.
- **Informe de mejoras:** redacta con IA las causas, los resultados y el aporte de cada mejora, y llena el Word.
- **Currículum del docente:** lee un CV en PDF o Word, en español o inglés, y lo pasa al formato ABET.
- **Resultados del estudiante:** muestra la plantilla de Excel en la web, calcula sus fórmulas en Python y propone acciones de mejora con IA.
- **Bot:** una API de texto plano que un robot de UiPath usa para consultar y cambiar datos.

## Cómo ejecutarlo

En Windows, doble clic en `iniciar.bat`. La primera vez descarga un Python portable dentro de la carpeta.

Con Python 3.12 o superior:

```
pip install -r requirements.txt
python main.py
```

Abre http://localhost:8000.

Para usar la IA, define `APINEX_API_KEY`. Sirve cualquier API compatible con OpenAI si cambias `APINEX_BASE_URL` y `APINEX_MODELO`.

## Qué no incluye este repositorio

Los formatos oficiales de la Escuela, el escudo y los datos de docentes, cursos y estudiantes no se publican. Sin esos formatos la aplicación abre, pero no puede generar los documentos que parten de ellos. Van en `base/archivos/`, con los nombres que lista `app/comun.py`.

## Estructura

| Carpeta | Contenido |
|---|---|
| `app/` | Rutas de la API, base de datos en Excel y texto, y conexión con la IA |
| `documentos/` | Lectura de PDF y Word, llenado de formatos y motor de fórmulas de Excel |
| `frontend/` | Interfaz en HTML, CSS y JavaScript |

## Tecnologías

Python, FastAPI, python-docx, pdfplumber, openpyxl, JavaScript y UiPath.
