# ABET · EPIS UCSM — punto de entrada: crea la app FastAPI, registra las rutas y
# sirve el frontend (un solo proceso y puerto, sin CORS). Mapa: README.md
#
# Arrancar:  doble clic en iniciar.bat (1 clic, Python portable)
#            o: python main.py   (o: uvicorn main:app --reload)  ->  http://localhost:8000
import threading
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI
from fastapi.staticfiles import StaticFiles

from app import base, rutas_bot, rutas_gestion, rutas_resultados, rutas_silabo
from app.comun import DIR_FRONTEND

base.leer()         # crea base/Acreditacion.xlsx (vacío) si todavía no existe
base.quitar_hojas_obsoletas()  # la hoja PLANTILLAS ya no se usa
base.ordenar_txt()  # txt sueltos de una versión anterior -> base/txt/<carpeta>/


# La plantilla de Resultados tarda unos segundos en leerse: se lee de fondo al arrancar, así el
# primer curso que se abre no espera. Solo en el proceso del servidor (no en el que vigila cambios).
@asynccontextmanager
async def al_arrancar(app):
    threading.Thread(target=rutas_resultados.precargar, daemon=True).start()
    yield


app = FastAPI(title="ABET - EPIS UCSM", lifespan=al_arrancar)
app.include_router(rutas_gestion.router)
app.include_router(rutas_silabo.router)
app.include_router(rutas_resultados.router)
app.include_router(rutas_bot.router)  # bot de UiPath (bot_uipath/AcreBot)
# Frontend al final para que /api/... tenga prioridad.
app.mount("/", StaticFiles(directory=str(DIR_FRONTEND), html=True), name="frontend")

if __name__ == "__main__":
    import webbrowser

    import uvicorn

    carpeta = Path(__file__).resolve().parent
    print("ABET en http://localhost:8000  —  Ctrl + C para cerrar")
    # Abre el navegador cuando el servidor ya está escuchando (solo el proceso principal).
    threading.Timer(2.5, lambda: webbrowser.open("http://localhost:8000")).start()
    try:
        # Recarga solo con cambios en el código (no vigila la carpeta python/ del Python portable).
        uvicorn.run("main:app", host="127.0.0.1", port=8000, reload=True, app_dir=str(carpeta),
                    reload_dirs=[str(carpeta / d) for d in ("app", "documentos")])
    except KeyboardInterrupt:
        pass
    print("Servidor cerrado.")
