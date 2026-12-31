# IA compatible con OpenAI (APInex): llamada simple y generación de filas de Mejoras.
# Variables de entorno: APINEX_API_KEY, APINEX_BASE_URL, APINEX_MODELO.
import json
import os
import re
import urllib.error
import urllib.request

from app import catalogos

# La clave se lee solo de la variable de entorno: nunca va escrita en el código.
API_KEY = os.getenv("APINEX_API_KEY", "")
BASE_URL = os.getenv("APINEX_BASE_URL") or "https://api.apinex.bond/v1"
MODELO = os.getenv("APINEX_MODELO") or "free/gpt-6-luna"


def llamar_ia(pregunta: str) -> str:
    #Envía la pregunta a la IA y devuelve su respuesta en texto (RuntimeError si falla)
    if not API_KEY:
        raise RuntimeError("Falta la clave de la IA: define la variable de entorno APINEX_API_KEY.")
    peticion = urllib.request.Request(
        BASE_URL + "/chat/completions",
        data=json.dumps({"model": MODELO, "messages": [{"role": "user", "content": pregunta}]}).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {API_KEY}",
                 "User-Agent": "Mozilla/5.0"})  # algunos proveedores rechazan el de Python por defecto
    try:
        with urllib.request.urlopen(peticion, timeout=120) as respuesta:
            return json.loads(respuesta.read())["choices"][0]["message"]["content"]
    except urllib.error.HTTPError as e:
        detalle = e.read().decode('utf-8', 'ignore')[:300]
        if e.code == 402 and "check-in" in detalle.lower():  # APInex: los modelos free piden check-in diario
            raise RuntimeError("APInex pide el check-in diario para usar los modelos gratis: entra a "
                               "https://apinex.bond/airdrop?tab=quests, haz el check-in y vuelve a intentar.")
        if e.code == 402 and ("billing" in detalle.lower() or "top up" in detalle.lower()):
            raise RuntimeError("APInex pide recargar saldo (una recarga de $5) para seguir usando sus modelos: "
                               "https://apinex.bond/billing. También se puede usar otra API compatible con OpenAI "
                               "con las variables APINEX_API_KEY, APINEX_BASE_URL y APINEX_MODELO.")
        raise RuntimeError(f"La IA respondió {e.code}: {detalle}")
    except (urllib.error.URLError, TimeoutError) as e:
        raise RuntimeError(f"No se pudo conectar con la IA: {e}")
    except (KeyError, IndexError, json.JSONDecodeError):
        raise RuntimeError("La IA devolvió una respuesta con formato inesperado")


# Extrae el primer objeto JSON de la respuesta (aunque venga entre ```json ... ```).
def _json_de(texto: str) -> dict:
    m = re.search(r"\{.*\}", texto, re.S)
    if not m:
        raise RuntimeError("La IA no devolvió JSON: " + texto[:200])
    try:
        return json.loads(m.group(0))
    except json.JSONDecodeError:
        raise RuntimeError("La IA devolvió JSON inválido: " + texto[:200])


# Normaliza el aporte de la IA ('1, 4a' / ['1','4a']) y descarta códigos inexistentes.
def _aporte_valido(valor) -> str | None:
    if isinstance(valor, list):
        valor = ",".join(str(v) for v in valor)
    codigos = [c.strip().lower() for c in str(valor or "").split(",") if c.strip()]
    validos = catalogos.codigos_resultados()
    unicos = list(dict.fromkeys(c for c in codigos if c in validos))
    return ",".join(unicos) or None


# Competencia/unidad (texto o dict) -> una línea.
def _texto(x) -> str:
    if isinstance(x, dict):
        return " ".join(str(v) for k, v in x.items() if isinstance(v, (str, int)) and k != "temas")
    return str(x)


# Sumilla + competencias + unidades del sílabo UCSM extraído, como texto para el prompt.
def _contexto_silabo(silabo: dict) -> str:
    partes = [f"Sumilla: {silabo['cSumilla']}"]
    if silabo.get("cCompetencias"):
        partes.append("Competencias específicas:\n" + "\n".join(f"- {_texto(c)}" for c in silabo["cCompetencias"]))
    if silabo.get("cUnidades"):
        partes.append("Unidades:\n" + "\n".join(f"- {_texto(u)}" for u in silabo["cUnidades"]))
    return "\n".join(partes)


# Una fila de Mejoras. Si viene cDescripcion (la mejora), se respeta tal cual y la IA
# rehace causas, resultados y aporte coherentes con ella; si no, propone la fila completa.
# instrucciones = prompt libre del docente (p.ej. 'máximo 30 palabras');
# existentes = mejoras ya registradas en la sección (para 'otro tema que la MEJ01').
def generar_fila_mejora(ctx: dict, cTipo: str, cDescripcion: str | None, silabo: dict | None = None,
                        instrucciones: str | None = None, existentes: list | None = None) -> dict:
    ejecutada = cTipo == "EJECUTADA"
    codigos = ", ".join(sorted(catalogos.codigos_resultados()))
    curso = f"{ctx.get('cNomCur') or ''} ({ctx.get('cCodCur') or ''}), periodo {ctx.get('cPeriodo') or ''}"
    sumilla = _contexto_silabo(silabo) if silabo else f"Sumilla: {ctx.get('cSumilla') or '(sin sumilla)'}"
    if cDescripcion:
        tarea = (f"La mejora es (NO la cambies): \"{cDescripcion}\".\n"
                 "Redacta las causas que la sustentaron"
                 + (", los resultados obtenidos" if ejecutada else "")
                 + " y el aporte a Student Outcomes, todo coherente con ESA mejora.")
    else:
        tarea = ("Propón UNA mejora " + ("realizada en el curso durante el semestre" if ejecutada
                                          else "a realizar en el próximo semestre")
                 + ", con sus causas" + (", resultados obtenidos" if ejecutada else "") + " y aporte.\n"
                 "Hazlo en cadena: primero la mejora (acción concreta); luego la causa que justifica "
                 "ESA mejora" + ("; luego el resultado que produjo ESA mejora" if ejecutada else "")
                 + "; y el aporte según lo que se trabaja en la mejora.")
    pregunta = (
        "Eres docente universitario de Ingeniería de Sistemas (acreditación ABET).\n"
        f"Curso: {curso}\nDatos del sílabo del curso (base de todo lo que escribas):\n{sumilla}\n\n{tarea}\n"
        "La mejora, causas y resultados deben ser concretos y coherentes con los temas de ESTE sílabo.\n\n"
        "Responde SOLO un objeto JSON, sin texto adicional, con estas claves:\n"
        '{"mejora": "...", "causas": "...", "resultados": "...", "aporte": "1,4a"}\n'
        f"- 'aporte': códigos de Student Outcomes ABET separados por coma, solo de: {codigos}.\n"
        + ("" if ejecutada else "- 'resultados': cadena vacía (es una mejora PROPUESTA).\n")
        + "- Redacción formal en español, 1 a 3 oraciones por campo.")
    if existentes:
        pregunta += ("\n\nMejoras ya registradas en esta sección:\n" + "\n".join(
            f"- MEJ{m['nNumero']:02d} ({m['cTipo']}): {m['cDescripcion']}" for m in existentes))
    if instrucciones:
        pregunta += ("\n\nInstrucciones del docente (tienen prioridad sobre las reglas de redacción; "
                     f"igual responde solo el JSON):\n{instrucciones}")
    datos = _json_de(llamar_ia(pregunta))
    return {
        "cDescripcion": cDescripcion or str(datos.get("mejora") or "").strip(),
        "cCausa": str(datos.get("causas") or "").strip() or None,
        "cResultado": (str(datos.get("resultados") or "").strip() or None) if ejecutada else None,
        "cAporte": _aporte_valido(datos.get("aporte")),
    }


# ======================================================================= propuestas (lógica de scripts/mejoras_ia.py)
# Prompt predeterminado del formulario de Mejoras. El usuario lo puede cambiar en pantalla;
# {{lcSumilla}} y {{lcMejorasAnteriores}} se reemplazan aquí antes de enviarlo a la IA.
PROMPT_MEJORAS = """ROL:
Actúa como un especialista en acreditación universitaria de programas
de Ingeniería, mejora continua del proceso de enseñanza-aprendizaje
y evaluación de resultados de aprendizaje, con conocimiento de los
criterios de acreditación ABET.

OBJETIVO:
Analizar la sumilla de un curso universitario y formular DOS propuestas
de mejora que contribuyan a fortalecer el proceso de enseñanza-aprendizaje
y el logro de los resultados de aprendizaje de los estudiantes.

ENTRADA:
Recibirás la sumilla de un curso universitario, que describe su propósito,
contenidos y competencias o aprendizajes previstos.

INSTRUCCIONES:

1. Analiza la sumilla para identificar:
   - Los conocimientos y habilidades que desarrolla el curso.
   - Las oportunidades de mejora en las actividades de aprendizaje.
   - Las posibles limitaciones de las estrategias didácticas actuales.
   - Las oportunidades para fortalecer los resultados de aprendizaje
     propios de la formación en Ingeniería.

2. Formula exactamente DOS propuestas de mejora diferentes entre sí.

3. Cada propuesta debe contener los siguientes elementos:

   A. MEJORA PROPUESTA:
   Describe una acción concreta, específica y viable que pueda
   implementarse en el curso. Debe indicar qué se cambiará o incorporará
   en las actividades de enseñanza-aprendizaje.

   Evita propuestas genéricas como "mejorar la enseñanza",
   "utilizar nuevas tecnologías" o "fomentar el trabajo en equipo".
   En su lugar, describe actividades, metodologías, ejercicios,
   proyectos o evaluaciones concretas relacionadas con la sumilla.

   B. CAUSA:
   Explica la situación o necesidad académica que justifica la mejora.
   Identifica una oportunidad de fortalecimiento del aprendizaje
   que sea razonable inferir a partir de la sumilla.

   No afirmes que existen deficiencias comprobadas si no se han
   proporcionado evidencias que las demuestren. Cuando corresponda,
   formula la causa como una oportunidad de mejora.

   C. RESULTADO ESPERADO:
   Describe el cambio observable que se espera conseguir en los
   estudiantes como consecuencia de implementar la mejora.

   Debe estar relacionado con conocimientos, habilidades o
   desempeños que puedan verificarse mediante evidencias.

   D. APORTES A LOS RESULTADOS DE APRENDIZAJE:
   Selecciona entre DOS y TRES de los siguientes resultados,
   indicando sus códigos y denominaciones exactas.

   1. Solución de problemas.

   2. Diseño de ingeniería.

   3. Comunicación efectiva.

   4.a. Ética y responsabilidad profesional.

   4.b. Impacto de la ingeniería.

   5.a. Trabajo en equipo.

   5.b. Gestión de proyectos.

   6. Experimentación y pruebas.

   7. Aprendizaje autónomo.

   Para cada resultado seleccionado, explica brevemente cómo la
   mejora propuesta contribuye a desarrollarlo.

   Selecciona únicamente los resultados que tengan una relación
   directa y justificable con la actividad propuesta. No incluyas
   resultados solamente para completar la lista.

4. Las propuestas deben cumplir las siguientes condiciones:

   - Estar directamente relacionadas con la sumilla del curso.
   - Ser diferentes entre sí y complementarse cuando sea pertinente.
   - Ser realistas y viables dentro de un curso universitario.
   - Priorizar actividades que permitan evidenciar el aprendizaje.
   - Describir resultados verificables, evitando afirmaciones vagas.
   - Mantener coherencia entre la mejora, su causa, el resultado
     esperado y los aportes seleccionados.
   - Evitar repetir contenidos de la sumilla sin proponer una mejora.
   - No inventar información sobre resultados históricos del curso,
     evaluaciones anteriores o deficiencias no documentadas.

5. Redacción:
   Utiliza lenguaje académico, técnico, claro y conciso, apropiado
   para un informe de acreditación universitaria de Ingeniería.

   Cada mejora debe describirse con suficiente precisión para que
   el docente pueda comprender qué implementar y qué evidencia
   podría utilizar para verificar sus resultados.

FORMATO DE SALIDA:

Presenta exactamente DOS propuestas, con la siguiente estructura:

PROPUESTA DE MEJORA 1

Mejora propuesta:
[Descripción concreta de la acción.]

Causa:
[Justificación académica de la mejora.]

Resultado esperado:
[Desempeño observable y verificable en los estudiantes.]

Aportes a los resultados de aprendizaje:
- [Código y denominación]: [Justificación breve.]
- [Código y denominación]: [Justificación breve.]
- [Opcional: tercer resultado y su justificación.]

PROPUESTA DE MEJORA 2

Mejora propuesta:
[Descripción concreta de la acción.]

Causa:
[Justificación académica de la mejora.]

Resultado esperado:
[Desempeño observable y verificable en los estudiantes.]

Aportes a los resultados de aprendizaje:
- [Código y denominación]: [Justificación breve.]
- [Código y denominación]: [Justificación breve.]
- [Opcional: tercer resultado y su justificación.]

CONTROL DE CALIDAD:
Antes de presentar la respuesta, verifica que:
- Existan exactamente dos propuestas.
- Ambas sean específicas y diferentes.
- Cada una incluya mejora, causa y resultado esperado.
- Cada propuesta seleccione dos o tres resultados de aprendizaje.
- Cada aporte esté justificado por la actividad propuesta.
- Las propuestas sean pertinentes para la sumilla proporcionada.
- No se hayan inventado datos ni deficiencias históricas del curso.

ENTRADA DEL USUARIO:
    Las mejoras deben de ser orientadas al curso
    Que sean mas simples las mejoras, causas y resultados, un maximo de 25 palabras.
    Las mejoras no deben ser complicadas ni de tecnología compleja.
    Tratar de que las mejoras propuestas estén relacionadas con las anteriores.
    Que sean practicos no de investigacion.



Sumilla del curso:
{{lcSumilla}}

PROPUESTAS DE MEJORA ANTERIORES (tómalas en cuenta: no las repitas y continúa a partir de ellas):
{{lcMejorasAnteriores}}"""


# Las mejoras ya registradas del curso como texto para el prompt.
def texto_mejoras_anteriores(p_Datos: list) -> str:
    if not p_Datos:
        return "(no hay propuestas anteriores)"
    return "\n\n".join(f"PROPUESTA {i} ({d.get('cPeriodo', '')} · MEJ{d['nNumero']:02d} {d['cTipo']})\n"
                       f"Mejora: {d['cDescripcion']}\nCausa: {d.get('cCausa') or '-'}\n"
                       f"Resultado: {d.get('cResultado') or '-'}\nAportes: {d.get('cAporte') or '-'}"
                       for i, d in enumerate(p_Datos, 1))


# '- 6. Experimentación...' / '- 4.a Ética...' (una por línea) -> '6,4a' (solo códigos del catálogo).
def _codigos_aporte(p_Texto: str) -> str | None:
    codigos = [(m.group(1) + (m.group(2) or "")).lower()
               for m in re.finditer(r"^\s*[-•*]?\s*(\d)\s*\.?\s*([abAB])?\b", p_Texto or "", re.M)]
    return _aporte_valido(codigos)


# Respuesta de la IA (texto con "PROPUESTA DE MEJORA 1/2") -> filas para el formulario.
def separar_propuestas(p_Texto: str) -> list[dict]:
    laDatos = []
    for lcBloque in re.split(r"PROPUESTA DE MEJORA\s*\d+", p_Texto, flags=re.I)[1:]:
        def campo(p_Inicio, p_Fin):
            m = re.search(p_Inicio + r"\s*:?\s*(.*?)\s*(?=" + p_Fin + r"|$)", lcBloque, re.S | re.I)
            return m.group(1).strip().strip("*").strip() if m else ""
        aporte = campo(r"Aportes a los resultados de aprendizaje", r"$^")
        laDatos.append({"cDescripcion": campo(r"Mejora propuesta", r"Causa\s*:"),
                        "cCausa": campo(r"Causa", r"Resultado esperado\s*:") or None,
                        "cResultado": campo(r"Resultado esperado", r"Aportes a los resultados") or None,
                        "cAporte": _codigos_aporte(aporte), "cAporteTexto": aporte})
    return [d for d in laDatos if d["cDescripcion"]]


# Arma el prompt (sumilla + mejoras anteriores), llama a la IA y separa las propuestas.
def generar_propuestas(p_Prompt: str, p_Sumilla: str, p_Anteriores: list) -> dict:
    lcPrompt = p_Prompt.replace("{{lcSumilla}}", p_Sumilla)
    if "{{lcSumilla}}" not in p_Prompt:  # si el usuario borró la marca, la sumilla va al final igual
        lcPrompt += "\n\nSumilla del curso:\n" + p_Sumilla
    lcPrompt = lcPrompt.replace("{{lcMejorasAnteriores}}", texto_mejoras_anteriores(p_Anteriores))
    texto = llamar_ia(lcPrompt)
    propuestas = separar_propuestas(texto)
    if not propuestas:
        raise RuntimeError("La IA no respondió con el formato 'PROPUESTA DE MEJORA 1 / Mejora propuesta: / "
                           "Causa: / Resultado esperado: / Aportes...'. Respuesta: " + texto[:300])
    return {"propuestas": propuestas, "texto": texto}


# ======================================================================= acciones de mejora (Formato 3)
# Las "Acciones de Mejora" del Excel de Medición (hoja Acciones de Mejora, E5:E16): la IA analiza los
# resultados de cada capacidad (porcentaje por nivel, nivel de logro, instrumentos) y propone acciones.
# grupos: [{"k", "resultado", "codigo", "desc", "nivel", "n", "pct", "instrumentos",
#           "actuales": [3 textos], "pedir": [índices 0-2 a generar]}]
# Devuelve [{"k", "analisis", "acciones": {índice: texto}}].
def _pct(v) -> str:
    return f"{round(v * 100)}%" if isinstance(v, (int, float)) and not isinstance(v, bool) else "—"


def generar_acciones_mejora(ctx: dict, silabo: dict | None, grupos: list, meta: float = 0.75,
                            instrucciones: str | None = None, verde: float | None = None) -> list[dict]:
    # semáforo del nivel de logro: rojo hasta meta, amarillo más de meta, verde más de "verde"
    verde = meta if verde is None else verde
    curso = f"{ctx.get('cNomCur') or ''} ({ctx.get('cCodCur') or ''}), periodo {ctx.get('cPeriodo') or ''}"
    bloques = []
    for g in grupos:
        pct = g.get("pct") or []
        niveles = ", ".join(f"nivel {5 - j} = {_pct(v)}" for j, v in enumerate(pct[:5])) or "sin datos"
        nivel = g.get("nivel") if isinstance(g.get("nivel"), (int, float)) else 0
        cumple = "verde: cumple" if nivel > verde else "amarillo: casi cumple" if nivel > meta else "rojo: NO cumple"
        otras = [t for i, t in enumerate(g["actuales"]) if t and i not in g["pedir"]] + list(g.get("repetida") or [])
        reemplazar = [g["actuales"][i] for i in g["pedir"] if g["actuales"][i]]
        bloques.append(
            f"[k={g['k']}] Resultado del Estudiante: {g['resultado']}\n"
            f"Capacidad medible {g['codigo']}: {g['desc']}\n"
            + ("(Esta capacidad ya aparece en otro grupo: propón acciones distintas a las de ese.)\n"
               if any(o["codigo"] == g["codigo"] and o["k"] < g["k"] for o in grupos) else "")
            + f"Estudiantes evaluados: {g.get('n') or '—'}. Porcentaje de estudiantes por nivel: {niveles}.\n"
            f"Nivel de logro (niveles 4 + 5): {_pct(g.get('nivel'))} (semáforo {cumple}).\n"
            f"Instrumentos que la midieron: {', '.join(g.get('instrumentos') or []) or '(sin detalle)'}.\n"
            + (f"Acciones que ya tiene y se quedan (no las repitas): {' | '.join(otras)}\n" if otras else "")
            + (f"Acción que se reemplaza (propón otra distinta): {' | '.join(reemplazar)}\n" if reemplazar else "")
            + f"Pide: {len(g['pedir'])} acción(es) de mejora.")
    sumilla = _contexto_silabo(silabo) if silabo and silabo.get("cSumilla") else "(sin sílabo registrado)"
    pregunta = (
        "Eres docente universitario de Ingeniería de Sistemas y preparas la medición de Resultados del "
        "Estudiante para la acreditación ABET.\n"
        f"Curso: {curso}\nDatos del sílabo:\n{sumilla}\n\n"
        "Niveles: 5 Muy bueno, 4 Bueno, 3 Regular, 2 Malo, 1 Muy malo. El nivel de logro es el porcentaje de "
        f"estudiantes en los niveles 4 o 5. Semáforo: verde más de {_pct(verde)} (cumple), amarillo más de "
        f"{_pct(meta)} (casi cumple), rojo {_pct(meta)} o menos (no cumple).\n\n"
        "Para CADA capacidad de abajo:\n"
        "1. Analiza sus resultados: cómo se reparten los estudiantes entre los niveles, cuánto falta para "
        "llegar a verde y POR QUÉ pudo pasar (causa probable según la capacidad, los instrumentos y el curso).\n"
        "2. Propón las acciones de mejora pedidas, que ataquen esa causa: concretas, medibles y que el docente "
        "pueda hacer en la asignatura el próximo semestre (casos de estudio, horas de práctica, materiales, "
        "asesorías antes de los exámenes, solucionarios, rúbricas, cambios en la evaluación, visitas, roles "
        "en equipo, actualización de temas o bibliografía…). Redáctalas en futuro e impersonal, como: "
        "\"Se presentarán 3 casos de estudio donde ...\" o \"Se destinará 1 hora para que los estudiantes ...\". "
        "Una o dos oraciones, máximo 40 palabras cada una, sin numerarlas.\n\n"
        + "\n\n".join(bloques)
        + "\n\nResponde SOLO un objeto JSON, sin texto adicional:\n"
        '{"capacidades": [{"k": 0, "analisis": "2 a 3 oraciones", "acciones": ["...", "..."]}]}\n'
        "con una entrada por cada [k=...] de arriba y exactamente las acciones pedidas en cada una.")
    if instrucciones:
        pregunta += ("\n\nInstrucciones del docente (tienen prioridad sobre las reglas de redacción; "
                     f"igual responde solo el JSON):\n{instrucciones}")
    lista = [c for c in _json_de(llamar_ia(pregunta)).get("capacidades") or [] if isinstance(c, dict)]
    por_k = {}
    for c in lista:
        try:
            por_k[int(c.get("k"))] = c
        except (TypeError, ValueError):
            continue
    salida = []
    for pos, g in enumerate(grupos):
        # por su k; si la IA no lo puso, por orden (cuando trajo una por capacidad)
        c = por_k.get(g["k"]) or (lista[pos] if len(lista) == len(grupos) else {})
        textos = [re.sub(r"^\s*(\d+[.)-]|[-•*])\s*", "", str(t)).strip() for t in (c.get("acciones") or []) if str(t).strip()]
        salida.append({"k": g["k"], "analisis": str(c.get("analisis") or "").strip(),
                       "acciones": {i: t for i, t in zip(g["pedir"], textos)}})
    if not any(s["acciones"] for s in salida):
        raise RuntimeError("La IA no devolvió acciones de mejora. Intenta otra vez.")
    return salida
