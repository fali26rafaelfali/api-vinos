# -*- coding: utf-8 -*-
"""
API de Vinos.

Devuelve fichas completas de vinos: bodega, D.O. (Denominación de Origen),
uvas, tipo, crianza, maridajes, alérgenos y notas de cata.

Cómo arrancarla (en la terminal, dentro de esta carpeta):
    uvicorn api:app --reload

Luego abre en el navegador:  http://127.0.0.1:8000/docs
"""

import json
import os
import unicodedata
from pathlib import Path

from fastapi import FastAPI, Query, Request
from fastapi.responses import JSONResponse

# --- Seguridad: solo permitir peticiones que vengan de RapidAPI ---
# RapidAPI envía una "contraseña secreta" oculta en cada petición.
# Si configuras esta contraseña en la variable de entorno RAPIDAPI_PROXY_SECRET,
# la API rechazará a quien intente entrar por su cuenta (saltándose RapidAPI).
# Si NO la configuras, la API funciona abierta (útil para pruebas locales).
RAPIDAPI_SECRET = os.environ.get("RAPIDAPI_PROXY_SECRET")

# Estas rutas siempre quedan abiertas (inicio, salud y documentación).
RUTAS_PUBLICAS = {"/", "/salud", "/docs", "/openapi.json", "/redoc"}

# --- Aviso legal que va en TODAS las respuestas ---
AVISO = (
    "Información orientativa sobre vinos. Datos como añada, precio, graduación, "
    "alérgenos y la condición de apto para veganos NO están verificados oficialmente "
    "y pueden variar según la bodega y la añada: confírmalos siempre con el "
    "etiquetado oficial de la botella o con el productor. Consume con moderación."
)

# --- Cargar los datos al arrancar ---
CARPETA = Path(__file__).parent
with open(CARPETA / "datos.json", encoding="utf-8") as f:
    DATOS = json.load(f)

VINOS = DATOS["vinos"]
# Diccionario para buscar un vino concreto por su nombre, rapidísimo.
VINOS_POR_NOMBRE = {v["nombre_normalizado"]: v for v in VINOS}


def normalizar(texto):
    """Minúsculas y sin acentos NI ñ, para que la búsqueda sea tolerante.
    Así 'Albarino', 'albariño' y 'ALBARIÑO' se consideran iguales."""
    if texto is None:
        return ""
    texto = str(texto).strip().lower()
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )


def contiene(lista_o_texto, busqueda):
    """True si 'busqueda' aparece dentro del campo (sea texto o lista)."""
    objetivo = normalizar(busqueda)
    if isinstance(lista_o_texto, list):
        return any(objetivo in normalizar(x) for x in lista_o_texto)
    return objetivo in normalizar(lista_o_texto)


# --- Crear la aplicación ---
app = FastAPI(
    title="API de Vinos",
    description=(
        "Fichas completas de vinos: bodega, Denominación de Origen, uvas, "
        "tipo, crianza, maridajes, alérgenos y notas de cata.\n\n" + AVISO
    ),
    version="1.0.0",
)


# --- El "portero": revisa la contraseña de RapidAPI en cada petición ---
@app.middleware("http")
async def comprobar_rapidapi(request: Request, call_next):
    if RAPIDAPI_SECRET and request.url.path not in RUTAS_PUBLICAS:
        recibido = request.headers.get("X-RapidAPI-Proxy-Secret")
        if recibido != RAPIDAPI_SECRET:
            return JSONResponse(
                status_code=403,
                content={
                    "error": "Acceso permitido solo a través de RapidAPI.",
                    "aviso": AVISO,
                },
            )
    return await call_next(request)


@app.get("/salud")
def salud():
    """Comprueba que la API está viva y cuántos vinos tiene cargados."""
    return {"estado": "ok", "vinos_cargados": len(VINOS)}


@app.get("/vinos")
def listar_vinos():
    """Lista todos los vinos disponibles (nombre, bodega, tipo y país)."""
    return {
        "total": len(VINOS),
        "vinos": [
            {
                "nombre": v["nombre"],
                "bodega": v["bodega"],
                "tipo": v["tipo"],
                "pais": v.get("pais"),
            }
            for v in VINOS
        ],
    }


@app.get("/paises")
def listar_paises():
    """Lista los países disponibles y cuántos vinos tiene cada uno."""
    conteo = {}
    for v in VINOS:
        pais = v.get("pais") or "(sin país)"
        conteo[pais] = conteo.get(pais, 0) + 1
    return {
        "total_paises": len(conteo),
        "paises": dict(sorted(conteo.items(), key=lambda x: -x[1])),
    }


@app.get("/vino")
def ficha_vino(
    nombre: str = Query(..., description="Nombre del vino, ej: 'Marqués de Riscal Reserva'"),
):
    """Devuelve la ficha COMPLETA de un vino concreto por su nombre."""
    encontrado = VINOS_POR_NOMBRE.get(normalizar(nombre))
    if encontrado:
        return {"encontrado": True, "vino": encontrado, "aviso": AVISO}
    return {
        "encontrado": False,
        "consulta": nombre,
        "nota": "Ese vino no está en la base de datos. Prueba con /vinos para ver la lista.",
        "aviso": AVISO,
    }


@app.get("/buscar")
def buscar_vinos(
    pais: str = Query(None, description="País, ej: 'España', 'Francia', 'Italia'"),
    denominacion: str = Query(None, description="Denominación de Origen / appellation, ej: 'Rioja', 'Burdeos'"),
    tipo: str = Query(None, description="Tipo, ej: 'Tinto', 'Blanco', 'Espumoso'"),
    uva: str = Query(None, description="Variedad de uva, ej: 'Tempranillo', 'Merlot'"),
    crianza: str = Query(None, description="Crianza, ej: 'Reserva'"),
    maridaje: str = Query(None, description="Plato para maridar, ej: 'cordero'"),
):
    """
    Busca vinos por uno o varios filtros a la vez.

    Ejemplos:
    - /buscar?pais=Francia&tipo=Tinto
    - /buscar?denominacion=Rioja&tipo=Tinto
    - /buscar?uva=Albariño
    - /buscar?maridaje=marisco
    """
    resultados = []
    for v in VINOS:
        if pais and not contiene(v.get("pais"), pais):
            continue
        if denominacion and not contiene(v["denominacion_origen"], denominacion):
            continue
        if tipo and not contiene(v["tipo"], tipo):
            continue
        if uva and not contiene(v["uvas"], uva):
            continue
        if crianza and not contiene(v["crianza"], crianza):
            continue
        if maridaje and not contiene(v["maridajes"], maridaje):
            continue
        resultados.append(v)

    return {
        "total": len(resultados),
        "filtros": {
            "pais": pais,
            "denominacion": denominacion,
            "tipo": tipo,
            "uva": uva,
            "crianza": crianza,
            "maridaje": maridaje,
        },
        "vinos": resultados,
        "aviso": AVISO,
    }


@app.get("/maridaje")
def recomendar_maridaje(
    plato: str = Query(..., description="Plato o alimento, ej: 'cordero asado', 'marisco'"),
):
    """Recomienda vinos que maridan bien con un plato o alimento."""
    resultados = [v for v in VINOS if contiene(v["maridajes"], plato)]
    return {
        "consulta": plato,
        "total": len(resultados),
        "recomendaciones": [
            {
                "nombre": v["nombre"],
                "bodega": v["bodega"],
                "tipo": v["tipo"],
                "denominacion_origen": v["denominacion_origen"],
                "maridajes": v["maridajes"],
            }
            for v in resultados
        ],
        "aviso": AVISO,
    }


@app.get("/")
def inicio():
    """Página de inicio: explica cómo usar la API."""
    return {
        "mensaje": "API de Vinos",
        "documentacion": "/docs",
        "ejemplos": [
            "/vinos",
            "/paises",
            "/vino?nombre=Marqués de Riscal Reserva",
            "/buscar?pais=Francia&tipo=Tinto",
            "/buscar?denominacion=Rioja&tipo=Tinto",
            "/buscar?uva=Albariño",
            "/maridaje?plato=marisco",
            "/salud",
        ],
        "aviso": AVISO,
    }
