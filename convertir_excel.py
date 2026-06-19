# -*- coding: utf-8 -*-
"""
Convierte 'tabla_vinos.xlsx' en un archivo 'datos.json'.

Ejecútalo cada vez que cambies el Excel:
    python convertir_excel.py

El programa de la API (api.py) lee el datos.json, no el Excel.
Así arranca rapidísimo y es fácil de mover a internet.

COLUMNAS DEL EXCEL (hoja "Vinos"), en este orden:
    A  Nombre           ej: "Marqués de Riscal Reserva"
    B  Bodega           ej: "Marqués de Riscal"
    C  D.O.             ej: "Rioja"
    D  Tipo             ej: "Tinto"  (Tinto/Blanco/Rosado/Espumoso/Dulce)
    E  Uvas             ej: "Tempranillo, Graciano"  (separadas por comas)
    F  Crianza          ej: "Reserva"  (Joven/Crianza/Reserva/Gran Reserva)
    G  Añada            ej: 2018
    H  Graduacion       ej: 14   (% de alcohol)
    I  Temperatura      ej: "16-18 ºC"
    J  Maridajes        ej: "Cordero, quesos curados"  (separados por comas)
    K  Alergenos        ej: "Sulfitos"  (separados por comas)
    L  Vegano           ej: "No"  (Sí/No)
    M  Precio           ej: "15-20 €"
    N  Notas            ej: "Notas de fruta roja y vainilla"
    O  País             ej: "España"  (España/Francia/Italia...)
"""

import json
import unicodedata
from pathlib import Path

import openpyxl

# --- Configuración ---
CARPETA = Path(__file__).parent
ARCHIVO_EXCEL = CARPETA / "tabla_vinos.xlsx"
ARCHIVO_JSON = CARPETA / "datos.json"


def normalizar(texto):
    """Pasa a minúsculas y quita acentos Y la ñ, para poder comparar nombres
    de forma tolerante. Ejemplo: 'Señoráns' y 'senorans' quedan igual.
    (Debe coincidir con la función normalizar() de api.py.)"""
    if texto is None:
        return ""
    texto = str(texto).strip().lower()
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )


def lista_desde_celda(celda):
    """Convierte 'Tempranillo, Graciano' en ['Tempranillo', 'Graciano'].
    Una celda vacía devuelve una lista vacía []."""
    if celda is None or str(celda).strip() == "":
        return []
    return [trozo.strip() for trozo in str(celda).split(",") if trozo.strip()]


def texto_o_none(celda):
    """Limpia una celda de texto; si está vacía devuelve None."""
    if celda is None or str(celda).strip() == "":
        return None
    return str(celda).strip()


def leer_hoja(ws):
    """Lee la hoja 'Vinos' y devuelve una lista de fichas de vino."""
    registros = []
    filas = list(ws.iter_rows(values_only=True))
    # La primera fila es la cabecera, la saltamos (filas[1:])
    for fila in filas[1:]:
        # Aseguramos que la fila tenga al menos 15 columnas (rellenamos con None)
        fila = list(fila) + [None] * (15 - len(fila))

        nombre = fila[0]
        if nombre is None or str(nombre).strip() == "":
            continue  # fila vacía, la ignoramos

        # País: si la celda está vacía, asumimos España (compatibilidad).
        pais = texto_o_none(fila[14]) or "España"

        registros.append({
            "nombre": str(nombre).strip(),
            "nombre_normalizado": normalizar(nombre),
            "bodega": texto_o_none(fila[1]),
            "denominacion_origen": texto_o_none(fila[2]),
            "tipo": texto_o_none(fila[3]),
            "uvas": lista_desde_celda(fila[4]),
            "crianza": texto_o_none(fila[5]),
            "anada": texto_o_none(fila[6]),
            "graduacion": texto_o_none(fila[7]),
            "temperatura_servicio": texto_o_none(fila[8]),
            "maridajes": lista_desde_celda(fila[9]),
            "alergenos": lista_desde_celda(fila[10]),
            "vegano": texto_o_none(fila[11]),
            "precio": texto_o_none(fila[12]),
            "notas": texto_o_none(fila[13]),
            "pais": pais,
        })
    return registros


def main():
    if not ARCHIVO_EXCEL.exists():
        print(f"ERROR: No encuentro el Excel en: {ARCHIVO_EXCEL}")
        return

    print(f"Leyendo: {ARCHIVO_EXCEL.name} ...")
    wb = openpyxl.load_workbook(ARCHIVO_EXCEL, data_only=True)

    vinos = leer_hoja(wb["Vinos"])

    datos = {
        "vinos": vinos,
    }

    with open(ARCHIVO_JSON, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)

    print(f"Listo. He creado: {ARCHIVO_JSON.name}")
    print(f"  - {len(vinos)} vinos")


if __name__ == "__main__":
    main()
