# API de Vinos 🍷

API que devuelve fichas completas de vinos: bodega, Denominación de Origen,
uvas, tipo, crianza, maridajes, alérgenos y notas de cata.

Está hecha **igual** que tu API de alérgenos, así que el flujo te sonará.

---

## 1) Para probarla en tu ordenador

Abre la terminal **dentro de esta carpeta** y escribe:

```
uvicorn api:app --reload
```

Luego abre en el navegador: **http://127.0.0.1:8000/docs**
Ahí puedes probar todo pulsando "Try it out".

Para parar la API: pulsa `Ctrl + C` en la terminal.

---

## 2) Qué sabe responder la API

| Para qué sirve | Cómo se pide (ejemplo) |
|---|---|
| Ver todos los vinos | `/vinos` |
| Ficha completa de un vino | `/vino?nombre=Martin Codax` |
| Buscar por Denominación de Origen | `/buscar?denominacion=Rioja` |
| Buscar por tipo | `/buscar?tipo=Blanco` |
| Buscar por uva | `/buscar?uva=Albariño` |
| Buscar combinando filtros | `/buscar?denominacion=Rioja&tipo=Tinto` |
| Recomendar vino para un plato | `/maridaje?plato=marisco` |
| Comprobar que está viva | `/salud` |

---

## 3) Cómo añadir o cambiar vinos (tu trabajo importante)

1. Abre **`tabla_vinos.xlsx`** y rellena una fila por cada vino.
   Las columnas son: Nombre, Bodega, D.O., Tipo, Uvas, Crianza, Añada,
   Graduación, Temperatura, Maridajes, Alérgenos, Vegano, Precio, Notas.
   - En **Uvas**, **Maridajes** y **Alérgenos** puedes poner varios separados
     por comas, ej: `Tempranillo, Graciano`.
2. Guarda el Excel.
3. En la terminal, ejecuta el convertidor:
   ```
   python convertir_excel.py
   ```
   Esto actualiza el archivo `datos.json`.
4. (Si ya está en internet) sube los cambios con git:
   ```
   git add .
   git commit -m "Nuevos vinos"
   git push
   ```
   Render se actualiza solo.

> ⚠️ La API lee el `datos.json`, **no** el Excel. Por eso hay que ejecutar
> `python convertir_excel.py` cada vez que cambies el Excel.

---

## 4) Para subirla a internet (Render) y venderla (RapidAPI)

Es **exactamente el mismo proceso** que hiciste con la API de alérgenos:

1. Crea un repositorio nuevo en GitHub (ej: `api-vinos`) y sube esta carpeta.
2. En Render: "New Web Service" → conecta el repo `api-vinos`.
   Render leerá el `render.yaml` y arrancará solo.
3. En RapidAPI: publica una API nueva apuntando a la URL de Render.
4. Seguridad: en Render, crea la variable de entorno
   **`RAPIDAPI_PROXY_SECRET`** con el secreto que te da RapidAPI.
   Así solo RapidAPI podrá usar tu API (los demás reciben error 403).

---

## Archivos de esta carpeta

- `api.py` → el programa de la API (lo que responde a las preguntas).
- `convertir_excel.py` → convierte el Excel en `datos.json`.
- `tabla_vinos.xlsx` → **tus datos** (lo que rellenas tú).
- `datos.json` → los datos que lee la API (se genera solo).
- `requirements.txt`, `Procfile`, `render.yaml`, `runtime.txt` → para internet.
