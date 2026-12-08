from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
import pandas as pd
import openpyxl
import unicodedata
import re
import io
from pathlib import Path

app = FastAPI(title="Cruce Power BI vs ETA")

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def normalizar(texto):
    texto = str(texto).strip().lower()
    texto = unicodedata.normalize("NFD", texto)
    texto = "".join(
        c for c in texto
        if unicodedata.category(c) != "Mn"
    )
    return texto


def normalizar_orden(valor):
    if valor is None:
        return ""

    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))

    texto = str(valor).strip()

    if texto.lower() in ["nan", "none", ""]:
        return ""

    if re.fullmatch(r"\d+\.0", texto):
        texto = texto[:-2]

    return texto


def buscar_html():
    candidatos = [
        STATIC_DIR / "index.html",
        BASE_DIR / "index.html",
    ]
    for ruta in candidatos:
        if ruta.exists():
            return ruta.read_text(encoding="utf-8")

    if STATIC_DIR.exists():
        for archivo in STATIC_DIR.glob("*.html"):
            return archivo.read_text(encoding="utf-8")

    return None


@app.get("/", response_class=HTMLResponse)
async def inicio():
    html = buscar_html()
    if html is None:
        raise HTTPException(
            status_code=404,
            detail="No se encontró ningún archivo .html en la carpeta static ni en la raíz."
        )
    return html


@app.post("/procesar")
async def procesar_excels(
    powerbi_file: UploadFile = File(...),
    eta_file: UploadFile = File(...)
):
    try:
        contenido_pbi = await powerbi_file.read()
        contenido_eta = await eta_file.read()

        # =====================================
        # 1. LEER EXCEL ETA
        # =====================================
        df_eta = pd.read_excel(io.BytesIO(contenido_eta), dtype=object)

        columnas_eta = {
            normalizar(c): c for c in df_eta.columns
        }

        requeridas = [
            "orden de trabajo",
            "estado",
            "tecnico",
            "fecha programacion",
            "distrito"
        ]

        for columna in requeridas:
            if columna not in columnas_eta:
                raise HTTPException(
                    status_code=400,
                    detail=f"Falta la columna '{columna}' en ETA."
                )

        col_orden = columnas_eta["orden de trabajo"]
        col_estado = columnas_eta["estado"]
        col_tecnico = columnas_eta["tecnico"]
        col_fecha = columnas_eta["fecha programacion"]
        col_distrito = columnas_eta["distrito"]

        df_eta["_orden_match"] = df_eta[col_orden].apply(normalizar_orden)
        df_eta["_fecha_match"] = pd.to_datetime(
            df_eta[col_fecha],
            errors="coerce",
            dayfirst=True
        )
        df_eta = df_eta.sort_values(
            "_fecha_match",
            ascending=False,
            na_position="last",
            kind="stable"
        )
        df_eta = df_eta.drop_duplicates(
            subset="_orden_match",
            keep="first"
        )

        datos_eta = {}
        for _, fila in df_eta.iterrows():
            orden = fila["_orden_match"]
            if orden:
                datos_eta[orden] = {
                    "status": fila[col_estado],
                    "contrata": fila[col_tecnico],
                    "zona": fila[col_distrito]
                }

        # =====================================
        # 2. ABRIR EXCEL POWER BI ORIGINAL
        # =====================================
        libro = openpyxl.load_workbook(io.BytesIO(contenido_pbi))
        hoja = libro.active

        fila_encabezado = None
        columna_orden = None

        for fila in range(1, min(hoja.max_row, 15) + 1):
            for columna in range(1, hoja.max_column + 1):
                valor = hoja.cell(fila, columna).value
                if valor is not None and normalizar(valor) == "orden_trabajo":
                    fila_encabezado = fila
                    columna_orden = columna
                    break
            if columna_orden:
                break

        if columna_orden is None:
            raise HTTPException(
                status_code=400,
                detail="No se encontró la columna 'orden_trabajo' en Power BI."
            )

        # =====================================
        # 3. AGREGAR LAS TRES COLUMNAS
        # =====================================
        columna_status = hoja.max_column + 1
        columna_contrata = columna_status + 1
        columna_zona = columna_contrata + 1

        hoja.cell(fila_encabezado, columna_status).value = "status"
        hoja.cell(fila_encabezado, columna_contrata).value = "contrata"
        hoja.cell(fila_encabezado, columna_zona).value = "zona"

        # =====================================
        # 4. REALIZAR MATCH
        # =====================================
        coincidencias = 0

        for fila in range(fila_encabezado + 1, hoja.max_row + 1):
            orden = normalizar_orden(hoja.cell(fila, columna_orden).value)
            if not orden:
                continue

            if orden in datos_eta:
                informacion = datos_eta[orden]
                hoja.cell(fila, columna_status).value = informacion["status"]
                hoja.cell(fila, columna_contrata).value = informacion["contrata"]
                hoja.cell(fila, columna_zona).value = informacion["zona"]
                coincidencias += 1

        # =====================================
        # 5. GENERAR ARCHIVO EN MEMORIA
        # =====================================
        salida = io.BytesIO()
        libro.save(salida)
        salida.seek(0)

        headers = {
            "Content-Disposition": 'attachment; filename="PowerBI_actualizado.xlsx"',
            "X-Matches": str(coincidencias),
            "X-Eta-Orders": str(len(datos_eta))
        }

        return StreamingResponse(
            salida,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers
        )

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))