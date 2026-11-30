import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

HOJA = "Diarias"
FILA_CABECERA = 3
COLUMNA_INICIAL = 2  # columna B
OBLIGATORIAS = ["DNI", "FECHA", "CECO", "STATUS"]  # las que usa el cálculo


def _texto(valor):
    return "" if valor is None else str(valor).strip().upper()


def buscar_hoja(hojas, nombre):
    """Devuelve el nombre real de la hoja sin importar mayúsculas ni espacios."""
    for hoja in hojas:
        if hoja.strip().upper() == nombre.upper():
            return hoja
    return None


def _filas(mascara):
    """Convierte las filas con error en números de fila de Excel."""
    numeros = [str(i) for i in mascara[mascara].index[:10]]
    extra = "..." if mascara.sum() > 10 else ""
    return ", ".join(numeros) + extra


def leer_siol(archivo):
    """Valida el Excel SIOL y lo devuelve como DataFrame."""
    try:
        libro = load_workbook(archivo, read_only=True, data_only=True)
    except Exception:
        raise ValueError("SIOL: no se pudo abrir el archivo. Debe ser un .xlsx válido y sin contraseña.")

    try:
        hoja = buscar_hoja(libro.sheetnames, HOJA)
        if hoja is None:
            raise ValueError(
                f"SIOL: falta la hoja '{HOJA}'. Hojas encontradas: {', '.join(libro.sheetnames)}. "
                "¿Subiste el archivo correcto?"
            )
        celdas = [list(f) for f in libro[hoja].iter_rows(min_row=1, min_col=1, values_only=True)]
    finally:
        libro.close()

    # Buscar la cabecera en las primeras 20 filas
    posicion = None
    for n, fila in enumerate(celdas[:20], start=1):
        nombres = [_texto(v) for v in fila]
        if len(set(OBLIGATORIAS) & set(nombres)) >= 2:
            primera = next(i for i, v in enumerate(nombres, start=1) if v)
            posicion = (n, primera)
            break

    if posicion is None:
        raise ValueError(
            f"SIOL: no se encontró la cabecera. La hoja '{HOJA}' debe tener los títulos "
            "(AREA, APELLIDOS Y NOMBRES2, DNI, FECHA...) en la fila 3, desde la celda B3."
        )
    if posicion != (FILA_CABECERA, COLUMNA_INICIAL):
        celda = f"{get_column_letter(posicion[1])}{posicion[0]}"
        raise ValueError(f"SIOL: la cabecera empieza en {celda}, pero debe empezar en B3.")

    cabecera = [_texto(v) for v in celdas[FILA_CABECERA - 1]]
    faltan = [c for c in OBLIGATORIAS if c not in cabecera]
    if faltan:
        raise ValueError(f"SIOL: faltan estas columnas en la fila 3: {', '.join(faltan)}.")
    repetidas = [c for c in OBLIGATORIAS if cabecera.count(c) > 1]
    if repetidas:
        raise ValueError(f"SIOL: estas columnas están repetidas: {', '.join(repetidas)}.")

    # El índice del DataFrame es el número de fila en Excel
    datos = celdas[FILA_CABECERA:]
    df = pd.DataFrame(datos, index=range(FILA_CABECERA + 1, FILA_CABECERA + 1 + len(datos)))
    df = df.reindex(columns=range(len(cabecera)))
    df.columns = [nombre or f"SIN_NOMBRE_{i}" for i, nombre in enumerate(cabecera)]
    df = df.loc[:, ~df.columns.duplicated()]
    df = df.replace(r"^\s*$", None, regex=True).dropna(how="all")

    con_status = df[df["STATUS"].notna()]
    if con_status.empty:
        raise ValueError("SIOL: no hay registros con STATUS debajo de la cabecera.")

    errores = []
    for col in ["DNI", "CECO", "FECHA"]:
        vacias = con_status[col].isna()
        if vacias.any():
            errores.append(f"{col} vacío en las filas: {_filas(vacias)}")

    fechas = pd.to_datetime(df["FECHA"], format="%Y-%d-%b", errors="coerce")
    malas = df["FECHA"].notna() & fechas.isna()
    if malas.any():
        errores.append(f"FECHA con formato incorrecto (ejemplo válido: 2026-15-Oct) en las filas: {_filas(malas)}")

    if errores:
        raise ValueError("SIOL: corrige lo siguiente:\n\n- " + "\n- ".join(errores))

    df["FECHA"] = fechas
    return df