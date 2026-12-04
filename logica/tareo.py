import calendar
from datetime import datetime
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook

from logica.validar_siol import buscar_hoja

HOJAS_VALIDAS = ["Consolidado", "Tareo"]
COLUMNA_MES = 29  # columna AD (A = 0): su cabecera trae la fecha que define el mes
OBLIGATORIAS = ["DNI", "APELLIDOS Y NOMBRES", "COD CLIENTE SCA22", "CLIENTE"]

# Lista de valores válidos, de mayor a menor prioridad
PRIORIDADES = ['F', 'PSG', 'VAC', 'SUS', 'DM', 'A', 'D', 'ROT', 'REL', 'JP', 'NA', 'N/A', 'INGR']

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


def _rebobinar(archivo):
    if hasattr(archivo, "seek"):
        archivo.seek(0)


def _a_fecha(valor):
    """Convierte una cabecera (texto d/m/yyyy o fecha real) en Timestamp; None si no es fecha."""
    if isinstance(valor, (datetime, pd.Timestamp)):
        return pd.Timestamp(valor)
    if isinstance(valor, str):
        fecha = pd.to_datetime(valor.strip(), format='%d/%m/%Y', errors='coerce')
        return None if pd.isna(fecha) else fecha
    return None


def listar_hojas(archivo):
    """Devuelve las hojas 'Consolidado' y/o 'Tareo' que existan (sin importar mayúsculas)."""
    _rebobinar(archivo)
    try:
        libro = load_workbook(archivo, read_only=True)
    except Exception:
        raise ValueError("No se pudo abrir el archivo. Debe ser un .xlsx válido y sin contraseña.")
    try:
        nombres = libro.sheetnames
    finally:
        libro.close()

    hojas = [h for h in (buscar_hoja(nombres, n) for n in HOJAS_VALIDAS) if h]
    if not hojas:
        raise ValueError(
            f"El archivo no tiene la hoja 'Consolidado' ni 'Tareo'. Hojas encontradas: {', '.join(nombres)}. "
            "¿Subiste el archivo correcto?"
        )
    return hojas


def leer_cierre(archivo, hoja):
    """Lee y valida una hoja del archivo de cierre. Devuelve (df, avisos)."""
    _rebobinar(archivo)
    try:
        libro = pd.ExcelFile(archivo, engine="openpyxl")
    except Exception:
        raise ValueError("No se pudo abrir el archivo. Debe ser un .xlsx válido y sin contraseña.")

    real = buscar_hoja(libro.sheet_names, hoja)
    if real is None:
        raise ValueError(f"Falta la hoja '{hoja}'. Hojas encontradas: {', '.join(libro.sheet_names)}.")

    # La cabecera empieza donde la columna A (filas 1 a 3) dice "ASISTENTE"
    inicio = libro.parse(real, header=None, nrows=3)
    fila = None
    if inicio.shape[1] > 0:
        for i in range(len(inicio)):
            if "ASISTENTE" in str(inicio.iat[i, 0]).upper():
                fila = i + 1
                break
    if fila is None:
        raise ValueError(f"Hoja '{real}': no se encontró 'ASISTENTE' en las celdas A1, A2 ni A3.")

    df = libro.parse(real, skiprows=fila - 1)
    # Títulos en mayúsculas y sin espacios (las columnas que son fechas no se tocan)
    df.columns = [c.strip().upper() if isinstance(c, str) else c for c in df.columns]

    faltan = [c for c in OBLIGATORIAS if c not in df.columns]
    if faltan:
        raise ValueError(f"Hoja '{real}': faltan estas columnas en la cabecera: {', '.join(faltan)}.")
    repetidas = [c for c in OBLIGATORIAS if list(df.columns).count(c) > 1]
    if repetidas:
        raise ValueError(f"Hoja '{real}': estas columnas están repetidas: {', '.join(repetidas)}.")

    return df, []


def generar_tareo(archivo, hoja):
    """Genera el consolidado de tareo. Devuelve (bytes_del_excel, resumen)."""
    df, avisos = leer_cierre(archivo, hoja)

    columnas_fecha = [(c, f) for c in df.columns if (f := _a_fecha(c)) is not None]
    if not columnas_fecha:
        raise ValueError("No hay columnas de fechas en la cabecera (ejemplo válido: 1/10/2026).")

    # El mes y el año salen de la fecha en la columna AD
    referencia = _a_fecha(df.columns[COLUMNA_MES]) if len(df.columns) > COLUMNA_MES else None
    if referencia is None:
        referencia = columnas_fecha[0][1]
        avisos.append(
            f"La celda AD de la cabecera no tiene una fecha (ejemplo: 1/10/2026). "
            f"Se usó la primera columna de fecha ({columnas_fecha[0][0]}) para detectar el mes."
        )
    anno, mes = referencia.year, referencia.month
    dias_en_mes = calendar.monthrange(anno, mes)[1]
    nombre_mes = MESES[mes - 1].capitalize()

    columnas_validas = [c for c, f in columnas_fecha if f.year == anno and f.month == mes]
    if len(columnas_validas) != dias_en_mes:
        dias_presentes = {f.day for c, f in columnas_fecha if f.year == anno and f.month == mes}
        sin_columna = sorted(set(range(1, dias_en_mes + 1)) - dias_presentes)
        detalle = f" Faltan los días: {', '.join(map(str, sin_columna))}." if sin_columna else ""
        avisos.append(
            f"Se esperaban {dias_en_mes} columnas de fecha para {nombre_mes} {anno} y se encontraron "
            f"{len(columnas_validas)}.{detalle}"
        )

    sin_dni = int((df['DNI'].isna() & df['APELLIDOS Y NOMBRES'].notna()).sum())
    if sin_dni:
        avisos.append(f"{sin_dni} fila(s) con nombre pero sin DNI se ignoraron.")

    # Crear un DataFrame filtrado con las columnas relevantes
    df_filtered = df[['DNI', 'APELLIDOS Y NOMBRES'] + columnas_validas]
    if df_filtered['DNI'].isna().all():
        raise ValueError("No hay registros con DNI debajo de la cabecera.")

    # Separar en dos DataFrames: uno para los DNI únicos y otro para los repetidos
    df_dniunico = df_filtered.groupby('DNI').filter(lambda x: len(x) == 1)
    df_dnirepetidos = df_filtered.groupby('DNI').filter(lambda x: len(x) > 1)

    # Por cada DNI repetido, elegir en cada fecha el valor de mayor prioridad (si no hay, 'J')
    filas_reducidas = []
    for dni, filas in df_dnirepetidos.groupby('DNI'):
        resultado = []
        for fecha in columnas_validas:
            valores = set(filas[fecha].dropna().unique())
            elegido = next((p for p in PRIORIDADES if p in valores), None)
            resultado.append(elegido if elegido is not None else 'J')
        filas_reducidas.append([dni, filas['APELLIDOS Y NOMBRES'].iloc[0]] + resultado)
    df_dnireducido = pd.DataFrame(
        filas_reducidas, columns=['DNI', 'APELLIDOS Y NOMBRES'] + columnas_validas
    )

    df_final = pd.concat([df_dniunico, df_dnireducido], ignore_index=True)

    # "BUSCARV": si un DNI aparece varias veces se toma la PRIMERA coincidencia
    col_busqueda = ['COD CLIENTE SCA22', 'CLIENTE']
    df_buscarv = df[['DNI'] + col_busqueda].drop_duplicates(subset='DNI', keep='first')
    df_final = df_final.merge(df_buscarv, on='DNI', how='left')
    df_final = df_final[['DNI', 'APELLIDOS Y NOMBRES'] + col_busqueda + columnas_validas]

    salida = BytesIO()
    with pd.ExcelWriter(salida, engine='openpyxl') as writer:
        df_dniunico.to_excel(writer, sheet_name='DNIUNICOS', index=False)
        df_dnirepetidos.to_excel(writer, sheet_name='DNIREPETIDOS', index=False)
        df_dnireducido.to_excel(writer, sheet_name='DNIREDUCIDOS', index=False)
        df_final.to_excel(writer, sheet_name='TAREO', index=False)

    resumen = {
        "hoja": hoja,
        "mes": nombre_mes,
        "anno": anno,
        "dias": dias_en_mes,
        "dni_unicos": len(df_dniunico),
        "dni_repetidos": int(df_dnirepetidos['DNI'].nunique()),
        "avisos": avisos,
    }
    return salida.getvalue(), resumen
