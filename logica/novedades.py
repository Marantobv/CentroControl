import re
from collections import Counter
from datetime import datetime
from io import BytesIO

import numpy as np
import pandas as pd

from logica.diferencias import MESES, PERU, _abrir, _columnas_fecha, _hoja, _limpiar_nombres, normalizar_dni

HOJA = 'Tareo'  # siempre se trabaja con esta hoja
OBLIGATORIAS = ['DNI', 'APELLIDOS Y NOMBRES', 'FEC_ING']
CLAVES = ['DNI', 'APELLIDOS Y NOMBRES', 'FEC_ING']
VALORES = ['F', 'PCG', 'SUS', 'PSG', 'VAC']
ORDEN_HOJAS = ['PCG', 'VAC', 'SUS', 'F', 'PSG']  # orden de las hojas en el Excel


def _fecha_columna(etiqueta):
    """Convierte la cabecera de una columna (d/m/aaaa, d-m-aaaa, aaaa-m-d...) en fecha."""
    texto = str(etiqueta).strip()
    m = re.match(r'^(\d{1,2})[/-](\d{1,2})[/-](\d{4})', texto)
    if m:
        dia, mes, anno = map(int, m.groups())
    else:
        m = re.match(r'^(\d{4})[/-](\d{1,2})[/-](\d{1,2})', texto)
        if not m:
            return pd.NaT
        anno, mes, dia = map(int, m.groups())
    try:
        return pd.Timestamp(anno, mes, dia)
    except ValueError:
        return pd.NaT


def leer_tareo(archivo):
    """Lee la hoja Tareo del Precierre. La cabecera empieza donde A1:A3 dice ASISTENTE."""
    libro = _abrir(archivo, "Precierre")
    real = _hoja(libro, HOJA, "Precierre")

    inicio = libro.parse(real, header=None, nrows=6)
    fila = None
    if inicio.shape[1] > 0:
        for i in range(min(3, len(inicio))):
            if "ASISTENTE" in str(inicio.iat[i, 0]).upper():
                fila = i + 1
                break
    if fila is None:
        raise ValueError(
            f"Precierre, hoja '{real}': no se encontró 'ASISTENTE' en las celdas A1, A2 ni A3. "
            "La fila de títulos debe estar entre las filas 1 y 3."
        )

    df = libro.parse(real, skiprows=fila - 1)
    df.columns = _limpiar_nombres(df.columns)

    faltan = [c for c in OBLIGATORIAS if c not in df.columns]
    if faltan:
        # ¿Los títulos están en otra fila?
        pista = ""
        for i in range(len(inicio)):
            nombres = {re.sub(r'\s+', ' ', str(v).strip()).upper() for v in inicio.iloc[i]}
            if i + 1 != fila and all(c in nombres for c in OBLIGATORIAS):
                pista = f" Los títulos parecen estar en la fila {i + 1}."
                break
        raise ValueError(
            f"Precierre, hoja '{real}': no se encontraron las columnas {', '.join(faltan)} en la fila {fila} "
            f"(la que empieza con ASISTENTE).{pista} Revisa en qué fila están los títulos."
        )
    return df, fila


def _rangos(d, igual, valor):
    """Rangos consecutivos de un estado por persona (d ya viene ordenado por persona y fecha)."""
    mask = (d['ESTADO'] == valor).to_numpy()
    anterior = np.concatenate([[False], mask[:-1]])
    inicio_rango = mask & ~(anterior & igual)
    id_rango = np.cumsum(inicio_rango)

    sel = d[mask].copy()
    sel['_rango'] = id_rango[mask]
    primeras = sel.drop_duplicates('_rango', keep='first')
    ultimas = sel.drop_duplicates('_rango', keep='last')

    res = primeras[CLAVES].reset_index(drop=True)
    res['INICIO'] = primeras['FECHA'].to_numpy()
    res['FIN'] = ultimas['FECHA'].to_numpy()
    res['CANTIDAD'] = sel.groupby('_rango').size().to_numpy()
    return res


def generar_novedades(archivo):
    """Genera el reporte de novedades (F, PCG, SUS, PSG, VAC). Devuelve (bytes_del_excel, resumen)."""
    df, fila = leer_tareo(archivo)
    avisos = []

    columnas_fecha = _columnas_fecha(df, "Precierre")
    fechas = [_fecha_columna(c) for c in columnas_fecha]
    if all(pd.isna(f) for f in fechas):
        raise ValueError("Precierre: no se pudo leer ninguna fecha de la cabecera (ejemplo: 1/10/2026).")

    # Filas sin DNI no se pueden asignar a nadie
    vacios = df['DNI'].isna() | df['DNI'].astype(str).str.strip().eq('')
    sin_dni = int((vacios & df['APELLIDOS Y NOMBRES'].notna()).sum())
    if sin_dni:
        avisos.append(f"{sin_dni} fila(s) con nombre pero sin DNI se ignoraron.")
    df = df[~vacios]
    if df.empty:
        raise ValueError("Precierre: no hay registros con DNI debajo de la cabecera.")

    base = df[CLAVES].copy()
    base['DNI'] = normalizar_dni(base['DNI'])
    base['APELLIDOS Y NOMBRES'] = base['APELLIDOS Y NOMBRES'].fillna('').astype(str)
    base['FEC_ING'] = pd.to_datetime(base['FEC_ING'], errors='coerce', dayfirst=True)

    repetidos = base['DNI'][base['DNI'].duplicated(keep=False)].unique()
    if len(repetidos):
        lista = ', '.join(repetidos[:10]) + ('...' if len(repetidos) > 10 else '')
        avisos.append(
            f"Hay {len(repetidos)} DNI repetido(s) en el Precierre, con más de una fila ({lista}). "
            "Sus fechas se mezclan y los rangos de esas personas pueden salir cortados o duplicados."
        )

    # Estados escritos con espacios o minúsculas (ej. "f ") no se cuentan: se avisa
    estados = df[columnas_fecha].to_numpy(dtype=object)
    unicos = {v for v in pd.unique(estados.ravel()) if isinstance(v, str)}
    raros = {v for v in unicos if v != v.strip().upper() and v.strip().upper() in VALORES}
    if raros:
        celdas = int(np.isin(estados, list(raros)).sum())
        ejemplos = ', '.join(f"'{v}'" for v in sorted(raros)[:5])
        avisos.append(
            f"{celdas} celda(s) tienen un estado con espacios o minúsculas ({ejemplos}) y no se cuentan. "
            "Corrígelas en el Precierre si corresponde."
        )

    # Una fila por persona y fecha
    n = len(columnas_fecha)
    largo = base.loc[base.index.repeat(n)].reset_index(drop=True)
    largo['FECHA'] = np.tile(pd.DatetimeIndex(fechas).to_numpy(), len(base))
    largo['ESTADO'] = estados.ravel()

    d = largo.sort_values(CLAVES + ['FECHA'], kind='stable').reset_index(drop=True)
    claves = d[CLAVES]
    previa = claves.shift()
    igual = ((claves == previa) | (claves.isna() & previa.isna())).all(axis=1).to_numpy()

    resultados = {valor: _rangos(d, igual, valor) for valor in VALORES}

    todos = pd.concat(resultados.values(), ignore_index=True)
    sin_fecha = todos.loc[todos['FEC_ING'].isna(), 'DNI'].nunique()
    if sin_fecha:
        avisos.append(
            f"{sin_fecha} persona(s) del reporte no tienen una FEC_ING válida; aparecen con la fecha en blanco."
        )

    # Mes del reporte: el más frecuente entre las fechas de la cabecera
    meses = Counter(f.month for f in fechas if pd.notna(f))
    mes_nombre = MESES[meses.most_common(1)[0][0]]
    archivo_salida = f"Reporte Tawa - {mes_nombre} {datetime.now(PERU):%Y%m%d}.xlsx"

    salida = BytesIO()
    with pd.ExcelWriter(salida, engine='openpyxl') as writer:
        for hoja in ORDEN_HOJAS:
            resultados[hoja].to_excel(writer, sheet_name=hoja, index=False)

    resumen = {
        "archivo": archivo_salida,
        "mes": mes_nombre.capitalize(),
        "fila": fila,
        "conteos": {hoja: len(resultados[hoja]) for hoja in ORDEN_HOJAS},
        "avisos": avisos,
    }
    return salida.getvalue(), resumen
