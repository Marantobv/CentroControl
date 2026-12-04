import re
from datetime import datetime, timedelta, timezone
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from logica.validar_siol import buscar_hoja

COLUMNA_DNI2 = 24  # columna Y (A = 0): en el Precierre su cabecera se renombra a DNI2
BASE = ['APELLIDOS Y NOMBRES', 'COD CLIENTE SCA22', 'CLIENTE']
ESTADOS = ['A', 'BAJA', 'D', 'DM', 'DT', 'F', 'INGR', 'PCG', 'PCGX', 'PSG', 'SUS', 'VAC']
ESTADOS_CONTROL = ['F', 'PSG', 'PCG', 'SUS', 'VAC']

# Formatos posibles para columnas de fecha
FORMATOS_FECHA = [
    r"^\d{1,2}/\d{1,2}/\d{4}",
    r"^\d{4}/\d{1,2}/\d{1,2}",
    r"^\d{1,2}-\d{1,2}-\d{4}",
    r"^\d{4}-\d{1,2}-\d{1,2}",
]

MESES = {1: 'ENERO', 2: 'FEBRERO', 3: 'MARZO', 4: 'ABRIL', 5: 'MAYO', 6: 'JUNIO', 7: 'JULIO',
         8: 'AGOSTO', 9: 'SEPTIEMBRE', 10: 'OCTUBRE', 11: 'NOVIEMBRE', 12: 'DICIEMBRE'}

PERU = timezone(timedelta(hours=-5))  # Lima no tiene horario de verano


def _rebobinar(archivo):
    if hasattr(archivo, "seek"):
        archivo.seek(0)


def _limpiar_nombres(nombres):
    """Texto, sin espacios sobrantes y en mayúsculas."""
    return [re.sub(r'\s+', ' ', str(c).strip()).upper() for c in nombres]


def normalizar_dni(serie):
    """Normaliza el DNI solo para cruzar Precierre y Cierre."""
    return serie.astype(str).str.strip().str.replace(r'\.0$', '', regex=True)


def _abrir(archivo, etiqueta):
    _rebobinar(archivo)
    try:
        return pd.ExcelFile(archivo, engine="openpyxl")
    except Exception:
        raise ValueError(f"{etiqueta}: no se pudo abrir el archivo. Debe ser un .xlsx válido y sin contraseña.")


def _hoja(libro, hoja, etiqueta):
    real = buscar_hoja(libro.sheet_names, hoja)
    if real is None:
        raise ValueError(f"{etiqueta}: falta la hoja '{hoja}'. Hojas encontradas: {', '.join(libro.sheet_names)}.")
    return real


def _columnas_fecha(df, etiqueta):
    columnas = [c for c in df.columns if any(re.match(f, str(c).strip()) for f in FORMATOS_FECHA)]
    if not 28 <= len(columnas) <= 31:
        raise ValueError(
            f"{etiqueta}: no se encontraron entre 28 y 31 columnas con fechas válidas "
            f"(ejemplo: 1/10/2026). Se encontraron {len(columnas)}."
        )
    return columnas


def _exigir(df, columnas, etiqueta):
    faltan = [c for c in columnas if c not in df.columns]
    if faltan:
        raise ValueError(f"{etiqueta}: faltan estas columnas en la cabecera: {', '.join(faltan)}.")


def _marcar_dni2(nombres, avisos):
    """Devuelve los nombres de columna con la del DNI renombrada a DNI2 (se busca en la columna Y)."""
    if len(nombres) > COLUMNA_DNI2 and nombres[COLUMNA_DNI2].startswith('DNI'):
        idx = COLUMNA_DNI2
    elif 'DNI2' in nombres:
        idx = nombres.index('DNI2')
    else:
        candidatas = [i for i, n in enumerate(nombres) if n.startswith('DNI')]
        if not candidatas:
            raise ValueError("Precierre: no se encontró la columna DNI (debe estar en la columna Y).")
        if len(candidatas) > 1:
            raise ValueError("Precierre: hay varias columnas DNI y ninguna está en la columna Y.")
        idx = candidatas[0]
        avisos.append(
            f"En el Precierre la columna DNI no está en la Y sino en la {get_column_letter(idx + 1)}; "
            "se usó esa como DNI2."
        )
    nombres = list(nombres)
    nombres[idx] = 'DNI2'
    if nombres.count('DNI2') > 1:
        raise ValueError("Precierre: hay más de una columna DNI2.")
    return nombres


def leer_precierre(archivo, hoja):
    """Lee el Precierre: cabecera donde A1:A3 dice ASISTENTE, y renombra a DNI2 la columna Y."""
    avisos = []
    libro = _abrir(archivo, "Precierre")
    real = _hoja(libro, hoja, "Precierre")

    inicio = libro.parse(real, header=None, nrows=3)
    fila = None
    if inicio.shape[1] > 0:
        for i in range(len(inicio)):
            if "ASISTENTE" in str(inicio.iat[i, 0]).upper():
                fila = i + 1
                break
    if fila is None:
        raise ValueError(f"Precierre, hoja '{real}': no se encontró 'ASISTENTE' en las celdas A1, A2 ni A3.")

    df = libro.parse(real, skiprows=fila - 1)
    df.columns = _marcar_dni2(_limpiar_nombres(df.columns), avisos)
    _exigir(df, ['DNI2'] + BASE, "Precierre")
    return df, avisos


def leer_cierre(archivo):
    """Lee la hoja TAREO del archivo generado en el módulo 1 (cabecera en la fila 1)."""
    libro = _abrir(archivo, "Cierre")
    real = _hoja(libro, 'TAREO', "Cierre")
    df = libro.parse(real)
    df.columns = _limpiar_nombres(df.columns)
    _exigir(df, ['DNI'] + BASE, "Cierre")
    return df


def _a_largo(df, columnas_fecha):
    """Una fila por persona y fecha: repite las columnas que no son fecha y agrega FECHA y ESTADO."""
    otras = df.drop(columns=columnas_fecha)
    repetidas = pd.DataFrame(np.repeat(otras.values, len(columnas_fecha), axis=0), columns=otras.columns)
    estados = pd.DataFrame({
        'FECHA': np.tile(np.array(columnas_fecha, dtype=object), len(df)),
        'ESTADO': df[columnas_fecha].to_numpy(dtype=object).ravel(),
    })
    return pd.concat([repetidas.reset_index(drop=True), estados], axis=1)


def _resumen_estados(df, clave_dni, sufijo):
    """Cuenta cuántas veces aparece cada estado por DNI y cliente."""
    claves = [clave_dni, 'COD CLIENTE SCA22']
    marcas = df[claves].copy()
    columnas = []
    for estado in ESTADOS:
        col = f'{estado}_{sufijo}'
        marcas[col] = df['ESTADO'] == estado
        columnas.append(col)
    resumen = marcas.groupby(claves)[columnas].sum().reset_index()
    resumen[f'TOTAL_{sufijo}'] = resumen[columnas].sum(axis=1)
    return resumen


def _tipos(serie):
    return {'texto' if isinstance(v, str) else 'numero' for v in serie.dropna()}


def _meses(columnas):
    fechas = pd.to_datetime(pd.Series([str(c).strip() for c in columnas]), format='%d/%m/%Y', errors='coerce')
    return {(f.year, f.month) for f in fechas.dropna()}


def generar_diferencias(precierre_file, hoja_pre, cierre_file):
    """Compara Precierre vs Cierre. Devuelve (bytes_del_excel, resumen)."""
    df_p0, avisos = leer_precierre(precierre_file, hoja_pre)
    df_c0 = leer_cierre(cierre_file)

    cols_p = _columnas_fecha(df_p0, "Precierre")
    cols_c = _columnas_fecha(df_c0, "Cierre")

    meses_p, meses_c = _meses(cols_p), _meses(cols_c)
    if meses_p and meses_c and meses_p != meses_c:
        def texto(m):
            return ', '.join(f"{MESES[mes].capitalize()} {anno}" for anno, mes in sorted(m))
        avisos.append(f"El Precierre es de {texto(meses_p)} y el Cierre de {texto(meses_c)}. ¿Son del mismo mes?")
    elif set(map(str, cols_p)) != set(map(str, cols_c)):
        avisos.append(
            "Las fechas de la cabecera no se escriben igual en ambos archivos (por ejemplo 01/10/2026 y "
            "1/10/2026). La hoja DIFERENCIA_DETALLE podría salir incorrecta."
        )

    # ---------------- PRECIERRE y CIERRE en formato largo
    df_resultado_p = _a_largo(df_p0, cols_p)
    df_resultado_c = _a_largo(df_c0, cols_c)

    df_p = df_resultado_p[['DNI2'] + BASE + ['FECHA', 'ESTADO']]
    df_c = df_resultado_c[['DNI'] + BASE + ['FECHA', 'ESTADO']]

    df_resumen_p = df_p.rename(columns={'ESTADO': 'PRECIERRE'})
    df_resumen_c = df_c.rename(columns={'ESTADO': 'CIERRE'})
    df_detalle = pd.concat([df_resumen_c, df_resumen_p], axis=0, ignore_index=True)

    # Si un archivo guarda el código de cliente como texto y el otro como número, no cruzarían
    if _tipos(df_p['COD CLIENTE SCA22']) != _tipos(df_c['COD CLIENTE SCA22']) and \
            _tipos(df_p['COD CLIENTE SCA22']) and _tipos(df_c['COD CLIENTE SCA22']):
        for df in (df_p, df_c):
            cod = df['COD CLIENTE SCA22']
            df['COD CLIENTE SCA22'] = cod.where(cod.isna(), normalizar_dni(cod))
        avisos.append("El código de cliente (COD CLIENTE SCA22) viene como texto en un archivo y como número "
                      "en el otro; se igualaron para poder cruzarlos.")

    # ---------------- RESUMEN PRECIERRE / CIERRE
    df_p1 = _resumen_estados(df_p, 'DNI2', 'p')
    df_p1['DNI'] = normalizar_dni(df_p1['DNI2'])

    df_c1 = _resumen_estados(df_c, 'DNI', 'c')
    df_c1['DNI'] = normalizar_dni(df_c1['DNI'])

    df_pc = pd.merge(df_p1, df_c1, on=['DNI', 'COD CLIENTE SCA22'], how='outer')
    df_pc_null = df_pc.copy()
    df_pc = df_pc.fillna(0)

    # ---------------- DIFERENCIAS (cierre - precierre)
    df_diferencias = df_pc.copy()
    for estado in ESTADOS:
        df_diferencias[estado] = df_diferencias[f'{estado}_c'].fillna(0) - df_diferencias[f'{estado}_p'].fillna(0)
    df_diferencias['TOTAL'] = df_diferencias[ESTADOS].sum(axis=1)

    # ---------------- DIFERENCIA DETALLE
    con_diferencia = []
    for estado in ESTADOS_CONTROL:
        df_tmp = df_diferencias[df_diferencias[estado] > 0][['DNI']].copy()
        df_tmp['ESTADO'] = estado
        con_diferencia.append(df_tmp)
    df_dif_estados = pd.concat(con_diferencia, ignore_index=True)

    df_c_aux = df_resultado_c.copy()
    df_c_aux['DNI'] = normalizar_dni(df_c_aux['DNI'])

    df_p_aux = df_resumen_p.rename(columns={'PRECIERRE': 'ESTADO'}).copy()
    df_p_aux['DNI'] = normalizar_dni(df_p_aux['DNI2'])

    df_cierre_dif = df_c_aux.merge(df_dif_estados, on=['DNI', 'ESTADO'], how='inner')

    # Quitar los que ya existen en el Precierre
    df_no_coinciden = df_cierre_dif.merge(
        df_p_aux[['DNI', 'FECHA', 'ESTADO']], on=['DNI', 'FECHA', 'ESTADO'], how='left', indicator=True
    )
    df_diferencia_detalle = df_no_coinciden[df_no_coinciden['_merge'] == 'left_only'].copy()
    df_diferencia_detalle.drop(columns=['_merge'], inplace=True)
    df_diferencia_detalle = df_diferencia_detalle.sort_values(['DNI', 'FECHA'])

    # ---------------- MES (sale de la primera fecha válida del detalle)
    df_detalle['FECHA'] = pd.to_datetime(df_detalle['FECHA'], format='%d/%m/%Y', errors='coerce')
    fechas_validas = df_detalle['FECHA'].dropna()
    if fechas_validas.empty:
        raise ValueError("No se pudo convertir ninguna fecha de la cabecera. Deben tener el formato d/m/aaaa "
                         "(ejemplo: 1/10/2026).")
    mes = int(fechas_validas.dt.month.iloc[0])
    mes_nombre = MESES[mes]
    df_detalle['FECHA'] = pd.to_datetime(df_detalle['FECHA']).dt.date
    df_detalle = df_detalle.fillna('-')

    # ---------------- NOMBRE Y CLIENTE
    df_ope = df_c[['DNI', 'APELLIDOS Y NOMBRES']].drop_duplicates().copy()
    df_ope['DNI'] = normalizar_dni(df_ope['DNI'])
    df_clie = df_c[['COD CLIENTE SCA22', 'CLIENTE']].drop_duplicates()

    df_diferencias = df_diferencias.merge(df_ope.drop_duplicates(subset=['DNI']), on='DNI', how='left')
    df_diferencias = df_diferencias.merge(
        df_clie.drop_duplicates(subset=['COD CLIENTE SCA22']), on='COD CLIENTE SCA22', how='left'
    )

    df_diferencias = df_diferencias[
        ['DNI', 'APELLIDOS Y NOMBRES', 'COD CLIENTE SCA22', 'CLIENTE']
        + [f'{e}_p' for e in ESTADOS] + ['TOTAL_p']
        + [f'{e}_c' for e in ESTADOS] + ['TOTAL_c']
        + ESTADOS + ['TOTAL']
    ]

    # ---------------- EXCEL
    ejecucion = datetime.now(PERU).strftime('%Y%m%d %H_%M_%S')
    archivo = f"{mes} DIFERENCIA DE TAREO CLIENTE {mes_nombre} {ejecucion}.xlsx"

    salida = BytesIO()
    with pd.ExcelWriter(salida, engine='openpyxl') as writer:
        df_detalle.to_excel(writer, sheet_name='DETALLE', index=False)
        df_pc_null.to_excel(writer, sheet_name='PRE_CIERRE-CIERRE CON NULL', index=False)
        df_diferencias.to_excel(writer, sheet_name='DIFERENCIAS', index=False)
        df_diferencia_detalle.to_excel(writer, sheet_name='DIFERENCIA_DETALLE', index=False)

        # Colores de la cabecera de DIFERENCIAS: precierre (E:Q), cierre (R:AD) y diferencia (AE:AQ)
        hoja = writer.sheets['DIFERENCIAS']
        for desde, hasta, color in ((5, 17, '008000'), (18, 30, 'FFA500'), (31, 43, '3631BC')):
            relleno = PatternFill('solid', start_color=color, end_color=color)
            for col in range(desde, hasta + 1):
                hoja.cell(row=1, column=col).fill = relleno

    resumen = {
        "archivo": archivo,
        "mes": mes_nombre.capitalize(),
        "personas": len(df_diferencias),
        "con_diferencia": int(df_dif_estados['DNI'].nunique()),
        "registros": len(df_diferencia_detalle),
        "avisos": avisos,
    }
    return salida.getvalue(), resumen
