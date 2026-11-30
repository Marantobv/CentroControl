from datetime import datetime
from io import BytesIO

import numpy as np
import pandas as pd

from logica.validar_siol import buscar_hoja, leer_siol


def limpiar_valor(x):
    """Convierte valores numéricos a string sin decimales, ignora NaN e infinitos."""
    if pd.isnull(x):
        return np.nan
    try:
        val = float(x)
        if np.isinf(val):
            return np.nan
        return str(int(val))
    except (ValueError, TypeError):
        # Si no se puede convertir a número, devolver como texto limpio
        return str(x).strip()


def leer_planificado(archivo):
    """Valida el Excel Consolidado y lo devuelve como DataFrame."""
    try:
        libro = pd.ExcelFile(archivo, engine='openpyxl')
    except Exception:
        raise ValueError("Consolidado: no se pudo abrir el archivo. Debe ser un .xlsx válido y sin contraseña.")

    hoja = buscar_hoja(libro.sheet_names, 'Consolidado')
    if hoja is None:
        raise ValueError(
            f"Consolidado: falta la hoja 'Consolidado'. Hojas encontradas: {', '.join(libro.sheet_names)}. "
            "¿Subiste el archivo correcto?"
        )

    obligatorias = ['CENTRO DE COSTO', 'CLIENTE', 'APELLIDOS Y NOMBRES', 'DNI', 'HRS_SER']

    # La cabecera empieza donde la columna A (filas 1 a 3) dice "ASISTENTE"
    inicio = libro.parse(hoja, header=None, nrows=3)
    fila_cabecera = None
    for i in range(len(inicio)):
        if str(inicio.iat[i, 0]).strip().upper() == 'ASISTENTE':
            fila_cabecera = i + 1
            break
    if fila_cabecera is None:
        raise ValueError("Consolidado: no se encontró 'ASISTENTE' en las celdas A1, A2 ni A3.")

    df = libro.parse(hoja, skiprows=fila_cabecera - 1)
    # Títulos en mayúsculas y sin espacios (las columnas que son fechas no se tocan)
    df.columns = [c.strip().upper() if isinstance(c, str) else c for c in df.columns]

    faltan = [c for c in obligatorias if c not in df.columns]
    if faltan:
        raise ValueError(f"Consolidado: faltan estas columnas en la fila 3: {', '.join(faltan)}.")
    repetidas = [c for c in obligatorias if list(df.columns).count(c) > 1]
    if repetidas:
        raise ValueError(f"Consolidado: estas columnas están repetidas: {', '.join(repetidas)}.")

    hay_fechas = any(
        isinstance(c, datetime)
        or (isinstance(c, str) and pd.notna(pd.to_datetime(c, format='%d/%m/%Y', errors='coerce')))
        for c in df.columns
    )
    if not hay_fechas:
        raise ValueError("Consolidado: no hay columnas de fechas en la cabecera (ejemplo válido: 01/10/2026).")

    df = df.dropna(how='all')
    if df.empty or df['DNI'].isna().all():
        raise ValueError("Consolidado: no hay registros con DNI debajo de la cabecera.")
    return df


def generar_reporte(planificado_file, siol_file):
    """Recibe los dos Excel (ruta o archivo subido) y devuelve el reporte en bytes."""
    df_planificado = leer_planificado(planificado_file)
    df_parteDiario = leer_siol(siol_file)

    df_planificado.dropna(how='all', inplace=True)
    df_parteDiario.dropna(how='all', inplace=True)

    df_parteDiario['FECHA'] = pd.to_datetime(df_parteDiario['FECHA'], format='%Y-%d-%b')
    # Quitar el ".0" de CECO y DNI
    for col in ['CECO', 'DNI']:
        df_parteDiario[col] = df_parteDiario[col].astype(str).str.split('.').str[0]

    df_planificado['CENTRO DE COSTO'] = df_planificado['CENTRO DE COSTO'].fillna(0).apply(limpiar_valor)
    df_planificado['DNI'] = df_planificado['DNI'].apply(limpiar_valor)

    # Detectar columnas que contienen fechas
    columnas_fecha = []

    for columna in df_planificado.columns:

        # Si la columna ya es datetime
        if isinstance(columna, (datetime, pd.Timestamp)):
            columnas_fecha.append(columna)

        # Si la columna viene como texto con formato d/m/yyyy
        elif isinstance(columna, str):
            try:
                fecha_columna = pd.to_datetime(
                    columna,
                    format='%d/%m/%Y'
                )

                columnas_fecha.append(columna)

            except (ValueError, TypeError):
                pass


    # Realizar melt
    df_planif_reg = pd.melt(
        df_planificado,
        id_vars=[
            col for col in df_planificado.columns
            if col not in columnas_fecha
        ],
        value_vars=columnas_fecha,
        var_name='Fecha',
        value_name='Estado'
    )

    # Asegurar que la columna Fecha sea datetime
    df_planif_reg['Fecha'] = pd.to_datetime(
        df_planif_reg['Fecha'],
        dayfirst=True
    )

    df_planif_reg.rename(columns={
        'CENTRO DE COSTO':'centro_costo',
        'CLIENTE':'cliente',
        'APELLIDOS Y NOMBRES':'nombres_operario',
        'Fecha':'fecha',
        'Estado':'estado_plan',
        'DNI':'dni',
        'HRS_SER':'hrs_serv'
    }, inplace=True)



    df_planif_cruce = df_planif_reg[['centro_costo','cliente','nombres_operario','dni','hrs_serv','fecha','estado_plan']]

    df_parteDiario.rename(columns={
        'CECO':'centro_costo',
        'CLIENTE':'cliente',
        'APELLIDOS Y NOMBRES':'nombres_operario',
        'FECHA':'fecha',
        'STATUS':'estado_siol',
        'DNI':'dni'
    }, inplace=True)


    df_parteDiario = df_parteDiario[df_parteDiario['estado_siol'].notna()]
    df_parteDiario_cruce =df_parteDiario[['centro_costo','dni','fecha','estado_siol']]

    df_parteDiario_cruce_2 = df_parteDiario[
        ['centro_costo', 'dni', 'fecha', 'estado_siol']
    ].copy()

    df_parteDiario_cruce_2.rename(columns={
        'centro_costo': 'centro_costo_siol',
        'estado_siol': 'estado_siol_2'
    }, inplace=True)

    df = pd.merge(df_planif_cruce,df_parteDiario_cruce, on=['centro_costo','dni','fecha'],how='left')
    df = pd.merge(df,df_parteDiario_cruce_2, on=['dni','fecha'],how='left')

    ##Mientras estado_siol no sea nulo reemplazar su valor en estado_plan
    df.loc[df['estado_siol'].notnull(), 'estado_plan'] = df['estado_siol']
    df.loc[df['estado_siol'].notnull(), 'hrs_serv'] = 8.0

    ##Para los que son 90109200 y 90209200 reemplaza ceco y estadio_siol siempre y cuando no sea nulo
    df.loc[
        (df['centro_costo'].isin(['90109200','90209200'])) & 
        (df['estado_siol_2'].notnull()), 'hrs_serv'] = 8.0
    df.loc[
        (df['centro_costo'].isin(['90109200','90209200'])) & 
        (df['estado_siol_2'].notnull()), 'estado_plan'] = df['estado_siol_2']
    df.loc[
        (df['centro_costo'].isin(['90109200','90209200'])) & 
        (df['estado_siol_2'].notnull()), 'centro_costo'] = df['centro_costo_siol']

    df[['centro_costo','hrs_serv','dni','fecha','estado_plan']]

    df_restante = pd.merge(df_parteDiario_cruce,df_planif_cruce, on=['centro_costo','dni','fecha'],how='left')
    df_restante['hrs_serv'] = 8.0


    df_restante = df_restante[(df_restante['cliente'].isnull())]
    df_restante = df_restante[['centro_costo','dni','fecha','hrs_serv','estado_siol']]
    df_restante.rename(columns={'estado_siol':'estado'}, inplace=True)


    df = df[['centro_costo','dni','fecha','hrs_serv','estado_plan']]
    df.rename(columns={'estado_plan':'estado'}, inplace=True)

    df_final = pd.concat([df, df_restante])
    df_final = df_final.drop_duplicates()

    df_final['suma'] = 0

    # Cambio o agregación del 12-07-2024
    df_final.loc[df_final['estado'].isin(['A', 'AI', 'AP']), 'suma'] = 1

    # Un HRS_SER con texto (ej. "LUN a SAB") arruina el cálculo de horas
    con_texto = df_final[df_final['hrs_serv'].apply(lambda x: isinstance(x, str))]
    if not con_texto.empty:
        dnis = ', '.join(con_texto['dni'].astype(str).unique()[:10])
        valores = ', '.join(con_texto['hrs_serv'].unique()[:5])
        raise ValueError(f"HRS_SER tiene texto ({valores}) en los DNI: {dnis}. Corrígelo en el Planificado.")

    # Calcular horas
    df_final['horas_p'] = df_final['suma'] * df_final['hrs_serv']

    # Agrupar horas por DNI
    df_agrupado_horas = df_final.groupby(['dni'])['horas_p'].sum().reset_index()

    df_agrupado_horas = df_agrupado_horas.rename(
        columns={'horas_p': 'horas_total'}
    )

    df_suma1 = df_final.groupby(['centro_costo', 'dni'])['horas_p'].sum().reset_index()
    df_suma1 = df_suma1.sort_values(by=['dni', 'horas_p'])

    df_suma2 = df_suma1.merge(df_agrupado_horas[['dni', 'horas_total']], left_on='dni', right_on='dni', how='left')



    def calcular_distribucion(row):
        if row['horas_total'] == 0 and row['horas_p'] == 0:
            return 1  # Caso especial: ambas horas_p y horas_total son 0
        elif row['horas_total'] == 0:
            return 1 #float('inf')  # Evitar la división por 0, devolver infinito
        else:
            return row['horas_p'] / row['horas_total']

    # Aplicar la función a cada fila para calcular la columna 'Distribucion'
    df_suma2['Distribucion'] = df_suma2.apply(calcular_distribucion, axis=1)

    df_suma2['Distribucion'] = df_suma2['Distribucion'].round(2)

    # Sumar las distribuciones por cada dni
    suma_distribuciones_dni = df_suma2.groupby('dni')['Distribucion'].sum()

    # Calcular la diferencia con 1 y ajustar las distribuciones
    for dni, suma_distribucion in suma_distribuciones_dni.items():
        diferencia = suma_distribucion - 1

        # Si la suma de las distribuciones es mayor a 1, ajustar distribuciones
        if diferencia > 0:
            # Obtener el índice de la distribución máxima
            idx_max = df_suma2[df_suma2['dni'] == dni]['Distribucion'].idxmax()
            # Restar la diferencia al valor máximo
            df_suma2.loc[idx_max, 'Distribucion'] -= diferencia
        # Si la suma de las distribuciones es menor a 1, ajustar distribuciones
        elif diferencia < 0:
            # Obtener el índice de la distribución máxima
            idx_max = df_suma2[df_suma2['dni'] == dni]['Distribucion'].idxmax()
            # Sumar la diferencia al valor máximo
            df_suma2.loc[idx_max, 'Distribucion'] -= diferencia

    # Establecer Distribucion como 1 si horas_total es 0
    df_suma2.loc[df_suma2['horas_total'] == 0, 'Distribucion'] = 1

    # Crear una columna de validación que muestre la suma de las distribuciones por dni
    df_suma2['Validacion'] = df_suma2.groupby('dni')['Distribucion'].transform('sum')

    # Realiza el left join con df_cliente_unico
    # df_merged = df_suma2.merge(df_cliente_unico, on='centro_costo', how='left')

    # Realiza el left join con df_operario_unico
    # df_merged = df_merged.merge(df_operario_unico[['dni', 'nombres_operario']], on='dni', how='left')


    # Aplicar ceco grande

    df_suma2['CeCoGrande'] = df_suma2['centro_costo'].apply(lambda x: '0111' + x[:4] + x)

    # HorasxCeCo
    # Agrupar por centro de costo y sumar la columna suma
    df_cantidadxceco = df_final.groupby('centro_costo')['suma'].sum().reset_index()

    # Renombrar la columna suma como CantidadAsistencias
    df_cantidadxceco = df_cantidadxceco.rename(columns={'suma': 'CantidadAsistencias'})

    df_cantidadxceco['CeCoGrande'] = df_cantidadxceco['centro_costo'].apply(lambda x: '0111' + x[:4] + x)





    # Suponiendo que df_1 es tu DataFrame
    df_ope = df_planificado[['DNI', 'APELLIDOS Y NOMBRES']].drop_duplicates()
    df_ope.rename(columns={'DNI':'dni','APELLIDOS Y NOMBRES':'nombres_operario'},inplace=True)
    # df_filtrado ahora contendrá solo las columnas DNI y APELLIDOS Y NOMBRES sin duplicados
    df_cli = df_planificado[['CENTRO DE COSTO', 'CLIENTE']].drop_duplicates()
    df_cli.rename(columns={'CENTRO DE COSTO':'centro_costo','CLIENTE':'cliente'},inplace=True)



    # df_final

    df_final2 = df_final.merge(df_ope.drop_duplicates(subset=['dni']), on='dni', how='left')
    df_final2 = df_final2.merge(df_cli.drop_duplicates(subset=['centro_costo']), on='centro_costo', how='left')

    columnas_df_final2 = ['centro_costo', 'cliente', 'dni','nombres_operario','fecha','hrs_serv','estado','suma','horas_p']  # Por ejemplo, este es el orden deseado de las columnas

    df_final2 = df_final2[columnas_df_final2]

    # df_cantidadxceco

    df_cantidadxceco2 = df_cantidadxceco.merge(df_cli.drop_duplicates(subset=['centro_costo']), on='centro_costo', how='left')

    columnas_df_cantidadxceco2 = ['centro_costo', 'cliente', 'CantidadAsistencias','CeCoGrande']  # Por ejemplo, este es el orden deseado de las columnas

    df_cantidadxceco2 = df_cantidadxceco2[columnas_df_cantidadxceco2]

    # df_sum2
    df_suma22 = df_suma2.merge(df_ope.drop_duplicates(subset=['dni']), on='dni', how='left')
    df_suma22 = df_suma22.merge(df_cli.drop_duplicates(subset=['centro_costo']), on='centro_costo', how='left')

    df_suma22.rename(columns={'horas_p':'Horas'},inplace=True)

    columnas_df_suma22 = ['centro_costo','CeCoGrande' ,'cliente', 'dni','nombres_operario','Horas','horas_total','Distribucion','Validacion']  # Por ejemplo, este es el orden deseado de las columnas

    df_suma22 = df_suma22[columnas_df_suma22]


    salida = BytesIO()
    with pd.ExcelWriter(salida, engine='openpyxl') as writer:
        df_final2.to_excel(writer, sheet_name='BASE', index=False)
        df_cantidadxceco2.to_excel(writer, sheet_name='OPERARIOS X CLIENTE', index=False)
        df_suma22.to_excel(writer, sheet_name='OPERARIOS X CECO', index=False)
    return salida.getvalue()