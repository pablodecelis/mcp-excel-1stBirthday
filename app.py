from pathlib import Path
import json

import pandas as pd
import gradio as gr


def cargar_tabla(file_path, n_rows=5):
    """Leer tabla desde un Excel y devolver (info_dict, DataFrame).

    - No se tiene en cuenta ninguna cabecera: se lee con `header=None`.
    - Solo soporta `.xls` y `.xlsx`.

    Args:
        file_path (str): ruta al archivo (.xls, .xlsx).
        n_rows (int): filas para preview.

    Returns:
        tuple: (info_dict, pandas.DataFrame)
    """

    if not file_path:
        return ({"estado": "error", "detalle": "No se recibió file_path."}, pd.DataFrame())

    fp = str(file_path)
    try:
        if not fp.lower().endswith(('.xls', '.xlsx')):
            return ({"estado": "error", "detalle": "Formato no soportado. Use .xls o .xlsx."}, pd.DataFrame())

        df = pd.read_excel(fp, header=None)

        # Convertir preview con nombres de columnas como strings
        preview_df = df.head(int(n_rows)).copy()
        preview_df.columns = [str(col) for col in preview_df.columns]
        
        info = {
            "estado": "ok",
            "archivo": Path(fp).name,
            "n_columnas": int(df.shape[1]) if df is not None else 0,
            "n_filas": int(df.shape[0]) if df is not None else 0,
            "preview": preview_df.to_dict(orient="records"),
        }
        return (info, df)

    except Exception as exc:
        return ({"estado": "error", "detalle": f"Error leyendo archivo: {exc}"}, pd.DataFrame())


def actualizar_excel(df, file_path):
    """Guarda un DataFrame en un archivo Excel, sobrescribiendo el contenido.

    - Guarda sin índice ni cabecera para mantener la consistencia.
    - Solo soporta `.xls` y `.xlsx`.

    Args:
        df (pandas.DataFrame): DataFrame a guardar.
        file_path (str): ruta al archivo (.xls, .xlsx).

    Returns:
        dict: {"estado": "ok/error", "detalle": "..."}
    """
    if not file_path:
        return {"estado": "error", "detalle": "No se recibió file_path."}

    fp = str(file_path)
    try:
        if not fp.lower().endswith(('.xls', '.xlsx')):
            return {"estado": "error", "detalle": "Formato no soportado. Use .xls o .xlsx."}

        df.to_excel(fp, index=False, header=False)

        return {
            "estado": "ok",
            "detalle": f"Archivo '{Path(fp).name}' actualizado correctamente.",
            "n_filas": int(df.shape[0]),
            "n_columnas": int(df.shape[1])
        }

    except Exception as exc:
        return {"estado": "error", "detalle": f"Error guardando archivo: {exc}"}


def añadir_fila_excel(file_path, valores):
    """Añade una fila al final de un archivo Excel.

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        valores (list): lista con los valores de cada columna [val0, val1, val2, ...].

    Returns:
        dict: {"estado": "ok/error", "detalle": "...", "n_filas_total": X, "file_path": "ruta_modificada"}
    """
    if not valores:
        return {"estado": "error", "detalle": "No se recibieron valores para añadir."}

    # Cargar el Excel actual
    info, df = cargar_tabla(file_path, n_rows=0)

    if info["estado"] == "error":
        return info

    # Validar que la cantidad de valores coincida con las columnas
    if len(valores) != df.shape[1]:
        return {
            "estado": "error",
            "detalle": f"Se esperaban {df.shape[1]} valores, pero se recibieron {len(valores)}."
        }

    # Añadir la nueva fila al DataFrame
    df.loc[len(df)] = valores

    # Guardar el DataFrame actualizado
    resultado = actualizar_excel(df, file_path)

    if resultado["estado"] == "ok":
        resultado["n_filas_total"] = int(df.shape[0])
        resultado["detalle"] = f"Fila añadida correctamente. Total de filas: {df.shape[0]}"
        resultado["file_path"] = file_path  # Devolver la ruta del archivo modificado

    return resultado


def añadir_filas_excel(file_path, filas):
    """Añade múltiples filas al final de un archivo Excel.

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        filas (list): lista de listas, cada sublista es una fila. Ej: [["a", 1], ["b", 2]]

    Returns:
        dict: {"estado": "ok/error", "n_filas_añadidas": X, "n_filas_total": X, "file_path": "..."}
    """
    if not filas or not isinstance(filas, list):
        return {"estado": "error", "detalle": "Debe proporcionar una lista de filas."}

    info, df = cargar_tabla(file_path, n_rows=0)
    if info["estado"] == "error":
        return info

    n_cols = df.shape[1]
    filas_validas = []
    
    for i, fila in enumerate(filas):
        if not isinstance(fila, list):
            return {"estado": "error", "detalle": f"La fila {i} no es una lista válida."}
        if len(fila) != n_cols:
            return {"estado": "error", "detalle": f"Fila {i}: se esperaban {n_cols} valores, se recibieron {len(fila)}."}
        filas_validas.append(fila)

    for fila in filas_validas:
        df.loc[len(df)] = fila

    resultado = actualizar_excel(df, file_path)
    if resultado["estado"] == "ok":
        resultado["n_filas_añadidas"] = len(filas_validas)
        resultado["n_filas_total"] = int(df.shape[0])
        resultado["detalle"] = f"{len(filas_validas)} fila(s) añadida(s). Total: {df.shape[0]}"
        resultado["file_path"] = file_path

    return resultado


def fusionar_tablas_excel(file_path_base, file_path_secundario):
    """Fusiona dos tablas Excel añadiendo las filas de la segunda a la primera.

    Solo funciona si ambas tablas tienen las mismas columnas (cabecera idéntica).

    Args:
        file_path_base (str): Excel principal donde se añadirán las filas.
        file_path_secundario (str): Excel con las filas a añadir.

    Returns:
        dict: {"estado": "ok/error", "n_filas_añadidas": X, "n_filas_total": X, "file_path": "..."}
    """
    info_base, df_base = cargar_tabla(file_path_base, n_rows=0)
    if info_base["estado"] == "error":
        return {"estado": "error", "detalle": f"Error en archivo base: {info_base['detalle']}"}

    info_sec, df_sec = cargar_tabla(file_path_secundario, n_rows=0)
    if info_sec["estado"] == "error":
        return {"estado": "error", "detalle": f"Error en archivo secundario: {info_sec['detalle']}"}

    # Comparar cabeceras (fila 0)
    cabecera_base = [str(c).strip().lower() for c in df_base.iloc[0].values]
    cabecera_sec = [str(c).strip().lower() for c in df_sec.iloc[0].values]

    if cabecera_base != cabecera_sec:
        return {
            "estado": "error",
            "detalle": f"Las columnas no coinciden. Base: {list(df_base.iloc[0].values)}, Secundario: {list(df_sec.iloc[0].values)}"
        }

    # Añadir filas del secundario (sin cabecera) al base
    filas_nuevas = df_sec.iloc[1:]
    n_añadidas = len(filas_nuevas)

    if n_añadidas == 0:
        return {"estado": "ok", "detalle": "El archivo secundario no tiene filas de datos.", "n_filas_añadidas": 0}

    df_resultado = pd.concat([df_base, filas_nuevas], ignore_index=True)

    resultado = actualizar_excel(df_resultado, file_path_base)
    if resultado["estado"] == "ok":
        resultado["n_filas_añadidas"] = n_añadidas
        resultado["n_filas_total"] = int(df_resultado.shape[0])
        resultado["detalle"] = f"{n_añadidas} fila(s) fusionada(s) desde el archivo secundario. Total: {df_resultado.shape[0]}"
        resultado["file_path"] = file_path_base

    return resultado


def eliminar_fila_excel(file_path, indice):
    """Elimina una fila específica del archivo Excel por su índice.

    NOTA: La fila 0 (cabecera) está protegida y no se puede eliminar.

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        indice (int): índice de la fila a eliminar (1 = primera fila de datos, 2 = segunda, etc.).

    Returns:
        dict: {"estado": "ok/error", "detalle": "...", "n_filas_total": X, "file_path": "ruta_modificada"}
    """
    if indice is None:
        return {"estado": "error", "detalle": "No se recibió el índice de la fila."}

    # Proteger la cabecera (fila 0)
    if indice == 0:
        return {
            "estado": "error",
            "detalle": "No se puede eliminar la fila 0 (cabecera). Usa índices desde 1 en adelante."
        }

    # Cargar el Excel actual
    info, df = cargar_tabla(file_path, n_rows=0)

    if info["estado"] == "error":
        return info

    # Validar que el índice existe
    if indice < 0 or indice >= len(df):
        return {
            "estado": "error",
            "detalle": f"Índice {indice} fuera de rango. El archivo tiene {len(df)} filas (1-{len(df)-1} disponibles para eliminar)."
        }

    # Eliminar la fila
    df = df.drop(index=indice).reset_index(drop=True)

    # Guardar el DataFrame actualizado
    resultado = actualizar_excel(df, file_path)

    if resultado["estado"] == "ok":
        resultado["n_filas_total"] = int(df.shape[0])
        resultado["detalle"] = f"Fila {indice} eliminada correctamente. Total de filas: {df.shape[0]}"
        resultado["file_path"] = file_path

    return resultado


def eliminar_filas_por_condicion(file_path, condiciones):
    """Elimina todas las filas que cumplen TODAS las condiciones especificadas (AND lógico).

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        condiciones (dict): diccionario con pares {columna: valor}.
                           Ejemplo simple: {"Ciudad": "Madrid"}
                           Ejemplo múltiple: {"Ciudad": "Madrid", "Edad": "30"}

    Returns:
        dict: {"estado": "ok/error", "detalle": "...", "n_filas_eliminadas": X, "n_filas_total": X, "file_path": "ruta"}
    """
    if not condiciones or not isinstance(condiciones, dict):
        return {"estado": "error", "detalle": "No se recibieron condiciones válidas. Debe ser un diccionario."}

    # Cargar el Excel actual
    info, df = cargar_tabla(file_path, n_rows=0)

    if info["estado"] == "error":
        return info

    # Función auxiliar para comparar valores (flexible: string vs número)
    def valores_iguales(val1, val2):
        return str(val1).strip().lower() == str(val2).strip().lower()

    # Buscar todas las columnas en la cabecera
    cabecera = df.iloc[0]
    cabecera_lower = cabecera.apply(lambda x: str(x).lower())
    
    # Validar que todas las columnas existen y obtener sus índices
    columnas_idx = {}
    for nombre_columna in condiciones.keys():
        nombre_columna_lower = str(nombre_columna).lower()
        
        if nombre_columna_lower not in cabecera_lower.values:
            return {
                "estado": "error",
                "detalle": f"No se encontró la columna '{nombre_columna}' en la cabecera. Columnas disponibles: {list(cabecera.values)}"
            }
        
        columnas_idx[nombre_columna] = cabecera_lower[cabecera_lower == nombre_columna_lower].index[0]

    # Crear máscara para filas que cumplen TODAS las condiciones (AND)
    mascara = pd.Series([True] * len(df))
    for nombre_columna, valor in condiciones.items():
        columna_idx = columnas_idx[nombre_columna]
        mascara = mascara & df[columna_idx].apply(lambda x: valores_iguales(x, valor))
    
    # Proteger la cabecera: no eliminar la fila 0
    mascara.iloc[0] = False
    
    n_eliminadas = mascara.sum()

    if n_eliminadas == 0:
        condiciones_str = " AND ".join([f"{k}='{v}'" for k, v in condiciones.items()])
        return {
            "estado": "ok",
            "detalle": f"No se encontraron filas que cumplan: {condiciones_str}",
            "n_filas_eliminadas": 0,
            "n_filas_total": len(df)
        }

    # Eliminar las filas que cumplen todas las condiciones
    df = df[~mascara].reset_index(drop=True)

    # Guardar el DataFrame actualizado
    resultado = actualizar_excel(df, file_path)

    if resultado["estado"] == "ok":
        condiciones_str = " AND ".join([f"{k}='{v}'" for k, v in condiciones.items()])
        resultado["n_filas_eliminadas"] = int(n_eliminadas)
        resultado["n_filas_total"] = int(df.shape[0])
        resultado["detalle"] = f"{n_eliminadas} fila(s) eliminada(s) donde {condiciones_str}. Total de filas: {df.shape[0]}"
        resultado["file_path"] = file_path

    return resultado


def consultar_filas(file_path, condiciones=None):
    """Consulta filas que cumplen TODAS las condiciones especificadas (SELECT WHERE).

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        condiciones (dict, opcional): diccionario con pares {columna: valor}.
                                     Si es None o vacío, devuelve todas las filas.
                                     Ejemplo: {"Ciudad": "Madrid", "Edad": "30"}

    Returns:
        dict: {"estado": "ok/error", "detalle": "...", "n_filas_encontradas": X, "filas": [...]}
    """
    # Cargar el Excel actual
    info, df = cargar_tabla(file_path, n_rows=0)

    if info["estado"] == "error":
        return info

    # Función auxiliar para comparar valores (flexible: string vs número)
    def valores_iguales(val1, val2):
        return str(val1).strip().lower() == str(val2).strip().lower()

    # Si no hay condiciones, devolver todas las filas (sin cabecera)
    if not condiciones or not isinstance(condiciones, dict) or len(condiciones) == 0:
        filas_resultado = df.iloc[1:].copy()
        filas_resultado.columns = [str(col) for col in filas_resultado.columns]
        return {
            "estado": "ok",
            "detalle": f"Todas las filas devueltas (sin filtros). Total: {len(filas_resultado)}",
            "n_filas_encontradas": len(filas_resultado),
            "filas": filas_resultado.to_dict(orient="records")
        }

    # Buscar todas las columnas en la cabecera
    cabecera = df.iloc[0]
    cabecera_lower = cabecera.apply(lambda x: str(x).lower())
    
    # Validar que todas las columnas existen y obtener sus índices
    columnas_idx = {}
    for nombre_columna in condiciones.keys():
        nombre_columna_lower = str(nombre_columna).lower()
        
        if nombre_columna_lower not in cabecera_lower.values:
            return {
                "estado": "error",
                "detalle": f"No se encontró la columna '{nombre_columna}' en la cabecera. Columnas disponibles: {list(cabecera.values)}"
            }
        
        columnas_idx[nombre_columna] = cabecera_lower[cabecera_lower == nombre_columna_lower].index[0]

    # Crear máscara para filas que cumplen TODAS las condiciones (AND)
    mascara = pd.Series([True] * len(df))
    for nombre_columna, valor in condiciones.items():
        columna_idx = columnas_idx[nombre_columna]
        mascara = mascara & df[columna_idx].apply(lambda x: valores_iguales(x, valor))
    
    # Excluir la cabecera de los resultados
    mascara.iloc[0] = False
    
    filas_resultado = df[mascara].copy()
    filas_resultado.columns = [str(col) for col in filas_resultado.columns]
    n_encontradas = len(filas_resultado)

    condiciones_str = " AND ".join([f"{k}='{v}'" for k, v in condiciones.items()])
    
    return {
        "estado": "ok",
        "detalle": f"{n_encontradas} fila(s) encontrada(s) donde {condiciones_str}.",
        "n_filas_encontradas": n_encontradas,
        "filas": filas_resultado.to_dict(orient="records")
    }


def obtener_columnas(file_path):
    """Obtiene los nombres de las columnas (fila 0) de un archivo Excel.

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).

    Returns:
        dict: {"estado": "ok", "columnas": [...], "n_columnas": X}
    """
    info, df = cargar_tabla(file_path, n_rows=1)
    
    if info["estado"] == "error":
        return info
    
    cabecera = df.iloc[0]
    columnas = [str(col) for col in cabecera.values]
    
    return {
        "estado": "ok",
        "columnas": columnas,
        "n_columnas": len(columnas),
        "detalle": f"Columnas: {', '.join(columnas)}"
    }


def crear_tabla_excel(file_path, columnas):
    """Crea un nuevo archivo Excel vacío con las columnas especificadas.

    Args:
        file_path (str): nombre/ruta del archivo a crear (se añade .xlsx si no tiene extensión).
        columnas (list): lista de nombres de columnas. Ej: ["Nombre", "Email", "Edad"]

    Returns:
        dict: {"estado": "ok", "file_path": "...", "columnas": [...], "n_columnas": X}
    """
    if not columnas:
        return {"estado": "error", "detalle": "Debe especificar al menos una columna."}
    
    if not file_path:
        return {"estado": "error", "detalle": "Debe especificar el nombre del archivo."}
    
    fp = str(file_path)
    if not fp.lower().endswith(('.xls', '.xlsx')):
        fp += '.xlsx'
    
    df = pd.DataFrame([columnas])
    df.to_excel(fp, index=False, header=False)
    
    return {
        "estado": "ok",
        "detalle": f"Tabla creada con {len(columnas)} columnas: {', '.join(columnas)}",
        "file_path": fp,
        "columnas": columnas,
        "n_columnas": len(columnas)
    }


def actualizar_fila_excel(file_path, indice, valores):
    """Actualiza una fila existente reemplazando todos sus valores (UPDATE por índice).

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        indice (int): índice de la fila a actualizar (1+, la fila 0 está protegida).
        valores (list): nuevos valores para cada columna. Ej: ["Juan", "juan@mail.com", 30]

    Returns:
        dict: {"estado": "ok/error", "detalle": "...", "file_path": "..."}
    """
    if indice is None:
        return {"estado": "error", "detalle": "Debe especificar el índice de la fila."}
    
    if indice == 0:
        return {"estado": "error", "detalle": "No se puede modificar la fila 0 (cabecera)."}
    
    if not valores:
        return {"estado": "error", "detalle": "Debe especificar los nuevos valores."}
    
    info, df = cargar_tabla(file_path, n_rows=0)
    if info["estado"] == "error":
        return info
    
    if indice < 0 or indice >= len(df):
        return {"estado": "error", "detalle": f"Índice {indice} fuera de rango. Rango válido: 1-{len(df)-1}"}
    
    if len(valores) != df.shape[1]:
        return {"estado": "error", "detalle": f"Se esperaban {df.shape[1]} valores, se recibieron {len(valores)}."}
    
    df.iloc[indice] = valores
    
    resultado = actualizar_excel(df, file_path)
    if resultado["estado"] == "ok":
        resultado["detalle"] = f"Fila {indice} actualizada correctamente."
        resultado["file_path"] = file_path
    
    return resultado


def actualizar_por_condicion(file_path, condiciones, nuevos_valores):
    """Actualiza filas que cumplen TODAS las condiciones (UPDATE WHERE con AND lógico).

    Args:
        file_path (str): ruta al archivo Excel (.xls, .xlsx).
        condiciones (dict): filtro WHERE con {columna: valor}. Ej: {"Ciudad": "Madrid", "Edad": "30"}
        nuevos_valores (dict): valores SET a aplicar {columna: nuevo_valor}. Ej: {"Salario": "50000"}

    Returns:
        dict: {"estado": "ok/error", "n_filas_actualizadas": X, "file_path": "..."}
    """
    if not condiciones or not isinstance(condiciones, dict):
        return {"estado": "error", "detalle": "Debe especificar condiciones válidas (diccionario)."}
    
    if not nuevos_valores or not isinstance(nuevos_valores, dict):
        return {"estado": "error", "detalle": "Debe especificar nuevos valores válidos (diccionario)."}

    info, df = cargar_tabla(file_path, n_rows=0)
    if info["estado"] == "error":
        return info

    def valores_iguales(val1, val2):
        return str(val1).strip().lower() == str(val2).strip().lower()

    cabecera = df.iloc[0]
    cabecera_lower = cabecera.apply(lambda x: str(x).lower())

    # Validar columnas de condiciones
    columnas_cond_idx = {}
    for nombre_columna in condiciones.keys():
        nombre_lower = str(nombre_columna).lower()
        if nombre_lower not in cabecera_lower.values:
            return {
                "estado": "error",
                "detalle": f"Columna '{nombre_columna}' no existe. Disponibles: {list(cabecera.values)}"
            }
        columnas_cond_idx[nombre_columna] = cabecera_lower[cabecera_lower == nombre_lower].index[0]

    # Validar columnas de nuevos valores
    columnas_set_idx = {}
    for nombre_columna in nuevos_valores.keys():
        nombre_lower = str(nombre_columna).lower()
        if nombre_lower not in cabecera_lower.values:
            return {
                "estado": "error",
                "detalle": f"Columna '{nombre_columna}' no existe. Disponibles: {list(cabecera.values)}"
            }
        columnas_set_idx[nombre_columna] = cabecera_lower[cabecera_lower == nombre_lower].index[0]

    # Máscara: filas que cumplen TODAS las condiciones (AND)
    mascara = pd.Series([True] * len(df))
    for nombre_columna, valor in condiciones.items():
        col_idx = columnas_cond_idx[nombre_columna]
        mascara = mascara & df[col_idx].apply(lambda x: valores_iguales(x, valor))
    
    # Proteger cabecera
    mascara.iloc[0] = False
    
    n_actualizadas = mascara.sum()

    if n_actualizadas == 0:
        condiciones_str = " AND ".join([f"{k}='{v}'" for k, v in condiciones.items()])
        return {
            "estado": "ok",
            "detalle": f"No se encontraron filas donde {condiciones_str}",
            "n_filas_actualizadas": 0
        }

    # Aplicar los nuevos valores a las filas que cumplen
    for nombre_columna, nuevo_valor in nuevos_valores.items():
        col_idx = columnas_set_idx[nombre_columna]
        df.loc[mascara, col_idx] = nuevo_valor

    resultado = actualizar_excel(df, file_path)

    if resultado["estado"] == "ok":
        condiciones_str = " AND ".join([f"{k}='{v}'" for k, v in condiciones.items()])
        set_str = ", ".join([f"{k}='{v}'" for k, v in nuevos_valores.items()])
        resultado["n_filas_actualizadas"] = int(n_actualizadas)
        resultado["detalle"] = f"{n_actualizadas} fila(s) actualizada(s) donde {condiciones_str}. SET: {set_str}"
        resultado["file_path"] = file_path

    return resultado


# Funciones adaptadoras para la interfaz Gradio
def _get_file_path(archivo):
    """Obtiene la ruta del archivo, ya sea un objeto Gradio o un string."""
    if archivo is None:
        return None
    if isinstance(archivo, str):
        return archivo
    if hasattr(archivo, 'name'):
        return archivo.name
    return str(archivo)


def cargar_tabla_interfaz(archivo, n_rows):
    """Carga y previsualiza un archivo Excel (.xls, .xlsx).
    
    Args:
        archivo: Archivo Excel a cargar (subir archivo .xls o .xlsx, o ruta al archivo)
        n_rows: Número de filas a mostrar en la vista previa (default: 5)
    
    Returns:
        JSON con información del archivo (nombre, columnas, filas, preview) y vista previa del DataFrame.
        Ejemplo de uso: Subir 'datos.xlsx' con n_rows=10 para ver las primeras 10 filas.
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    return cargar_tabla(file_path, n_rows)

def añadir_fila_interfaz(archivo, valores):
    """Añade una nueva fila al final de un archivo Excel.
    
    Args:
        archivo: Archivo Excel donde añadir la fila (.xls, .xlsx, o ruta al archivo)
        valores: Lista JSON con los valores de cada columna. Ejemplo: ["Juan", "Madrid", 30]
    
    Returns:
        JSON con resultado de la operación y archivo Excel modificado para descargar.
        La cantidad de valores debe coincidir con el número de columnas del Excel.
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    # Convertir el string JSON a lista de Python
    try:
        if isinstance(valores, str):
            valores_lista = json.loads(valores)
        else:
            valores_lista = valores
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear valores JSON: {e}"}, None
    
    resultado = añadir_fila_excel(file_path, valores_lista)
    
    # Si fue exitoso, devolver el archivo modificado para descarga
    if resultado["estado"] == "ok":
        return resultado, resultado["file_path"]
    else:
        return resultado, None


def añadir_filas_interfaz(archivo, filas_json):
    """Añade múltiples filas al final de un archivo Excel.
    
    Args:
        archivo: Archivo Excel donde añadir las filas (.xls, .xlsx, o ruta al archivo)
        filas_json: Lista JSON de filas. Ej: [["Juan", 25], ["María", 30]]
    
    Returns:
        JSON con número de filas añadidas y archivo modificado para descargar.
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    try:
        if isinstance(filas_json, str):
            filas = json.loads(filas_json)
        else:
            filas = filas_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear filas JSON: {e}"}, None
    
    resultado = añadir_filas_excel(file_path, filas)
    
    if resultado["estado"] == "ok":
        return resultado, resultado["file_path"]
    return resultado, None


def fusionar_tablas_interfaz(archivo_base, archivo_secundario):
    """Fusiona dos tablas Excel añadiendo las filas de la segunda a la primera.
    
    Args:
        archivo_base: Excel principal donde se añadirán las filas (.xls, .xlsx, o ruta)
        archivo_secundario: Excel con las filas a añadir (.xls, .xlsx, o ruta)
    
    Returns:
        JSON con número de filas fusionadas y archivo base modificado para descargar.
        Solo funciona si ambas tablas tienen las mismas columnas.
    """
    file_path_base = _get_file_path(archivo_base)
    file_path_sec = _get_file_path(archivo_secundario)
    
    if file_path_base is None:
        return {"estado": "error", "detalle": "No se subió el archivo base."}, None
    if file_path_sec is None:
        return {"estado": "error", "detalle": "No se subió el archivo secundario."}, None
    
    resultado = fusionar_tablas_excel(file_path_base, file_path_sec)
    
    if resultado["estado"] == "ok" and resultado.get("n_filas_añadidas", 0) > 0:
        return resultado, resultado["file_path"]
    return resultado, None


def eliminar_fila_interfaz(archivo, indice):
    """Elimina una fila específica del Excel por su índice (número de fila).
    
    Args:
        archivo: Archivo Excel donde eliminar la fila (.xls, .xlsx, o ruta al archivo)
        indice: Número de fila a eliminar (1 = primera fila de datos, 2 = segunda, etc.). La fila 0 (cabecera) está protegida.
    
    Returns:
        JSON con resultado de la operación y archivo Excel modificado para descargar.
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    resultado = eliminar_fila_excel(file_path, int(indice))
    
    # Si fue exitoso, devolver el archivo modificado para descarga
    if resultado["estado"] == "ok":
        return resultado, resultado["file_path"]
    else:
        return resultado, None

def eliminar_por_condicion_interfaz(archivo, condiciones_json):
    """Elimina filas que cumplen condiciones específicas (DELETE WHERE con AND lógico).
    
    Args:
        archivo: Archivo Excel donde eliminar filas (.xls, .xlsx, o ruta al archivo)
        condiciones_json: Diccionario JSON con condiciones {columna: valor}.
            - Ejemplo simple: {"Ciudad": "Madrid"} elimina filas donde Ciudad=Madrid
            - Ejemplo múltiple: {"Ciudad": "Madrid", "Edad": "30"} elimina donde Ciudad=Madrid AND Edad=30
    
    Returns:
        JSON con número de filas eliminadas y archivo Excel modificado para descargar.
        Las comparaciones son case-insensitive (no distingue mayúsculas/minúsculas).
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    # Convertir JSON a diccionario
    try:
        if isinstance(condiciones_json, str):
            condiciones = json.loads(condiciones_json)
        else:
            condiciones = condiciones_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear condiciones JSON: {e}"}, None
    
    resultado = eliminar_filas_por_condicion(file_path, condiciones)
    
    # Si fue exitoso, devolver el archivo modificado para descarga
    if resultado["estado"] == "ok" and resultado.get("n_filas_eliminadas", 0) > 0:
        return resultado, resultado.get("file_path")
    else:
        return resultado, None


def consultar_filas_interfaz(archivo, condiciones_json):
    """Consulta/busca filas que cumplen condiciones específicas (SELECT WHERE con AND lógico).
    
    Args:
        archivo: Archivo Excel donde buscar (.xls, .xlsx, o ruta al archivo)
        condiciones_json: Diccionario JSON con condiciones {columna: valor}. Dejar vacío para obtener todas las filas.
            - Ejemplo: {"Ciudad": "Madrid"} devuelve filas donde Ciudad=Madrid
            - Ejemplo múltiple: {"Ciudad": "Madrid", "Edad": "30"} devuelve donde Ciudad=Madrid AND Edad=30
            - Vacío o null: devuelve todas las filas del Excel
    
    Returns:
        JSON con las filas encontradas y el número total de coincidencias.
        Las comparaciones son case-insensitive (no distingue mayúsculas/minúsculas).
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}
    
    # Convertir JSON a diccionario (puede ser vacío)
    try:
        if condiciones_json and isinstance(condiciones_json, str) and condiciones_json.strip():
            condiciones = json.loads(condiciones_json)
        else:
            condiciones = None
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear condiciones JSON: {e}"}
    
    return consultar_filas(file_path, condiciones)


def obtener_columnas_interfaz(archivo):
    """Devuelve los nombres de las columnas (cabecera) de un Excel."""
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}
    return obtener_columnas(file_path)


def crear_tabla_interfaz(nombre_archivo, columnas_json):
    """Crea un nuevo Excel con las columnas especificadas."""
    if not nombre_archivo:
        return {"estado": "error", "detalle": "Debe especificar el nombre del archivo."}, None
    
    try:
        if isinstance(columnas_json, str):
            columnas = json.loads(columnas_json)
        else:
            columnas = columnas_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear columnas JSON: {e}"}, None
    
    resultado = crear_tabla_excel(nombre_archivo, columnas)
    
    if resultado["estado"] == "ok":
        return resultado, resultado["file_path"]
    return resultado, None


def actualizar_fila_interfaz(archivo, indice, valores_json):
    """Actualiza una fila existente con nuevos valores."""
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    try:
        if isinstance(valores_json, str):
            valores = json.loads(valores_json)
        else:
            valores = valores_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear valores JSON: {e}"}, None
    
    resultado = actualizar_fila_excel(file_path, int(indice), valores)
    
    if resultado["estado"] == "ok":
        return resultado, resultado["file_path"]
    return resultado, None


def actualizar_por_condicion_interfaz(archivo, condiciones_json, nuevos_valores_json):
    """Actualiza filas que cumplen condiciones (UPDATE WHERE con AND lógico).
    
    Args:
        archivo: Archivo Excel a modificar (.xls, .xlsx, o ruta al archivo)
        condiciones_json: JSON con filtro WHERE. Ej: {"Ciudad": "Madrid", "Edad": "30"}
        nuevos_valores_json: JSON con valores SET. Ej: {"Salario": "50000", "Departamento": "IT"}
    
    Returns:
        JSON con número de filas actualizadas y archivo modificado para descargar.
    """
    file_path = _get_file_path(archivo)
    if file_path is None:
        return {"estado": "error", "detalle": "No se subió ningún archivo."}, None
    
    try:
        if isinstance(condiciones_json, str):
            condiciones = json.loads(condiciones_json)
        else:
            condiciones = condiciones_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear condiciones JSON: {e}"}, None
    
    try:
        if isinstance(nuevos_valores_json, str):
            nuevos_valores = json.loads(nuevos_valores_json)
        else:
            nuevos_valores = nuevos_valores_json
    except json.JSONDecodeError as e:
        return {"estado": "error", "detalle": f"Error al parsear nuevos valores JSON: {e}"}, None
    
    resultado = actualizar_por_condicion(file_path, condiciones, nuevos_valores)
    
    if resultado["estado"] == "ok" and resultado.get("n_filas_actualizadas", 0) > 0:
        return resultado, resultado.get("file_path")
    return resultado, None


# Crear interfaz Gradio
cargar_interface = gr.Interface(
    fn=cargar_tabla_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Number(label="Número de filas para preview", value=5)
    ],
    outputs=[
        gr.JSON(label="Información del archivo"),
        gr.Dataframe(label="Vista previa")
    ],
    title="Cargar Tabla Excel",
    description="Carga un archivo Excel (.xls o .xlsx) para visualizarlo"
)

añadir_interface = gr.Interface(
    fn=añadir_fila_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Textbox(label="Valores de la fila (lista JSON)", placeholder='["valor1", "valor2", "valor3"]')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="Añadir Fila a Excel",
    description="Añade una nueva fila al final del archivo Excel"
)

añadir_filas_interface = gr.Interface(
    fn=añadir_filas_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Textbox(label="Filas a añadir (JSON)", placeholder='[["Juan", 25, "Madrid"], ["María", 30, "Barcelona"]]')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="➕ Añadir Múltiples Filas",
    description="Añade varias filas de una vez. Formato: lista de listas [[fila1], [fila2], ...]"
)

fusionar_interface = gr.Interface(
    fn=fusionar_tablas_interfaz,
    inputs=[
        gr.Textbox(label="Ruta Excel Base", placeholder="base.xlsx"),
        gr.Textbox(label="Ruta Excel Secundario", placeholder="secundario.xlsx")
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo fusionado")
    ],
    title="🔗 Fusionar Tablas",
    description="Une dos Excel añadiendo las filas del secundario al base. Las columnas deben coincidir."
)

eliminar_interface = gr.Interface(
    fn=eliminar_fila_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Number(label="Índice de la fila a eliminar (1 = primera fila de datos)", value=1, precision=0)
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="🗑️ Eliminar Fila de Excel",
    description="Elimina una fila específica por su índice. La fila 0 (cabecera) está protegida."
)

eliminar_condicion_interface = gr.Interface(
    fn=eliminar_por_condicion_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Textbox(label="Condiciones (JSON)", placeholder='{"Ciudad": "Madrid"} o {"Ciudad": "Madrid", "Edad": "30"}')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="🗑️ Eliminar Filas por Condición (DELETE WHERE)",
    description="Elimina filas que cumplen TODAS las condiciones (AND lógico). Formato: {\"columna\": \"valor\", ...}"
)

consultar_interface = gr.Interface(
    fn=consultar_filas_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Textbox(label="Condiciones (JSON, opcional)", placeholder='{"Ciudad": "Madrid"} o vacío para todas las filas')
    ],
    outputs=[
        gr.JSON(label="Resultado")
    ],
    title="🔍 Consultar Filas (SELECT WHERE)",
    description="Consulta filas que cumplen TODAS las condiciones (AND lógico). Dejar vacío para ver todas las filas."
)

columnas_interface = gr.Interface(
    fn=obtener_columnas_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx")
    ],
    outputs=[
        gr.JSON(label="Columnas")
    ],
    title="📋 Obtener Columnas",
    description="Muestra los nombres de las columnas (cabecera) del archivo Excel."
)

crear_tabla_interface = gr.Interface(
    fn=crear_tabla_interfaz,
    inputs=[
        gr.Textbox(label="Nombre del archivo", placeholder="mi_tabla.xlsx"),
        gr.Textbox(label="Columnas (JSON)", placeholder='["Nombre", "Ciudad", "Edad"]')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo creado")
    ],
    title="🆕 Crear Tabla",
    description="Crea un nuevo archivo Excel con las columnas especificadas como cabecera."
)

actualizar_fila_interface = gr.Interface(
    fn=actualizar_fila_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Number(label="Índice de la fila a modificar", value=1, precision=0),
        gr.Textbox(label="Nuevos valores (JSON)", placeholder='["valor1", "valor2", "valor3"]')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="✏️ Actualizar Fila (UPDATE)",
    description="Modifica una fila existente reemplazando todos sus valores. La fila 0 (cabecera) está protegida."
)

actualizar_condicion_interface = gr.Interface(
    fn=actualizar_por_condicion_interfaz,
    inputs=[
        gr.Textbox(label="Ruta del archivo Excel", placeholder="empleados.xlsx"),
        gr.Textbox(label="Condiciones WHERE (JSON)", placeholder='{"Ciudad": "Madrid", "Edad": "30"}'),
        gr.Textbox(label="Nuevos valores SET (JSON)", placeholder='{"Salario": "50000", "Departamento": "IT"}')
    ],
    outputs=[
        gr.JSON(label="Resultado"),
        gr.Textbox(label="Ruta del archivo modificado")
    ],
    title="✏️ Actualizar por Condición (UPDATE WHERE)",
    description="Actualiza filas que cumplen TODAS las condiciones (AND lógico). WHERE: filtro, SET: nuevos valores."
)

actualizar_interface = gr.Interface(
    fn=actualizar_excel,
    inputs=[
        gr.Dataframe(label="DataFrame a guardar"),
        gr.Textbox(label="Ruta del archivo Excel")
    ],
    outputs=gr.JSON(label="Resultado"),
    title="Actualizar Excel",
    description="Guarda un DataFrame en un archivo Excel"
)

# Crear demo con todas las funciones
demo = gr.TabbedInterface(
    [cargar_interface, crear_tabla_interface, añadir_interface, añadir_filas_interface, fusionar_interface, actualizar_fila_interface, actualizar_condicion_interface, eliminar_interface, eliminar_condicion_interface, consultar_interface, columnas_interface, actualizar_interface],
    ["📂 Cargar", "🆕 Crear", "➕ Añadir", "➕ Añadir Varias", "🔗 Fusionar", "✏️ UPDATE", "✏️ UPDATE WHERE", "🗑️ Eliminar", "🗑️ DELETE", "🔍 SELECT", "📋 Columnas", "💾 Guardar"]
)

if __name__ == "__main__":
    demo.launch(mcp_server=True)