from fastapi import FastAPI
from pydantic import BaseModel
from typing import Optional, Any
from openpyxl import load_workbook
import os


app = FastAPI(title="Asistente IA - Excel")


# ============================================================
# CONFIGURACIÓN
# ============================================================

CARPETA_DOCUMENTOS = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "documentos"
)
ARCHIVO_EXCEL = os.path.join(
    os.path.dirname(__file__),
    "documentos",
    "PLANTILLA CONSULTA TARIFAS (1).xlsx"
)

# ============================================================
# MODELOS
# ============================================================


class Accion(BaseModel):

    accion: Optional[str] = None

    archivo: Optional[str] = None
    hoja: Optional[str] = None

    entidad: Optional[str] = None

    campo: Optional[str] = None
    contexto: Optional[str] = None

    nuevo_valor: Optional[Any] = None

    hotel: Optional[str] = None
    columna: Optional[str] = None
    periodo: Optional[str] = None
    valor: Optional[Any] = None

    buscar: Optional[str] = None
    reemplazar: Optional[str] = None

class ConsultaTarifa(BaseModel):
    empresa: str
    hotel: str
    tipo_habitacion: str
    periodo: str




# ============================================================
# FUNCIONES AUXILIARES
# ============================================================


def normalizar(texto):
    if texto is None:
        return ""

    return str(texto).strip().upper()


def obtener_ruta(archivo: str):
    if not archivo:
        return None

    return os.path.join(CARPETA_DOCUMENTOS, archivo)


def normalizar_texto(valor):

    if valor is None:
        return ""

    return str(valor).strip().upper()


def encontrar_hotel(hoja, hotel_buscado):

    if not hotel_buscado:
        return None

    hotel_buscado = normalizar_texto(hotel_buscado)

    # En nuestro Excel HOTEL está en la columna B
    for fila in range(1, hoja.max_row + 1):

        valor = hoja.cell(
            row=fila,
            column=2
        ).value

        if valor is None:
            continue

        if normalizar_texto(valor) == hotel_buscado:
            return fila

    return None


# ============================================================
# ANALIZAR ENCABEZADOS
# ============================================================

def detectar_estructura(hoja):

    estructura = []

    for fila in range(1, min(hoja.max_row, 10) + 1):

        datos_fila = []

        for columna in range(1, hoja.max_column + 1):

            valor = hoja.cell(
                row=fila,
                column=columna
            ).value

            if valor is not None:

                datos_fila.append({
                    "columna": hoja.cell(
                        row=fila,
                        column=columna
                    ).column_letter,

                    "valor": str(valor).strip()
                })

        if datos_fila:
            estructura.append({
                "fila": fila,
                "datos": datos_fila
            })

    return estructura


# ============================================================
# DETECTAR CAMPOS DE LA TABLA ABB
# ============================================================

def obtener_mapa_campos(hoja):

    """
    Para la estructura actual:

    B = HOTEL

    C = SGL Lunes-Viernes
    D = DBL Lunes-Viernes

    E = SGL Fin de Semana
    F = DBL Fin de Semana

    G = Seguro Hotelero
    H = Habitación / Observaciones
    """

    mapa = {

        "hotel": {
            "columna": "B",
            "nombre": "HOTEL"
        },

        "lunes_viernes_sgl": {
            "columna": "C",
            "nombre": "SGL",
            "periodo": "LUNES - VIERNES"
        },

        "lunes_viernes_dbl": {
            "columna": "D",
            "nombre": "DBL",
            "periodo": "LUNES - VIERNES"
        },

        "fin_semana_sgl": {
            "columna": "E",
            "nombre": "SGL",
            "periodo": "FIN DE SEMANA"
        },

        "fin_semana_dbl": {
            "columna": "F",
            "nombre": "DBL",
            "periodo": "FIN DE SEMANA"
        },

        "seguro": {
            "columna": "G",
            "nombre": "SEGURO HOTELERO"
        },

        "habitacion_observaciones": {
            "columna": "H",
            "nombre": "HABITACIÓN ESTANDAR / OBSERVACIONES"
        }
    }

    return mapa


# ============================================================
# OBTENER VALOR DE UN CAMPO
# ============================================================

def obtener_campo(
    hoja,
    fila,
    campo,
    periodo=None
):

    campo = normalizar_texto(campo)

    if periodo:
        periodo = normalizar_texto(periodo)

    mapa = obtener_mapa_campos(hoja)

    # SGL
    if campo == "SGL":

        if periodo in [
            "L-V",
            "LUNES-VIERNES",
            "LUNES - VIERNES",
            "LUNES A VIERNES"
        ]:

            columna = "C"

        elif periodo in [
            "FIN DE SEMANA",
            "FIN DE SEMANA "
        ]:

            columna = "E"

        else:

            return {
                "estado": False,
                "mensaje": "Debes indicar el periodo: L-V o FIN DE SEMANA."
            }

    # DBL
    elif campo == "DBL":

        if periodo in [
            "L-V",
            "LUNES-VIERNES",
            "LUNES - VIERNES",
            "LUNES A VIERNES"
        ]:

            columna = "D"

        elif periodo in [
            "FIN DE SEMANA",
            "FIN DE SEMANA "
        ]:

            columna = "F"

        else:

            return {
                "estado": False,
                "mensaje": "Debes indicar el periodo: L-V o FIN DE SEMANA."
            }

    elif campo in [
        "SEGURO",
        "SEGURO HOTELERO"
    ]:

        columna = "G"

    elif campo in [
        "HABITACION",
        "HABITACIÓN",
        "HABITACION ESTANDAR",
        "HABITACIÓN ESTANDAR",
        "OBSERVACIONES"
    ]:

        columna = "H"

    else:

        return {
            "estado": False,
            "mensaje": f"No conozco el campo '{campo}'."
        }

    valor = hoja[f"{columna}{fila}"].value

    return {
        "estado": True,
        "campo": campo,
        "columna_excel": columna,
        "fila_excel": fila,
        "celda": f"{columna}{fila}",
        "valor": valor
    }


# ============================================================
# LISTAR HOJAS
# ============================================================

@app.post("/listar-hojas")
def listar_hojas(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        read_only=True,
        data_only=True
    )

    return {
        "estado": True,
        "archivo": datos.archivo,
        "cantidad_hojas": len(libro.sheetnames),
        "hojas": libro.sheetnames
    }


# ============================================================
# ANALIZAR HOJA
# ============================================================

@app.post("/analizar-hoja")
def analizar_hoja(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        data_only=True
    )

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe.",
            "hojas_disponibles": libro.sheetnames
        }

    hoja = libro[datos.hoja]

    estructura = detectar_estructura(hoja)

    return {
        "estado": True,
        "archivo": datos.archivo,
        "hoja": datos.hoja,
        "filas_detectadas": hoja.max_row,
        "columnas_detectadas": hoja.max_column,
        "estructura": estructura
    }


# ============================================================
# OBTENER TODOS LOS HOTELES
# ============================================================

@app.post("/listar-hoteles")
def listar_hoteles(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        data_only=True
    )

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe."
        }

    hoja = libro[datos.hoja]

    hoteles = []

    for fila in range(1, hoja.max_row + 1):

        nombre = hoja[f"B{fila}"].value

        if nombre is None:
            continue

        nombre = str(nombre).strip()

        if not nombre:
            continue

        # Ignorar encabezados
        if normalizar_texto(nombre) in [
            "HOTEL",
            "ABB COLOMBIA LTDA"
        ]:
            continue

        hoteles.append({
            "fila_excel": fila,
            "hotel": nombre
        })

    return {
        "estado": True,
        "hoja": datos.hoja,
        "cantidad_hoteles": len(hoteles),
        "hoteles": hoteles
    }


# ============================================================
# BUSCAR INFORMACIÓN
# ============================================================

@app.post("/buscar-dato")
def buscar_dato(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        data_only=True
    )

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe.",
            "hojas_disponibles": libro.sheetnames
        }

    hoja = libro[datos.hoja]

    fila = encontrar_hotel(
        hoja,
        datos.hotel
    )

    if fila is None:

        return {
            "estado": False,
            "mensaje": f"No se encontró el hotel '{datos.hotel}'."
        }

    resultado = obtener_campo(
        hoja,
        fila,
        datos.columna,
        datos.periodo
    )

    if not resultado["estado"]:
        return resultado

    return {
        "estado": True,
        "archivo": datos.archivo,
        "hoja": datos.hoja,
        "hotel": hoja[f"B{fila}"].value,
        "resultado": resultado
    }


# ============================================================
# OBTENER INFORMACIÓN COMPLETA DE UN HOTEL
# ============================================================

@app.post("/informacion-hotel")
def informacion_hotel(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        data_only=True
    )

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe."
        }

    hoja = libro[datos.hoja]

    fila = encontrar_hotel(
        hoja,
        datos.hotel
    )

    if fila is None:

        return {
            "estado": False,
            "mensaje": f"No se encontró el hotel '{datos.hotel}'."
        }

    return {
        "estado": True,

        "archivo": datos.archivo,

        "hoja": datos.hoja,

        "fila_excel": fila,

        "hotel": hoja[f"B{fila}"].value,

        "tarifas": {

            "lunes_viernes": {

                "SGL": hoja[f"C{fila}"].value,

                "DBL": hoja[f"D{fila}"].value
            },

            "fin_semana": {

                "SGL": hoja[f"E{fila}"].value,

                "DBL": hoja[f"F{fila}"].value
            }
        },

        "seguro_hotelero": hoja[f"G{fila}"].value,

        "habitacion_observaciones": hoja[f"H{fila}"].value
    }


# ============================================================
# MODIFICAR UN SOLO CAMPO
# ============================================================

@app.post("/modificar-dato")
def modificar_dato(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(ruta)

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe."
        }

    hoja = libro[datos.hoja]

    fila = encontrar_hotel(
        hoja,
        datos.hotel
    )

    if fila is None:

        return {
            "estado": False,
            "mensaje": f"No se encontró el hotel '{datos.hotel}'."
        }

    resultado = obtener_campo(
        hoja,
        fila,
        datos.columna,
        datos.periodo
    )

    if not resultado["estado"]:
        return resultado

    columna = resultado["columna_excel"]

    celda = hoja[f"{columna}{fila}"]

    valor_anterior = celda.value

    # ========================================================
    # MODIFICAR SOLAMENTE ESA CELDA
    # ========================================================

    celda.value = datos.valor

    libro.save(ruta)

    return {

        "estado": True,

        "mensaje": "Campo actualizado correctamente.",

        "archivo": datos.archivo,

        "hoja": datos.hoja,

        "hotel": datos.hotel,

        "campo": datos.columna,

        "periodo": datos.periodo,

        "celda_modificada": f"{columna}{fila}",

        "valor_anterior": valor_anterior,

        "valor_nuevo": datos.valor
    }


# ============================================================
# ENDPOINT ANTIGUO / COMPATIBILIDAD
# ============================================================

@app.post("/ejecutar")
def ejecutar(datos: Accion):

    if datos.accion == "editar_excel":

        return modificar_dato(datos)

    if datos.accion == "consultar":

        return buscar_dato(datos)

    if datos.accion == "informacion_hotel":

        return informacion_hotel(datos)

    if datos.accion == "listar_hojas":

        return listar_hojas(datos)

    if datos.accion == "listar_hoteles":

        return listar_hoteles(datos)

    return {
        "estado": False,
        "mensaje": f"Acción '{datos.accion}' no soportada."
    }


# ============================================================
# INSPECCIONAR EXCEL
# ============================================================

@app.post("/inspeccionar-excel")
def inspeccionar_excel(datos: Accion):

    ruta = obtener_ruta(datos.archivo)

    if not ruta or not os.path.exists(ruta):

        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(
        ruta,
        data_only=False
    )

    if datos.hoja not in libro.sheetnames:

        return {
            "estado": False,
            "mensaje": "La hoja no existe."
        }

    hoja = libro[datos.hoja]

    filas = []

    for fila in hoja.iter_rows(
        min_row=1,
        max_row=10,
        values_only=True
    ):

        filas.append(list(fila))

    return {
        "estado": True,
        "hoja": datos.hoja,
        "filas": filas
    }

def editar_excel_inteligente(datos: Accion):

    if not datos.archivo:
        return {
            "estado": False,
            "mensaje": "No se especificó el archivo."
        }

    if not datos.hoja:
        return {
            "estado": False,
            "mensaje": "No se especificó la hoja."
        }

    if not datos.entidad:
        return {
            "estado": False,
            "mensaje": "No se especificó la entidad."
        }

    if not datos.campo:
        return {
            "estado": False,
            "mensaje": "No se especificó el campo que se desea modificar."
        }

    ruta = os.path.join(CARPETA_DOCUMENTOS, datos.archivo)

    if not os.path.exists(ruta):
        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(ruta)

    if datos.hoja not in libro.sheetnames:
        return {
            "estado": False,
            "mensaje": f"La hoja '{datos.hoja}' no existe."
        }

    hoja = libro[datos.hoja]

    # ------------------------------------------------
    # BUSCAR LA ENTIDAD
    # ------------------------------------------------

    entidad_buscada = str(datos.entidad).strip().upper()

    fila_entidad = None
    columna_entidad = None

    for fila in hoja.iter_rows():

        for celda in fila:

            if celda.value is None:
                continue

            valor = str(celda.value).strip().upper()

            if valor == entidad_buscada:

                fila_entidad = celda.row
                columna_entidad = celda.column

                break

        if fila_entidad:
            break

    if fila_entidad is None:

        return {
            "estado": False,
            "mensaje": f"No se encontró '{datos.entidad}' en la hoja."
        }

    # ------------------------------------------------
    # BUSCAR EL CAMPO
    # ------------------------------------------------

    campo_buscado = str(datos.campo).strip().upper()

    candidatos = []

    # Buscamos el campo alrededor de la fila de la entidad
    # y también en las filas superiores.

    inicio = max(1, fila_entidad - 10)

    for fila in range(inicio, fila_entidad + 1):

        for columna in range(1, hoja.max_column + 1):

            celda = hoja.cell(
                row=fila,
                column=columna
            )

            if celda.value is None:
                continue

            valor = str(celda.value).strip().upper()

            if valor == campo_buscado:

                candidatos.append({
                    "fila": fila,
                    "columna": columna
                })

    # ------------------------------------------------
    # SI NO ENCUENTRA EL CAMPO
    # ------------------------------------------------

    if not candidatos:

        return {
            "estado": False,
            "mensaje": f"No se encontró el campo '{datos.campo}'.",
            "entidad": datos.entidad,
            "fila_entidad": fila_entidad
        }

    # ------------------------------------------------
    # SI HAY CONTEXTO
    # ------------------------------------------------

    candidato_final = None

    if datos.contexto:

        contexto_buscado = str(
            datos.contexto
        ).strip().upper()

        for candidato in candidatos:

            for fila in range(
                candidato["fila"] - 2,
                candidato["fila"] + 1
            ):

                if fila < 1:
                    continue

                for columna in range(
                    max(1, candidato["columna"] - 3),
                    min(
                        hoja.max_column,
                        candidato["columna"] + 3
                    ) + 1
                ):

                    valor = hoja.cell(
                        row=fila,
                        column=columna
                    ).value

                    if valor is None:
                        continue

                    texto = str(valor).strip().upper()

                    if contexto_buscado in texto:

                        candidato_final = candidato
                        break

                if candidato_final:
                    break

            if candidato_final:
                break

    # ------------------------------------------------
    # SI NO HAY CONTEXTO
    # ------------------------------------------------

    if candidato_final is None:

        if len(candidatos) == 1:

            candidato_final = candidatos[0]

        else:

            return {
                "estado": False,
                "mensaje": "Se encontraron varios campos posibles y se necesita más contexto.",
                "candidatos": candidatos
            }

    # ------------------------------------------------
    # DETERMINAR CELDA
    # ------------------------------------------------

    fila_campo = candidato_final["fila"]
    columna_campo = candidato_final["columna"]

    # ------------------------------------------------
    # BUSCAR LA FILA DE LA ENTIDAD
    # ------------------------------------------------

    celda_objetivo = None

    for columna in range(
        max(1, columna_entidad),
        hoja.max_column + 1
    ):

        celda = hoja.cell(
            row=fila_entidad,
            column=columna
        )

        if celda.value == datos.nuevo_valor:
            celda_objetivo = celda
            break

    # ------------------------------------------------
    # CASO ESPECIAL PARA TABLAS DE TARIFAS
    # ------------------------------------------------

    if datos.contexto:

        contexto_buscado = str(
            datos.contexto
        ).strip().upper()

        fila_contexto = None

        for fila in range(
            max(1, fila_entidad - 5),
            fila_entidad + 1
        ):

            for columna in range(
                1,
                hoja.max_column + 1
            ):

                valor = hoja.cell(
                    row=fila,
                    column=columna
                ).value

                if valor is None:
                    continue

                texto = str(valor).strip().upper()

                if contexto_buscado in texto:

                    fila_contexto = fila
                    break

            if fila_contexto:
                break

        # Para el primer prototipo,
        # buscamos el campo en las filas de encabezado.

        if fila_contexto:

            for columna in range(
                1,
                hoja.max_column + 1
            ):

                valor = hoja.cell(
                    row=fila_campo,
                    column=columna
                ).value

                if valor is None:
                    continue

                if str(valor).strip().upper() == campo_buscado:

                    columna_campo = columna
                    break

    # ------------------------------------------------
    # MODIFICAR CELDA
    # ------------------------------------------------

    celda = hoja.cell(
        row=fila_entidad,
        column=columna_campo
    )

    valor_anterior = celda.value

    celda.value = datos.nuevo_valor

    libro.save(ruta)

    return {
        "estado": True,
        "mensaje": "Campo actualizado correctamente.",
        "archivo": datos.archivo,
        "hoja": datos.hoja,
        "entidad": datos.entidad,
        "fila": fila_entidad,
        "campo": datos.campo,
        "contexto": datos.contexto,
        "celda": celda.coordinate,
        "valor_anterior": valor_anterior,
        "valor_nuevo": datos.nuevo_valor

        
    }
def construir_mapa_estructura(datos: Accion):

    if not datos.archivo:
        return {
            "estado": False,
            "mensaje": "No se especificó el archivo."
        }

    if not datos.hoja:
        return {
            "estado": False,
            "mensaje": "No se especificó la hoja."
        }

    ruta = os.path.join(CARPETA_DOCUMENTOS, datos.archivo)

    if not os.path.exists(ruta):
        return {
            "estado": False,
            "mensaje": "No existe el archivo."
        }

    libro = load_workbook(ruta, data_only=True)

    if datos.hoja not in libro.sheetnames:
        return {
            "estado": False,
            "mensaje": f"La hoja '{datos.hoja}' no existe."
        }

    hoja = libro[datos.hoja]

    # -----------------------------------------
    # 1. OBTENER TODAS LAS CELDAS CON INFORMACIÓN
    # -----------------------------------------

    celdas = []

    for fila in hoja.iter_rows():

        for celda in fila:

            if celda.value is None:
                continue

            texto = str(celda.value).strip()

            if texto == "":
                continue

            celdas.append({
                "celda": celda.coordinate,
                "fila": celda.row,
                "columna": celda.column_letter,
                "valor": texto
            })

    # -----------------------------------------
    # 2. DETECTAR POSIBLES ENCABEZADOS
    # -----------------------------------------

    palabras_encabezado = [
        "HOTEL",
        "SGL",
        "DBL",
        "OBSERVACIONES",
        "OBSERVACION",
        "CONTACTO",
        "SEGURO",
        "HABITACIÓN",
        "HABITACION",
        "COR",
        "TECHO",
        "TARIFA",
        "CIUDAD",
        "DIRECCIÓN",
        "DIRECCION",
        "EMAIL",
        "TELEFONO",
        "TELÉFONO"
    ]

    encabezados = []

    for celda in celdas:

        texto = celda["valor"].upper()

        for palabra in palabras_encabezado:

            if palabra in texto:

                encabezados.append({
                    "celda": celda["celda"],
                    "fila": celda["fila"],
                    "columna": celda["columna"],
                    "nombre": celda["valor"]
                })

                break

    # -----------------------------------------
    # 3. DETECTAR POSIBLES ENTIDADES
    # -----------------------------------------

    entidades = []

    for celda in celdas:

        texto = celda["valor"].upper()

        if (
            "HOTEL" in texto
            or "GHL" in texto
            or "SONESTA" in texto
            or "SHERATON" in texto
            or "FOUR POINTS" in texto
        ):

            entidades.append({
                "celda": celda["celda"],
                "fila": celda["fila"],
                "columna": celda["columna"],
                "nombre": celda["valor"]
            })

    # -----------------------------------------
    # 4. AGRUPAR INFORMACIÓN POR FILA
    # -----------------------------------------

    filas = {}

    for celda in celdas:

        fila = celda["fila"]

        if fila not in filas:
            filas[fila] = []

        filas[fila].append({
            "columna": celda["columna"],
            "valor": celda["valor"],
            "celda": celda["celda"]
        })

    estructura_filas = []

    for numero_fila, valores in filas.items():

        estructura_filas.append({
            "fila": numero_fila,
            "datos": valores
        })

    # -----------------------------------------
    # 5. RESULTADO
    # -----------------------------------------

    return {
        "estado": True,
        "archivo": datos.archivo,
        "hoja": datos.hoja,

        "filas_detectadas": hoja.max_row,
        "columnas_detectadas": hoja.max_column,

        "encabezados": encabezados,

        "entidades_detectadas": entidades,

        "filas": estructura_filas
    }

@app.post("/consultar")
def consultar_tarifa(datos: ConsultaTarifa):

    if not os.path.exists(ARCHIVO_EXCEL):
        raise HTTPException(
            status_code=404,
            detail="No se encontró el archivo Excel."
        )

    try:

        wb = load_workbook(
            ARCHIVO_EXCEL,
            data_only=False
        )

        # --------------------------------------------------
        # Buscar la hoja de la empresa
        # --------------------------------------------------

        hoja_empresa = None

        for nombre_hoja in wb.sheetnames:

            if normalizar(nombre_hoja) == normalizar(datos.empresa):
                hoja_empresa = wb[nombre_hoja]
                break

        if hoja_empresa is None:

            return {
                "estado": False,
                "mensaje": "No se encontró la empresa.",
                "empresa_buscada": datos.empresa
            }

        # --------------------------------------------------
        # Buscar hotel
        # --------------------------------------------------

        fila_hotel = None

        for fila in range(1, hoja_empresa.max_row + 1):

            valor = hoja_empresa[f"B{fila}"].value

            if normalizar(valor) == normalizar(datos.hotel):

                fila_hotel = fila
                break

        if fila_hotel is None:

            return {
                "estado": False,
                "mensaje": "No se encontró el hotel.",
                "empresa": datos.empresa,
                "hotel_buscado": datos.hotel
            }

        # --------------------------------------------------
        # Determinar columna
        # --------------------------------------------------

        periodo = normalizar(datos.periodo)
        tipo = normalizar(datos.tipo_habitacion)

        columnas = {
            ("LUNES - VIERNES", "SGL"): "C",
            ("LUNES - VIERNES", "DBL"): "D",
            ("FIN DE SEMANA", "SGL"): "E",
            ("FIN DE SEMANA", "DBL"): "F"
        }

        clave = (periodo, tipo)

        if clave not in columnas:

            return {
                "estado": False,
                "mensaje": "La combinación de periodo y tipo de habitación no es válida.",
                "periodo": datos.periodo,
                "tipo_habitacion": datos.tipo_habitacion
            }

        columna = columnas[clave]

        celda = f"{columna}{fila_hotel}"

        valor = hoja_empresa[celda].value

        # --------------------------------------------------
        # Resultado
        # --------------------------------------------------

        return {
            "estado": True,
            "empresa": datos.empresa,
            "hotel": hoja_empresa[f"B{fila_hotel}"].value,
            "periodo": datos.periodo,
            "tipo_habitacion": datos.tipo_habitacion,
            "celda": celda,
            "tarifa": valor
        }

    except Exception as e:

        raise HTTPException(
            status_code=500,
            detail=f"Error al consultar el archivo: {str(e)}"
        )

    
@app.post("/editar-inteligente")
def editar_inteligente(datos: Accion):

    return editar_excel_inteligente(datos)

@app.post("/mapa-estructura")
def mapa_estructura(datos: Accion):

    return construir_mapa_estructura(datos)
# ============================================================
# RUTA PRINCIPAL
# ============================================================

@app.get("/")
def inicio():

    return {
        "estado": "API funcionando",
        "servicio": "Asistente IA - Excel"
    }


from shutil import copy2
from pathlib import Path
from fastapi import HTTPException
from datetime import datetime


@app.post("/modificar-dato-copia")
def modificar_dato_copia(datos: Accion):
    # Validar archivo de entrada
    if not datos.archivo or not datos.hoja or not datos.hotel:
        raise HTTPException(
            status_code=400,
            detail="Faltan archivo, hoja u hotel."
        )

    ruta_original = os.path.abspath(obtener_ruta(datos.archivo))

    if not os.path.isfile(ruta_original):
        raise HTTPException(
            status_code=404,
            detail="No existe el archivo original."
        )

    # Crear una carpeta de salida dentro de documentos
    carpeta_salida = os.path.join(CARPETA_DOCUMENTOS, "salidas")
    os.makedirs(carpeta_salida, exist_ok=True)

    nombre = Path(datos.archivo)
    marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S")
    ruta_salida = os.path.join(
        carpeta_salida,
        f"{nombre.stem}_modificado_{marca_tiempo}{nombre.suffix}"
    )

    # Trabajar sobre una copia, nunca sobre el original
    copy2(ruta_original, ruta_salida)

    libro = load_workbook(ruta_salida)

    try:
        if datos.hoja not in libro.sheetnames:
            raise HTTPException(
                status_code=400,
                detail="La hoja indicada no existe."
            )

        hoja = libro[datos.hoja]
        fila = encontrar_hotel(hoja, datos.hotel)

        if fila is None:
            raise HTTPException(
                status_code=404,
                detail=f"No se encontró el hotel '{datos.hotel}'."
            )

        resultado = obtener_campo(
            hoja,
            fila,
            datos.columna,
            datos.periodo
        )

        if not resultado.get("estado"):
            raise HTTPException(
                status_code=400,
                detail=str(resultado)
            )

        columna = resultado["columna_excel"]
        celda = hoja[f"{columna}{fila}"]
        valor_anterior = celda.value
        celda.value = datos.valor
        libro.save(ruta_salida)

        return {
            "estado": True,
            "mensaje": "Se creó el archivo modificado.",
            "archivo_original": datos.archivo,
            "archivo": os.path.basename(ruta_salida),
            "ruta_windows": ruta_salida,
            "ruta_n8n": "/archivos/salidas/" + os.path.basename(ruta_salida),
            "hoja": datos.hoja,
            "hotel": datos.hotel,
            "celda_modificada": f"{columna}{fila}",
            "valor_anterior": valor_anterior,
            "valor_nuevo": datos.valor
        }

    finally:
        libro.close()
