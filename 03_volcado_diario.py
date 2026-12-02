import os
import re
import shutil
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from box_sdk_gen import BoxDeveloperTokenAuth, BoxClient

# ==========================================================
#   CONFIGURACION
# ==========================================================

# Token de Box. Genera uno nuevo antes de ejecutar.
MI_TOKEN = os.getenv("BOX_TOKEN", "TU_TOKEN_AQUI")

# El Excel maestro. Tiene que ser EXACTAMENTE el mismo nombre
# que usan el organizador y el actualizador.
ARCHIVO_GLOBAL = 'Base_Datos_Fondo_Documental.xlsx'

# Carpeta raiz del fondo en Box. Sirve para saber desde donde contar
# los niveles de carpeta. Debe ser la misma que usa el organizador.
ID_RAIZ = os.getenv("BOX_ROOT_FOLDER_ID", "TU_ID_RAIZ_AQUI")

# ID de la carpeta diaria a volcar.
# Si lo dejas vacio, el programa te lo pedira por pantalla al
# ejecutarlo, que es lo comodo para el dia a dia.
ID_CARPETA_DIARIA = ''

# --- Resaltado ---
# Amarillo suave. Para amarillo fuerte, cambia a "FFFF00".
COLOR_AMARILLO = "FFF2CC"

# True  -> cada dia solo queda en amarillo lo de ESE dia (se quita el
#          amarillo que puso este programa en dias anteriores).
# False -> el amarillo se va acumulando.
# Solo se quita NUESTRO amarillo: cualquier otro color que hayan
# puesto los archiveros a mano se respeta.
LIMPIAR_AMARILLO_ANTERIOR = True

# No pintamos mas de estas filas de golpe (seguridad)
MAX_FILAS_A_COLOREAR = 5000

# Si encuentra mas documentos nuevos que esto, se para y no toca nada.
# Una carpeta diaria no deberia traer miles de documentos.
LIMITE_AVISO_NUEVOS = 3000

# LISTA OFICIAL DE LAS 55 COLUMNAS
COLUMNAS_OFICIALES = [
    "Número de fondo", "Nombre del fondo", "Código de referencia", "Título",
    "Título original", "Titulo (ordenación)", "Link de box", "Carpeta Nivel 1",
    "Carpeta Nivel 2", "Carpeta Nivel 3", "Carpeta Nivel 4", "Fecha de transferencia",
    "Fecha de descarga", "Palabra clave 1", "Palabra clave 2", "Palabra clave 3",
    "Fecha(s) en", "Fecha de digitalización", "Fecha(s) desde", "Fecha(s) hasta",
    "Lugares", "Nivel de descripción", "Carpeta/Documento", "Soporte",
    "Número de páginas", "Dimensiones", "Número de caja", "Carpeta",
    "Camisa", "Signatura", "Nombre del productor", "Historia archivística",
    "Funciones o cargos", "Historia institucional", "Forma de ingreso", "Contenido",
    "Materias", "Personas y entidades", "Valoración", "Nuevos ingresos",
    "Organización", "Tipología documental", "Lenguas",
    "Características físicas y requisitos técnicos", "Instrumentos de descripción",
    "Existencia y localización de los originales", "Existencia y localización de las copias",
    "Unidades de descripción relacionadas", "Nota de publicaciones", "Notas",
    "Notas del archivero", "Reglas o normas", "Fechas de las descripciones",
    "Usuario de alta", "Usuario de modificación"
]

# Columnas que hacen falta para saber si un documento ya esta metido
COLUMNAS_CLAVE = ["Carpeta Nivel 1", "Carpeta Nivel 2", "Carpeta Nivel 3",
                  "Carpeta Nivel 4", "Título original"]


class TokenCaducado(Exception):
    pass


def es_error_de_token(error):
    texto = str(error).lower()
    pistas = ['token has expired', 'unauthorized', '401',
              'invalid_token', 'access token']
    return any(p in texto for p in pistas)


# ==========================================================
#   UTILIDADES
# ==========================================================

def extraer_fecha_de_nombre(nombre):
    """Busca fechas tipo 15-05-2023 o '13 NOVIEMBRE 1999' en el nombre"""
    patron = r'(\d{2,4}[-/._]\d{2}[-/._]\d{2,4}|\d{1,2}\s+[a-zA-Z]+\s+\d{4})'
    resultado = re.search(patron, nombre, re.IGNORECASE)
    return resultado.group(1).upper() if resultado else ""


def normalizar(texto):
    """Deja un texto listo para comparar."""
    if texto is None:
        return ""
    texto = str(texto)
    if texto.lower() == 'nan':
        return ""
    return " ".join(texto.split()).strip().lower()


def construir_clave(n1, n2, n3, n4, nombre_archivo):
    """Identificador unico de un documento: RUTA DE CARPETAS + NOMBRE.

    No se usa el ID de Box del enlace porque la columna 'Link de box'
    guarda una formula =HYPERLINK(...) de la que no se puede recuperar
    la URL al releer el Excel.
    """
    partes = [normalizar(n1), normalizar(n2), normalizar(n3),
              normalizar(n4), normalizar(nombre_archivo)]
    return "||".join(partes)


def niveles_desde_ruta(ruta_carpetas):
    """Convierte la lista de carpetas en los 4 niveles del Excel."""
    n1 = ruta_carpetas[0] if len(ruta_carpetas) > 0 else ""
    n2 = ruta_carpetas[1] if len(ruta_carpetas) > 1 else ""
    n3 = ruta_carpetas[2] if len(ruta_carpetas) > 2 else ""
    n4 = " / ".join(ruta_carpetas[3:]) if len(ruta_carpetas) > 3 else ""
    return n1, n2, n3, n4


# ==========================================================
#   BOX
# ==========================================================

def averiguar_ruta_de_la_carpeta(cliente, id_carpeta):
    """Devuelve la ruta de carpetas DESDE LA RAIZ DEL FONDO.

    Esta es la pieza clave de este programa. Como empezamos por una
    carpeta suelta y no por la raiz, hay que preguntarle a Box por sus
    carpetas padre para poder rellenar Carpeta Nivel 1/2/3/4 igual que
    hace el organizador.

    Devuelve (ruta, nombre_carpeta, esta_dentro_de_la_raiz).
    """
    info = cliente.folders.get_folder_by_id(
        id_carpeta, fields=['name', 'path_collection'])

    nombre = info.name

    ancestros_id, ancestros_nombre = [], []
    try:
        for e in info.path_collection.entries:
            ancestros_id.append(str(e.id))
            ancestros_nombre.append(e.name)
    except Exception:
        # Si Box devolviera la estructura de otra forma, seguimos sin
        # ancestros: avisaremos de que los niveles pueden no cuadrar.
        pass

    if str(ID_RAIZ) in ancestros_id:
        i = ancestros_id.index(str(ID_RAIZ))
        ruta = ancestros_nombre[i + 1:] + [nombre]
        return ruta, nombre, True

    # La carpeta no cuelga de la raiz configurada
    return [nombre], nombre, False


def obtener_items_de_carpeta(cliente, id_carpeta):
    """TODOS los items de una carpeta, recorriendo todas las paginas.

    Box entrega 100 por defecto. Una carpeta diaria puede traer 600,
    como paso en abril, asi que esto es imprescindible.
    """
    items = []
    offset = 0
    LIMITE = 1000
    while True:
        respuesta = cliente.folders.get_folder_items(
            folder_id=id_carpeta,
            fields=['id', 'name', 'type', 'created_at', 'content_created_at'],
            limit=LIMITE,
            offset=offset,
        )
        pagina = respuesta.entries
        items.extend(pagina)
        if len(pagina) < LIMITE:
            break
        offset += LIMITE
    return items


def recorrer(cliente, id_carpeta, ruta_carpetas, claves_conocidas,
             carpetas_fallidas):
    """Recorre la carpeta diaria y sus subcarpetas."""
    nuevos = []
    try:
        items = obtener_items_de_carpeta(cliente, id_carpeta)
    except Exception as e:
        if es_error_de_token(e):
            raise TokenCaducado(str(e))
        print(f"   [AVISO] No he podido leer la carpeta {id_carpeta}: {e}")
        carpetas_fallidas.append((id_carpeta, " / ".join(ruta_carpetas)))
        return nuevos

    for item in items:
        if item.type == 'file':
            n1, n2, n3, n4 = niveles_desde_ruta(ruta_carpetas)
            clave = construir_clave(n1, n2, n3, n4, item.name)

            if clave in claves_conocidas:
                continue
            claves_conocidas.add(clave)

            fila = {col: "" for col in COLUMNAS_OFICIALES}
            fila["Número de fondo"] = "001"
            fila["Nombre del fondo"] = "Fondo Documental Privado"
            fila["Título original"] = item.name
            enlace = f"https://app.box.com/file/{item.id}"
            fila["Link de box"] = f'=HYPERLINK("{enlace}", "Abrir en Box ↗")'

            fila["Fecha(s) en"] = extraer_fecha_de_nombre(item.name)
            fecha_dig = item.content_created_at or item.created_at
            if fecha_dig:
                fila["Fecha de digitalización"] = str(fecha_dig)[:10]

            fila["Carpeta Nivel 1"] = n1
            fila["Carpeta Nivel 2"] = n2
            fila["Carpeta Nivel 3"] = n3
            fila["Carpeta Nivel 4"] = n4
            fila["Fecha de transferencia"] = n2

            print(f"   + {item.name}")
            nuevos.append(fila)

        elif item.type == 'folder':
            print(f"   [subcarpeta] {item.name}")
            nuevos.extend(recorrer(cliente, item.id,
                                   ruta_carpetas + [item.name],
                                   claves_conocidas, carpetas_fallidas))
    return nuevos


# ==========================================================
#   EXCEL
# ==========================================================

def mapa_de_columnas(hoja):
    """Lee la fila 1 y devuelve {nombre de columna: numero de columna}."""
    mapa = {}
    for col in range(1, hoja.max_column + 1):
        valor = hoja.cell(row=1, column=col).value
        if valor is not None:
            mapa[str(valor).strip()] = col
    return mapa


def claves_del_excel(hoja, mapa):
    """Documentos que YA estan en el Excel."""
    claves = set()
    cols = [mapa[c] for c in COLUMNAS_CLAVE]
    for fila in range(2, hoja.max_row + 1):
        valores = [hoja.cell(row=fila, column=c).value for c in cols]
        if normalizar(valores[4]) == "":
            continue  # fila sin nombre de archivo
        claves.add(construir_clave(*valores))
    return claves


def quitar_amarillo_anterior(hoja, n_columnas):
    """Quita SOLO el amarillo que puso este programa.

    Cualquier otro color que hayan aplicado los archiveros a mano se
    queda como esta.
    """
    objetivo = COLOR_AMARILLO.upper()
    quitadas = 0
    for fila in range(2, hoja.max_row + 1):
        celda = hoja.cell(row=fila, column=1)
        relleno = celda.fill
        if relleno is None or relleno.fill_type != "solid":
            continue
        actual = getattr(relleno.start_color, "rgb", None)
        if not actual:
            continue
        actual = str(actual).upper()
        # openpyxl guarda el color como AARRGGBB o RRGGBB
        if actual.endswith(objetivo):
            for col in range(1, n_columnas + 1):
                hoja.cell(row=fila, column=col).fill = PatternFill(fill_type=None)
            quitadas += 1
    return quitadas


# ==========================================================
#   PROGRAMA
# ==========================================================

def ejecutar():
    print("\n=== VOLCADO DIARIO - Archivo Documental ===\n")

    if not os.path.exists(ARCHIVO_GLOBAL):
        print(f"[ERROR] No encuentro '{ARCHIVO_GLOBAL}'.")
        print("   Comprueba el nombre y que el script esta en la misma carpeta.")
        return

    # --- ID de la carpeta diaria ---
    id_diaria = ID_CARPETA_DIARIA.strip()
    if not id_diaria:
        print("Pega el ID de la carpeta diaria de Box y pulsa Enter.")
        print("(Lo ves en la direccion de la carpeta en Box:")
        print(" https://app.box.com/folder/  <-- el numero que va aqui)")
        try:
            id_diaria = input("\nID de la carpeta: ").strip()
        except EOFError:
            id_diaria = ""
    if not id_diaria:
        print("\n[ERROR] No me has dado ningun ID. No hago nada.")
        return
    if not id_diaria.isdigit():
        print(f"\n[ERROR] '{id_diaria}' no parece un ID de Box.")
        print("   Un ID son solo numeros, por ejemplo: 381304087138")
        return

    # --- Conexion ---
    print("\nConectando con Box...")
    try:
        auth = BoxDeveloperTokenAuth(token=MI_TOKEN)
        client = BoxClient(auth=auth)
        usuario = client.users.get_user_me()
        print(f"[OK] Conectado como: {usuario.name}")
    except Exception as e:
        print(f"\n[ERROR] No he podido conectar: {e}")
        print("   Lo mas probable: el token ha caducado. Genera uno nuevo.")
        return

    # --- Donde esta esa carpeta ---
    try:
        ruta, nombre_carpeta, dentro = averiguar_ruta_de_la_carpeta(
            client, id_diaria)
    except Exception as e:
        if es_error_de_token(e):
            print("\n[ERROR] El token de Box ha caducado. Genera uno nuevo.")
        else:
            print(f"\n[ERROR] No he podido abrir esa carpeta: {e}")
            print("   Comprueba que el ID es correcto y que tienes acceso.")
        return

    print(f"\nCarpeta: {nombre_carpeta}")
    print(f"Ruta en el fondo: {' / '.join(ruta)}")

    if not dentro:
        print("\n[PARADA DE SEGURIDAD]")
        print("   Esa carpeta NO cuelga de la raiz del fondo configurada")
        print(f"   (ID_RAIZ = {ID_RAIZ}).")
        print("   Si siguiera, los Carpeta Nivel 1/2/3/4 saldrian mal y")
        print("   no cuadrarian con el resto del Excel. No toco nada.")
        return

    n1, n2, n3, n4 = niveles_desde_ruta(ruta)
    print(f"   Nivel 1: {n1 or '(vacio)'}")
    print(f"   Nivel 2: {n2 or '(vacio)'}")
    print(f"   Nivel 3: {n3 or '(vacio)'}")
    print(f"   Nivel 4: {n4 or '(vacio)'}")

    # --- Excel: que tenemos ya ---
    print(f"\nAbriendo '{ARCHIVO_GLOBAL}'...")
    try:
        libro = load_workbook(ARCHIVO_GLOBAL)
    except PermissionError:
        print("\n[ERROR] El Excel esta ABIERTO. Cierralo y vuelve a ejecutar.")
        return
    except Exception as e:
        print(f"\n[ERROR] No he podido abrir el Excel: {e}")
        return

    hoja = libro[libro.sheetnames[0]]
    mapa = mapa_de_columnas(hoja)

    faltan = [c for c in COLUMNAS_CLAVE if c not in mapa]
    if faltan:
        print(f"\n[ERROR] Al Excel le faltan columnas: {', '.join(faltan)}")
        print("   No puedo comprobar los duplicados. No toco nada.")
        return

    filas_antes = hoja.max_row
    claves = claves_del_excel(hoja, mapa)
    print(f"Filas en el Excel     : {filas_antes - 1}")
    print(f"Documentos reconocidos: {len(claves)}")

    if filas_antes > 1 and len(claves) == 0:
        print("\n[PARADA DE SEGURIDAD]")
        print("   El Excel tiene filas pero no reconozco ningun documento.")
        print("   Si siguiera, daria TODO por nuevo y duplicaria el archivo.")
        print("   Revisa las columnas de Carpeta Nivel y Titulo original.")
        return

    # --- Leer la carpeta diaria ---
    print(f"\nLeyendo la carpeta '{nombre_carpeta}'...")
    carpetas_fallidas = []
    try:
        nuevos = recorrer(client, id_diaria, ruta, claves, carpetas_fallidas)
    except TokenCaducado:
        print("\n[ERROR] El token de Box ha caducado a mitad.")
        print("   No he tocado el Excel. Genera un token nuevo y repite.")
        return
    except Exception as e:
        print(f"\n[ERROR] Fallo leyendo Box: {e}")
        print("   No he tocado el Excel.")
        return

    if carpetas_fallidas:
        print(f"\n[AVISO] {len(carpetas_fallidas)} subcarpetas no se han podido leer:")
        for id_c, r in carpetas_fallidas[:10]:
            print(f"   - {r} (id {id_c})")
        print("   Sus documentos NO se han añadido.")

    if not nuevos:
        print("\n[OK] No hay documentos nuevos en esa carpeta.")
        print("   (O ya estaban todos metidos en el Excel.)")
        return

    print(f"\nDocumentos nuevos: {len(nuevos)}")

    if len(nuevos) > LIMITE_AVISO_NUEVOS:
        print("\n[PARADA DE SEGURIDAD]")
        print(f"   {len(nuevos)} documentos es mas del limite de aviso")
        print(f"   ({LIMITE_AVISO_NUEVOS}). Una carpeta diaria no deberia")
        print("   traer tantos. No toco el Excel.")
        print("   Si es correcto, sube LIMITE_AVISO_NUEVOS arriba del todo.")
        return

    # --- Copia de seguridad ---
    sello = datetime.now().strftime("%Y%m%d_%H%M%S")
    copia = f"COPIA_SEGURIDAD_{sello}_{ARCHIVO_GLOBAL}"
    try:
        shutil.copy(ARCHIVO_GLOBAL, copia)
        print(f"Copia de seguridad: {copia}")
    except Exception as e:
        print(f"\n[ERROR] No he podido crear la copia de seguridad: {e}")
        print("   Por precaucion no modifico el Excel.")
        return

    # --- Escribir ---
    n_columnas = len(COLUMNAS_OFICIALES)

    if LIMPIAR_AMARILLO_ANTERIOR:
        quitadas = quitar_amarillo_anterior(hoja, n_columnas)
        if quitadas:
            print(f"Amarillo retirado de {quitadas} filas de dias anteriores.")

    AMARILLO = PatternFill(start_color=COLOR_AMARILLO,
                           end_color=COLOR_AMARILLO, fill_type="solid")

    primera_nueva = hoja.max_row + 1
    pintar = len(nuevos) <= MAX_FILAS_A_COLOREAR

    for fila_datos in nuevos:
        destino = hoja.max_row + 1
        for col_nombre in COLUMNAS_OFICIALES:
            col = mapa.get(col_nombre)
            if col is None:
                continue
            valor = fila_datos[col_nombre]
            if valor != "":
                hoja.cell(row=destino, column=col, value=valor)
        if pintar:
            for col in range(1, n_columnas + 1):
                hoja.cell(row=destino, column=col).fill = AMARILLO

    if not pintar:
        print(f"   (No pinto de amarillo: son mas de {MAX_FILAS_A_COLOREAR} filas)")

    try:
        libro.save(ARCHIVO_GLOBAL)
    except PermissionError:
        print("\n[ERROR] No he podido guardar: el Excel esta ABIERTO.")
        print("   Cierralo y repite. Tu copia de seguridad esta a salvo.")
        return
    except Exception as e:
        print(f"\n[ERROR] Al guardar: {e}")
        print(f"   Tu Excel anterior esta intacto en: {copia}")
        return

    ultima_nueva = primera_nueva + len(nuevos) - 1
    print("\n--------------------------------------------------")
    print(f"[LISTO] Añadidos {len(nuevos)} documentos de '{nombre_carpeta}'.")
    print(f"   Filas {primera_nueva} a {ultima_nueva} del Excel, en amarillo.")
    print(f"   Archivo: {os.path.abspath(ARCHIVO_GLOBAL)}")
    if carpetas_fallidas:
        print(f"   OJO: {len(carpetas_fallidas)} subcarpetas quedaron fuera.")

 
if __name__ == "__main__":
    ejecutar()
