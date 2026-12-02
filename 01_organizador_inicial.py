import os
import pandas as pd
import re
from box_sdk_gen import BoxDeveloperTokenAuth, BoxClient

# === CONFIGURACIÓN ===
# Si el programa dice "Unauthorized", cambia este token por uno nuevo de la web de Box

MI_TOKEN = os.getenv("BOX_TOKEN", "TU_TOKEN_AQUI")
ID_CARPETA = os.getenv("BOX_FOLDER_ID", "TU_ID_CARPETA_AQUI")

# LISTA OFICIAL DE LAS 55 COLUMNAS DEL ARCHIVO (Orden estricto)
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

def extraer_fecha_de_nombre(nombre):
    """Busca fechas tipo 15-05-2023 o '13 NOVIEMBRE 1999' en el nombre"""
    patron = r'(\d{2,4}[-/._]\d{2}[-/._]\d{2,4}|\d{1,2}\s+[a-zA-Z]+\s+\d{4})'
    resultado = re.search(patron, nombre, re.IGNORECASE)
    return resultado.group(1).upper() if resultado else ""

def obtener_items_de_carpeta(cliente, id_carpeta):
    """Devuelve TODOS los items de una carpeta, recorriendo todas las páginas.

    Box solo entrega 100 items por defecto. Aquí pedimos de 1000 en 1000
    (el máximo permitido) e insistimos hasta que no quede ningún item.
    """
    items = []
    offset = 0
    LIMITE = 1000  # máximo que permite Box por página
    while True:
        respuesta = cliente.folders.get_folder_items(
            folder_id=id_carpeta,
            fields=['id', 'name', 'type', 'created_at', 'content_created_at'],
            limit=LIMITE,
            offset=offset,
        )
        pagina = respuesta.entries
        items.extend(pagina)

        # Si esta página trajo menos elementos que el límite,
        # significa que era la última. Paramos.
        if len(pagina) < LIMITE:
            break
        offset += LIMITE

    return items

def explorar_carpeta(cliente, id_carpeta, ruta_carpetas=None):
    if ruta_carpetas is None:
        ruta_carpetas = []

    datos_recopilados = []

    try:
        # Ahora obtenemos TODOS los items de la carpeta, no solo los 100 primeros
        items = obtener_items_de_carpeta(cliente, id_carpeta)

        for item in items:
            if item.type == 'file':
                # 1. Creamos una fila vacía con las 55 columnas
                fila = {col: "" for col in COLUMNAS_OFICIALES}

                # 2. Rellenamos los CAMPOS FIJOS
                fila["Número de fondo"] = " "
                fila["Nombre del fondo"] = " "

                # 3. Rellenamos METADATOS BÁSICOS
                fila["Título original"] = item.name
                enlace_web = f"https://app.box.com/file/{item.id}"
                fila["Link de box"] = f'=HYPERLINK("{enlace_web}", "Abrir en Box ↗")'

                # 4. Rellenamos las FECHAS
                fila["Fecha(s) en"] = extraer_fecha_de_nombre(item.name)

                # Fecha de digitalización
                fecha_dig = item.content_created_at or item.created_at
                if fecha_dig:
                    # Convertimos a string si es un objeto datetime y cortamos la fecha
                    fila["Fecha de digitalización"] = str(fecha_dig)[:10]

                # 5. Rellenamos la JERARQUÍA DE CARPETAS
                n1 = ruta_carpetas[0] if len(ruta_carpetas) > 0 else ""
                n2 = ruta_carpetas[1] if len(ruta_carpetas) > 1 else ""
                n3 = ruta_carpetas[2] if len(ruta_carpetas) > 2 else ""
                n4 = " / ".join(ruta_carpetas[3:]) if len(ruta_carpetas) > 3 else ""

                fila["Carpeta Nivel 1"] = n1
                fila["Carpeta Nivel 2"] = n2
                fila["Carpeta Nivel 3"] = n3
                fila["Carpeta Nivel 4"] = n4

                # 6. Rellenamos la FECHA DE TRANSFERENCIA (Nombre del Nivel 2)
                fila["Fecha de transferencia"] = n2

                print(f" 📄 Procesando: {item.name}")
                datos_recopilados.append(fila)

            elif item.type == 'folder':
                print(f"📁 Entrando en: {item.name} ...")
                nueva_ruta = ruta_carpetas + [item.name]
                archivos_dentro = explorar_carpeta(cliente, item.id, nueva_ruta)
                datos_recopilados.extend(archivos_dentro)

    except Exception as e:
        print(f" ⚠️ Error en carpeta {id_carpeta}: {e}")

    return datos_recopilados

def ejecutar():
    print("Conectando con el motor moderno de Box...")
    try:
        # Nueva forma de autenticación compatible con box_sdk_gen
        auth = BoxDeveloperTokenAuth(token=MI_TOKEN)
        client = BoxClient(auth=auth)

        # Comprobamos conexión
        usuario = client.users.get_user_me()
        print(f"✅ Conectado como: {usuario.name}")

        print("\n¡Iniciando escaneo del Archivo Documental!")
        print("---------------------------------------------------------")

        todos_los_documentos = explorar_carpeta(client, ID_CARPETA, [])

        print("---------------------------------------------------------")
        if todos_los_documentos:
            df = pd.DataFrame(todos_los_documentos)
            df = df[COLUMNAS_OFICIALES]

            # Ordenar por niveles de carpeta
            df = df.sort_values(by=["Carpeta Nivel 1", "Carpeta Nivel 2", "Carpeta Nivel 3", "Título original"])

            nombre_archivo = 'Base_Datos_Fondo_Documental.xlsx'
            df.to_excel(nombre_archivo, index=False)
            print(f"\n¡ÉXITO! Se han inventariado {len(todos_los_documentos)} documentos.")
            print(f"Archivo generado: {nombre_archivo}")
        else:
            print("No se encontraron archivos. Revisa el ID de la carpeta o el Token.")

    except Exception as e:
        print(f"❌ Error crítico de conexión: {e}")
        print("Pista: Probablemente el Token de Box ha caducado.")

if __name__ == "__main__":
    ejecutar()

 