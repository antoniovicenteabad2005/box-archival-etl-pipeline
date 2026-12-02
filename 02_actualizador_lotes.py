import os
import re
import pandas as pd
from box_sdk_gen import BoxDeveloperTokenAuth, BoxClient

# === CONFIGURACIÓN ===
MI_TOKEN = os.getenv("BOX_TOKEN", "TU_TOKEN_AQUI")
ARCHIVO_GLOBAL = 'Base_Datos_Fondo_Documental.xlsx'
ID_RAIZ = os.getenv("BOX_ROOT_FOLDER_ID", "TU_ID_RAIZ_AQUI")

# LISTA OFICIAL DE LAS 55 COLUMNAS DEL ARCHIVO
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

def obtener_ruta_completa(carpeta_diaria):
    """Obtiene el 'árbol genealógico' de la carpeta nueva para cuadrar los Niveles 1-4"""
    ruta_real = []
    padres = carpeta_diaria.path_collection.entries
    
    encontrado_raiz = False
    for padre in padres:
        if padre.id == ID_RAIZ:
            encontrado_raiz = True
            continue  # Empezamos a registrar niveles desde tu carpeta principal
        if encontrado_raiz:
            ruta_real.append(padre.name)
            
    if not encontrado_raiz:
        ruta_real = [p.name for p in padres if p.id != '0']
        
    return ruta_real

def obtener_items_de_carpeta(cliente, id_carpeta):
    """Devuelve TODOS los items de una carpeta, recorriendo todas las páginas."""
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

def explorar_carpeta_nueva(cliente, id_carpeta, ruta_carpetas):
    datos_recopilados = []
    try:
        items = obtener_items_de_carpeta(cliente, id_carpeta)
        
        for item in items:
            if item.type == 'file':
                # 1. Fila vacía con las 55 columnas
                fila = {col: "" for col in COLUMNAS_OFICIALES}
                
                # 2. Campos fijos
                fila["Número de fondo"] = "001"
                fila["Nombre del fondo"] = "Fondo Documental Privado"
                
                # 3. Metadatos
                fila["Título original"] = item.name
                enlace_web = f"https://app.box.com/file/{item.id}"
                fila["Link de box"] = f'=HYPERLINK("{enlace_web}", "Abrir en Box ↗")'
                
                # 4. Fechas
                fila["Fecha(s) en"] = extraer_fecha_de_nombre(item.name)
                fecha_dig = item.content_created_at or item.created_at
                if fecha_dig:
                    fila["Fecha de digitalización"] = str(fecha_dig)[:10]
                
                # 5. Niveles de carpeta
                n1 = ruta_carpetas[0] if len(ruta_carpetas) > 0 else ""
                n2 = ruta_carpetas[1] if len(ruta_carpetas) > 1 else ""
                n3 = ruta_carpetas[2] if len(ruta_carpetas) > 2 else ""
                n4 = " / ".join(ruta_carpetas[3:]) if len(ruta_carpetas) > 3 else ""
                
                fila["Carpeta Nivel 1"] = n1
                fila["Carpeta Nivel 2"] = n2
                fila["Carpeta Nivel 3"] = n3
                fila["Carpeta Nivel 4"] = n4
                
                # 6. Fecha de transferencia
                fila["Fecha de transferencia"] = n2
                
                print(f" 📄 Detectado: {item.name}")
                datos_recopilados.append(fila)
                
            elif item.type == 'folder':
                print(f"📁 Entrando en subcarpeta: {item.name} ...")
                nueva_ruta = ruta_carpetas + [item.name]
                datos_recopilados.extend(explorar_carpeta_nueva(cliente, item.id, nueva_ruta))
                
    except Exception as e:
        print(f" ⚠️ Error: {e}")
        
    return datos_recopilados

def ejecutar():
    print("=== INYECTOR DIARIO DE ARCHIVO DOCUMENTAL ===")
    
    id_hoy = input("👉 Pega aquí el ID de la subcarpeta que han subido hoy y pulsa Enter: ").strip()
    
    if not id_hoy:
        print("Cancelado. No has puesto ningún ID.")
        return

    if not os.path.exists(ARCHIVO_GLOBAL):
        print(f"❌ ¡CRÍTICO! No encuentro el archivo '{ARCHIVO_GLOBAL}'.")
        print("Asegúrate de que este programa está en la misma carpeta que el Excel principal.")
        return

    print("\nConectando a Box...")
    try:
        auth = BoxDeveloperTokenAuth(token=MI_TOKEN)
        client = BoxClient(auth=auth)
        client.users.get_user_me()
    except Exception:
        print("❌ ERROR: El Token ha caducado o no es válido. ¡Cámbialo en el código!")
        return

    # Averiguamos la ruta para que los niveles cuadren
    carpeta_diaria = client.folders.get_folder_by_id(
        folder_id=id_hoy,
        fields=['id', 'name', 'path_collection']
    )
    ruta_base = obtener_ruta_completa(carpeta_diaria)
    ruta_inicial_escaneo = ruta_base + [carpeta_diaria.name]

    print(f"\nUbicación detectada en el árbol: {' / '.join(ruta_inicial_escaneo)}")
    print("Escaneando documentos nuevos...")
    
    documentos_nuevos = explorar_carpeta_nueva(client, id_hoy, ruta_inicial_escaneo)
    
    if not documentos_nuevos:
        print("La carpeta está vacía o hubo un error.")
        return
        
    print(f"\n¡Se han preparado {len(documentos_nuevos)} documentos nuevos!")
    print("Inyectando datos al final del Excel global...")
    
    # Leemos el Excel grande
    df_global = pd.read_excel(ARCHIVO_GLOBAL)
    
    # Creamos un DataFrame con lo nuevo (asegurando el orden de columnas)
    df_nuevos = pd.DataFrame(documentos_nuevos, columns=COLUMNAS_OFICIALES)
    
    # Fusionamos: El global primero, los nuevos debajo. ignore_index=True renumera las filas.
    df_final = pd.concat([df_global, df_nuevos], ignore_index=True)
    
    # Guardamos actualizando el Excel
    df_final.to_excel(ARCHIVO_GLOBAL, index=False)
     
    print(f"✅ ¡ÉXITO TOTAL! El Excel '{ARCHIVO_GLOBAL}' ha sido actualizado.")
    print("Los nuevos documentos están listos en las últimas filas.")

if __name__ == "__main__":
    ejecutar()