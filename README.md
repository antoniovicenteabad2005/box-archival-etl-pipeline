# Pipeline ETL para Catalogación y Gestión Documental Automatizada (Box API + Excel)

Sistema en Python diseñado para automatizar la ingesta, estructuración y actualización incremental de grandes fondos documentales (+100.000 archivos) alojados en la nube (Box), generando inventarios normalizados bajo estándares de descripción archivística (ISAD-G, 55 campos).

## Problema resuelto
La catalogación manual de transferencias documentales masivas y entregas diarias en entornos de archivo genera cuellos de botella, errores en la jerarquía de carpetas y riesgo de duplicidad de registros. Este conjunto de herramientas automatiza el flujo completo manteniendo la integridad de los datos ya trabajados por el equipo técnico.

## Arquitectura del proyecto

* **`01_organizador_inicial.py` (Carga inicial):** Recorre de forma recursiva toda la estructura de carpetas del fondo mediante la API de Box (con gestión de paginación de 1.000 elementos), extrae fechas mediante expresiones regulares (*Regex*) y genera la base de datos maestra en Excel con `Pandas`.
* **`02_actualizador_lotes.py` (Ingesta por lotes):** Reconstruye la ruta jerárquica completa (`path_collection`) de nuevas transferencias acumuladas y las anexa al inventario maestro respetando el esquema oficial de 55 columnas.
* **`03_volcado_diario.py` (Producción diaria y control de calidad):** Automatiza las entregas diarias incorporando:
  * **Deduplicación inteligente:** Verifica mediante claves compuestas (`ruta + nombre normalizado`) que no se dupliquen registros previos.
  * **Seguridad y trazabilidad:** Genera copias de seguridad automáticas con sello temporal antes de cada escritura y detiene la ejecución ante anomalías de volumen o ruta.
  * **Asistencia visual (`openpyxl`):** Resalta en amarillo únicamente las filas incorporadas en la jornada sin alterar el formato o colores aplicados previamente por los archiveros.

## Stack técnico
* **Lenguaje:** Python 3
* **APIs y Conectividad:** `box-sdk-gen` (paginación, recorrido recursivo, manejo de excepciones de autenticación)
* **Procesamiento de datos:** `pandas`, `openpyxl`, `re` (expresiones regulares)

## Instalación y uso

1. Clonar el repositorio e instalar dependencias:
   ```bash
   pip install -r requirements.txt
