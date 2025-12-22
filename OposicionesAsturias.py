import requests
from datetime import datetime, timedelta
import re, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import xml.etree.ElementTree as ET

# -----------------------------------------------------------------------------
# FUNCIONES DE EXTRACCIÓN Y PROCESAMIENTO
# -----------------------------------------------------------------------------

def obtener_nota_turno(url_xml):
    """
    Accede al archivo XML individual de una disposición del BOE para extraer
    información específica sobre el tipo de acceso (libre o promoción interna).
    """
    try:
        resp = requests.get(url_xml)
        if resp.status_code == 200:
            root = ET.fromstring(resp.content)
            # Buscamos dentro de la estructura XML las etiquetas de notas
            notas = root.findall(".//notas/nota")
            for nota in notas:
                texto = "".join(nota.itertext()).strip()
                # Filtramos solo aquellas notas que mencionen el tipo de turno
                if "turno libre" in texto.lower() or "promoción interna" in texto.lower():
                    return texto
        return ""
    except Exception as e:
        print(f"⚠️ Error leyendo detalle XML {url_xml}: {e}")
        return ""

def obtener_sumario(fecha_str):
    """
    Consulta la API de Datos Abiertos del BOE para obtener el índice (sumario)
    de publicaciones de una fecha concreta en formato JSON.
    """
    print(f"📥 Descargando sumario del BOE para la fecha {fecha_str}...")
    url = f"https://www.boe.es/datosabiertos/api/boe/sumario/{fecha_str}"
    headers = {"Accept": "application/json"}
    
    try:
        resp = requests.get(url, headers=headers)
        if resp.status_code == 200:
            print("✅ Sumario descargado correctamente.")
            return resp.json()
        else:
            print(f"⚠️ No se encontró BOE para {fecha_str} (código {resp.status_code}).")
            return None
    except Exception as e:
        print(f"❌ Error de conexión: {e}")
        return None

def extraer_ayuntamiento(titulo):
    """
    Usa expresiones regulares para limpiar el título de la convocatoria
    y extraer únicamente el nombre del Ayuntamiento mencionado.
    """
    patron = r"(Ayuntamiento[^()]+)"
    coincidencia = re.search(patron, titulo)
    # Si encuentra el patrón devuelve el nombre, si no, devuelve el título original
    return coincidencia.group(1).strip() if coincidencia else titulo

def filtrar_oposiciones_asturias(data, seccion_objetivo="B. Oposiciones y concursos", palabra_clave="Asturias"):
    """
    Navega por el JSON del sumario, localiza la sección de Oposiciones y filtra
    aquellas entradas que pertenezcan a Asturias. 
    Maneja la inconsistencia de la API (campos que a veces son listas y a veces diccionarios).
    """
    resultados = []
    
    # Navegamos por la estructura: data -> sumario -> diario
    sumario = data.get("data", {}).get("sumario", {})
    diarios = sumario.get("diario", [])
    
    # Normalización: Si hay un solo diario, la API devuelve dict; si hay varios, list.
    if isinstance(diarios, dict):
        diarios = [diarios]
    elif not isinstance(diarios, list):
        return []

    # Extraemos la fecha de publicación para los registros
    fecha_json = sumario.get("metadatos", {}).get("fecha_publicacion", "")
    if not fecha_json: return []
    fecha_formateada = datetime.strptime(fecha_json, "%Y%m%d").strftime("%d/%m/%Y")

    for diario in diarios:
        if not isinstance(diario, dict): continue
        
        # Iteramos por las secciones del BOE (Sección I, II, III...)
        secciones = diario.get("seccion", [])
        if isinstance(secciones, dict): secciones = [secciones]
        
        for seccion in secciones:
            if not isinstance(seccion, dict): continue
            
            # Buscamos solo en la sección de "Oposiciones y concursos"
            nombre_seccion = seccion.get("nombre", "")
            if seccion_objetivo.lower() in nombre_seccion.lower():
                
                # Los departamentos pueden ser Ministerios o Administraciones Locales
                departamentos = seccion.get("departamento", [])
                if isinstance(departamentos, dict): departamentos = [departamentos]

                for departamento in departamentos:
                    if not isinstance(departamento, dict): continue
                    
                    # Epígrafes y finalmente los Items (las noticias/anuncios reales)
                    epigrafes = departamento.get("epigrafe", [])
                    if isinstance(epigrafes, dict): epigrafes = [epigrafes]

                    for epigrafe in epigrafes:
                        if not isinstance(epigrafe, dict): continue
                        
                        items = epigrafe.get("item", [])
                        if isinstance(items, dict): items = [items]

                        for item in items:
                            if not isinstance(item, dict): continue
                            
                            titulo = item.get("titulo", "")
                            # Filtro clave: Solo nos interesan anuncios de Asturias
                            if palabra_clave.lower() in titulo.lower():
                                enlace = item.get("url_html", "")
                                url_xml = item.get("url_xml", "")
                                
                                ayuntamiento = extraer_ayuntamiento(titulo)
                                # Llamada extra para saber si es turno libre o interna
                                nota_turno = obtener_nota_turno(url_xml) if url_xml else ""

                                resultados.append([fecha_formateada, ayuntamiento, titulo, nota_turno, enlace])
    return resultados

# -----------------------------------------------------------------------------
# FUNCIONES DE SALIDA Y EXPORTACIÓN
# -----------------------------------------------------------------------------

def buscar_oposiciones_asturias(dias=15):
    """
    Función orquestadora: itera hacia atrás en el calendario desde hoy
    hasta el número de días indicado, acumulando todos los resultados encontrados.
    """
    print(f"📅 Buscando convocatorias en los últimos {dias} días...\n")
    hoy = datetime.today()
    inicio = hoy - timedelta(days=dias)
    resultados_totales = []

    for i in range(dias + 1):
        fecha = inicio + timedelta(days=i)
        fecha_str = fecha.strftime("%Y%m%d")
        data = obtener_sumario(fecha_str)
        if data:
            resultados = filtrar_oposiciones_asturias(data)
            resultados_totales.extend(resultados)

    return resultados_totales

def mostrar_tabla(resultados, dias):
    """
    Imprime en la consola una tabla formateada con los resultados para una
    visualización rápida sin necesidad de abrir el Excel.
    """
    print("\n📊 RESUMEN DE CONVOCATORIAS")
    if resultados:
        # Definición de anchos de columna para la consola
        print(f"{'Fecha':<12} | {'Ayuntamiento':<30} | {'Nota turno':<50} | {'Enlace'}")
        print("-" * 160)
        for fila in resultados:
            # Recortamos la nota si es muy larga para no romper la tabla
            nota_preview = (fila[3][:47] + "...") if len(fila[3]) > 50 else fila[3]
            print(f"{fila[0]:<12} | {fila[1]:<30} | {nota_preview:<50} | {fila[4]}")
        print(f"\n✅ Total: {len(resultados)} convocatorias encontradas.")
    else:
        print(f"❌ No se han publicado convocatorias en los últimos {dias} días.")

def exportar_excel(resultados, nombre_archivo="oposiciones_asturias.xlsx"):
    """
    Crea un archivo Excel profesional (.xlsx) en el Escritorio del usuario.
    Incluye estilos, colores, auto-ajuste de columnas e hipervínculos clicables.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Convocatorias Asturias"

    # Estilo de encabezados: Fondo azul, texto blanco y negrita
    encabezados = ["Fecha", "Ayuntamiento", "Título completo", "Nota turno", "Enlace"]
    ws.append(encabezados)
    for col_num, encabezado in enumerate(encabezados, 1):
        celda = ws.cell(row=1, column=col_num)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        celda.alignment = Alignment(horizontal="center")

    # Insertar datos y configurar hipervínculos
    for fila in resultados:
        ws.append([fila[0], fila[1], fila[2], fila[3], ""])
        row_idx = ws.max_row
        enlace_celda = ws.cell(row=row_idx, column=5)
        enlace_celda.value = "Abrir BOE"
        enlace_celda.hyperlink = fila[4]
        enlace_celda.font = Font(color="0000FF", underline="single")

    # Auto-ajustar el ancho de las columnas según el contenido
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_length + 2, 100) # Límite de 100

    # Aplicar un color de fondo alterno a las filas para mejorar la lectura (filas cebra)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if row[0].row % 2 == 0:
            for cell in row:
                cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    # Guardado automático en el Escritorio
    escritorio = os.path.join(os.path.expanduser("~"), "Desktop")
    ruta_final = os.path.join(escritorio, nombre_archivo)
    wb.save(ruta_final)
    print(f"📂 Archivo guardado con éxito en: {ruta_final}")

# -----------------------------------------------------------------------------
# PUNTO DE ENTRADA DEL SCRIPT
# -----------------------------------------------------------------------------
if __name__ == "__main__":
    DIAS_BUSQUEDA = 15
    resultados = buscar_oposiciones_asturias(dias=DIAS_BUSQUEDA)
    mostrar_tabla(resultados, DIAS_BUSQUEDA)

    if resultados:
        opcion = input("\n¿Exportar resultados a Excel? (s/n): ").strip().lower()
        if opcion == "s":
            exportar_excel(resultados)
        else:
            print("ℹ️ Exportación omitida.")
