import json
import os
from datetime import datetime
from google import genai
from google.genai import types
import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from PIL import Image

client = genai.Client(api_key=os.environ.get("GEMINI_API_KEY", "COLOCA_TU_API_KEY_AQUI"))
archivo_excel = "registro_fallas.xlsx"

# Estilos visuales profesionales
estilo_encabezado = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
relleno_encabezado = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
borde_fino = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

def aplicar_formato_profesional(hoja):
    # Anchos ideales por columna
    anchos = {"A": 19, "B": 25, "C": 35, "D": 12, "E": 40, "F": 48, "G": 24}
    for col, ancho in anchos.items():
        hoja.column_dimensions[col].width = ancho

    # Dar estilo a la fila 1 (Encabezados)
    hoja.row_dimensions[1].height = 28
    for celda in hoja[1]:
        celda.font = estilo_encabezado
        celda.fill = relleno_encabezado
        celda.alignment = Alignment(horizontal="center", vertical="center")
        celda.border = borde_fino

    # Dar estilo y ajuste de texto a todas las filas de datos
    for fila in hoja.iter_rows(min_row=2):
        for celda in fila:
            celda.border = borde_fino
            if celda.column_letter in ["A", "D", "G"]:
                celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                celda.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            # Colorear la urgencia automáticamente
            if celda.column_letter == "D":
                valor = str(celda.value).lower()
                if "alto" in valor or "alta" in valor:
                    celda.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    celda.font = Font(bold=True, color="9C0006")
                elif "medio" in valor or "media" in valor:
                    celda.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    celda.font = Font(bold=True, color="9C6500")
                elif "bajo" in valor or "baja" in valor:
                    celda.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    celda.font = Font(bold=True, color="006100")

if not os.path.exists(archivo_excel):
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Fallas"
    hoja.append(["Fecha y Hora", "Equipo", "Falla", "Urgencia", "Causa Probable", "Accion Recomendada", "Evidencia Visual"])
    aplicar_formato_profesional(hoja)
    libro.save(archivo_excel)

esquema_salida = types.GenerateContentConfig(
    response_mime_type="application/json",
    response_schema={
        "type": "OBJECT",
        "properties": {
            "Equipo": {"type": "STRING"},
            "Falla": {"type": "STRING"},
            "Urgencia": {"type": "STRING"},
            "Causa_Probable": {"type": "STRING"},
            "Accion_Recomendada": {"type": "STRING"}
        },
        "required": ["Equipo", "Falla", "Urgencia", "Causa_Probable", "Accion_Recomendada"]
    }
)

print("=== ASISTENTE INDUSTRIAL INTEGRAL (FORMATO AUTOMATICO EN EXCEL) ===")
print("Comandos: escribe la falla | 'foto' para imagen | 'resumen' para informe | 'salir' para cerrar.\n")

while True:
    entrada = input("Escribe reporte, 'foto', 'resumen' o 'salir': ")
    
    if entrada.lower() == "salir":
        print("Cerrando sistema...")
        break
        
    if entrada.lower() == "resumen":
        print("Leyendo registros de Excel y redactando informe ejecutivo...")
        libro = openpyxl.load_workbook(archivo_excel)
        hoja = libro.active
        filas = list(hoja.iter_rows(values_only=True))
        
        if len(filas) <= 1:
            print("Aun no hay fallas registradas en el Excel.\n")
            continue
            
        registros_texto = ""
        for fila in filas[1:]:
            registros_texto += f"- Fecha: {fila[0]} | Equipo: {fila[1]} | Falla: {fila[2]} | Urgencia: {fila[3]} | Accion: {fila[5]}\n"
            
        prompt_resumen = f"""Eres un supervisor de mantenimiento industrial y electricidad.
Redacta un Informe Ejecutivo de Guardia profesional, claro y listo para enviar por correo o WhatsApp basado en estos registros:

{registros_texto}

Incluye:
1. Resumen general de novedades (total de incidencias y cuantas son criticas/altas).
2. Detalle de prioridades inmediatas.
3. Recomendaciones generales para el proximo turno."""

        res_informe = client.models.generate_content(
            model="models/gemini-3.5-flash-lite",
            contents=prompt_resumen
        )
        
        print("\n" + "=" * 55)
        print(res_informe.text)
        print("=" * 55 + "\n")
        
        with open("informe_guardia.txt", "w", encoding="utf-8") as f:
            f.write(res_informe.text)
        print("Copia guardada tambien en tu escritorio como 'informe_guardia.txt'.\n")
        continue

    ruta_foto = None
    if entrada.lower() == "foto":
        ruta_foto = input("Arrastra la foto aqui o escribe su nombre (ej. tablero.jpg): ").strip('"')
        
        if not os.path.exists(ruta_foto):
            print("No encuentro esa imagen. Verifica el nombre o arrastra el archivo.\n")
            continue
            
        nota = input("Nota extra opcional (o presiona Enter para analizar solo la imagen): ")
        print("Analizando imagen con Gemini Vision...")
        
        imagen = Image.open(ruta_foto)
        prompt_foto = f"""Eres un ingeniero senior de mantenimiento industrial y electricidad.
Analiza esta imagen tecnica (puede ser un tablero electrico, placa de motor, equipo dañado o medicion).
Extrae:
1. Equipo afectado (incluye datos de placa, modelo o amperaje si son visibles)
2. Descripcion corta de la falla o estado observado en la foto
3. Nivel de Urgencia (Bajo, Medio, Alto)
4. Causa Probable
5. Accion Recomendada para el tecnico
Nota adicional del operario: {nota}"""

        response = client.models.generate_content(
            model="models/gemini-3.5-flash-lite",
            contents=[imagen, prompt_foto],
            config=esquema_salida
        )
    else:
        print("Analizando falla y generando diagnostico tecnico...")
        prompt_texto = f"""Eres un ingeniero senior especialista en mantenimiento industrial y electricidad.
Analiza el siguiente reporte de falla y extrae:
1. Equipo afectado
2. Descripcion corta de la falla
3. Nivel de Urgencia (Bajo, Medio, Alto)
4. Causa Probable (explicacion tecnica breve y directa)
5. Accion Recomendada (pasos inmediatos de revision o seguridad para el tecnico)

Reporte: {entrada}"""

        response = client.models.generate_content(
            model="models/gemini-3.5-flash-lite",
            contents=prompt_texto,
            config=esquema_salida
        )
    
    datos = json.loads(response.text)
    fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    libro = openpyxl.load_workbook(archivo_excel)
    hoja = libro.active
    
    if ruta_foto:
        hoja.append([
            fecha_actual,
            datos["Equipo"],
            datos["Falla"],
            datos["Urgencia"],
            datos["Causa_Probable"],
            datos["Accion_Recomendada"],
            ""
        ])
        fila_actual = hoja.max_row
        hoja.row_dimensions[fila_actual].height = 100
        
        img_excel = ExcelImage(ruta_foto)
        img_excel.width = 145
        img_excel.height = 120
        hoja.add_image(img_excel, f"G{fila_actual}")
    else:
        hoja.append([
            fecha_actual,
            datos["Equipo"],
            datos["Falla"],
            datos["Urgencia"],
            datos["Causa_Probable"],
            datos["Accion_Recomendada"],
            "Sin imagen"
        ])
        fila_actual = hoja.max_row
        hoja.row_dimensions[fila_actual].height = 75

    aplicar_formato_profesional(hoja)
    libro.save(archivo_excel)
    
    print("\n--- DIAGNOSTICO REGISTRADO EN EXCEL ---")
    print(f"Equipo: {datos['Equipo']} | Urgencia: {datos['Urgencia']}")
    print(f"Falla/Estado: {datos['Falla']}")
    print(f"Causa Probable: {datos['Causa_Probable']}")
    print(f"Accion Recomendada: {datos['Accion_Recomendada']}")
    print("-" * 50)
