# Asistente Industrial Multimodal con Google Gemini & Python

Sistema automatizado en Python que integra la **API de Google Gemini** (`google-genai`) para procesar reportes de mantenimiento industrial (texto e imágenes de campo), diagnosticar causas probables, asignar prioridades y generar reportes ejecutivos en Excel de forma automática.

## Funcionalidades Principales
* **Extracción Estructurada (JSON):** Uso de `response_schema` para garantizar salidas limpias y estandarizadas (Equipo, Falla, Urgencia, Causa Probable y Acción Recomendada).
* **Visión Artificial Multimodal:** Análisis automático de fotografías de tableros eléctricos, motores y averías mediante `Pillow` y Gemini Vision, incrustando la evidencia visual en la hoja de cálculo.
* **Automatización en Excel:** Creación y formateo dinámico con `OpenPyXL` (semáforo visual de urgencia, ajuste de celdas y encabezados corporativos).
* **Generador de Informes Ejecutivos:** Lectura automática del historial de fallas para redactar resúmenes gerenciales de guardia listos para enviar.

## Tecnologías Utilizadas
* **Lenguaje:** Python 3
* **Inteligencia Artificial:** Google Gemini API (`google-genai`)
* **Procesamiento de Datos e Imágenes:** `openpyxl`, `Pillow`

## Cómo ejecutarlo
1. Clona este repositorio e instala las dependencias:
   ```bash
   pip install google-genai openpyxl pillow
   ```
2. Configura tu clave de Google AI Studio en las variables de entorno de tu sistema (`GEMINI_API_KEY`).
3. Ejecuta el asistente:
   ```bash
   python asistente_mantenimiento.py
   ```
