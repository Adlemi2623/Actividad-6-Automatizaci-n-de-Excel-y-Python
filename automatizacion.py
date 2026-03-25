import os
import pandas as pd
from docx import Document
from datetime import datetime

# ==============================
# DATOS DE LOS ALUMNOS (10 alumnos, 5 materias)
# ==============================
datos = [
    ["Aguiar Nuño America Mariely", 8, 7, 9, 8, 7],
    ["Benitez González Luis Angel Yuren", 6, 5, 6, 7, 6],
    ["Bonilla Navidad Carlos Jared Adhiat", 9, 9, 8, 10, 9],
    ["Calderón Godinez Adam Rafael", 5, 6, 4, 5, 6],
    ["Camacho Espinosa Alberto", 7, 8, 7, 6, 7],
    ["Carrillo Cariño Oliver", 6, 5, 6, 7, 5],
    ["Cedano García Lizeth", 10, 9, 10, 9, 10],
    ["Ceniceros Carrillo Moises Guadalupe", 4, 5, 6, 4, 5],
    ["Delgado Nuñez Adlemi", 7, 6, 7, 8, 6],
    ["González Barragan Brandon Uriel", 8, 7, 6, 7, 8],
]

columnas = ["Alumno", "Español", "Matemáticas", "Ciencias", "Historia", "Inglés"]
df = pd.DataFrame(datos, columns=columnas)

# Calcular promedio
df["Promedio"] = df.iloc[:, 1:].mean(axis=1).round(2)

# Guardar Excel
df.to_excel("calificaciones.xlsx", index=False)
print("✅ Archivo calificaciones.xlsx generado.")

# Crear carpeta para cartas si no existe
os.makedirs("cartas", exist_ok=True)

# ==============================
# CARGAR PLANTILLA Y GENERAR CARTAS
# ==============================
plantilla_path = "PLANTILLA DE DOCUMENTO DE CLIFICACIONESA.docx"

for _, fila in df.iterrows():
    alumno = fila["Alumno"]
    promedio = fila["Promedio"]
    fecha_actual = datetime.now().strftime("%d/%m/%Y")

    # Cargar plantilla
    doc = Document(plantilla_path)

    # 1. Reemplazar fecha
    for para in doc.paragraphs:
        if "FECHA:" in para.text:
            para.text = f"FECHA: {fecha_actual}"
            break

    # 2. Rellenar nombre
    for para in doc.paragraphs:
        if "Nombre:" in para.text:
            para.text = f"Nombre: {alumno}"
            break

    # 3. Rellenar tabla (asumiendo que es la primera)
    tabla = doc.tables[0]
    fila_tabla = tabla.rows[1].cells
    fila_tabla[0].text = alumno

    materias = ["Español", "Matemáticas", "Ciencias", "Historia", "Inglés"]
    for idx, materia in enumerate(materias, start=1):
        fila_tabla[idx].text = str(fila[materia])

    # Promedio en la última columna (col 6)
    fila_tabla[6].text = str(promedio)

    # 4. Actualizar checkboxes
    if promedio >= 6:
        nuevo_satisfactorio = "(✔) Desempeño académico satisfactorio"
        nuevo_proceso = "( ) Desempeño académico en proceso de mejora"
    else:
        nuevo_satisfactorio = "( ) Desempeño académico satisfactorio"
        nuevo_proceso = "(✔) Desempeño académico en proceso de mejora"

    for para in doc.paragraphs:
        if "(✔) Desempeño académico satisfactorio" in para.text:
            para.text = para.text.replace("(✔) Desempeño académico satisfactorio", nuevo_satisfactorio)
        if "( ) Desempeño académico en proceso de mejora" in para.text:
            para.text = para.text.replace("( ) Desempeño académico en proceso de mejora", nuevo_proceso)

    # 5. Guardar documento
    nombre_archivo = alumno.replace(" ", "_") + ".docx"
    ruta_guardado = os.path.join("cartas", nombre_archivo)
    doc.save(ruta_guardado)

print(f"✅ Se generaron {len(df)} cartas en la carpeta 'cartas/'.")