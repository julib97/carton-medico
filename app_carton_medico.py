import os
import io
import re
from flask import Flask, request, render_template_string, send_file
from openpyxl import load_workbook
from openpyxl.worksheet.page import PageMargins
import fitz  # PyMuPDF
import tempfile
import subprocess




from flask import Flask, request, render_template_string, send_file
from openpyxl import load_workbook
import fitz  # PyMuPDF

app = Flask(__name__)

# ========== HTML SENCILLO (después si querés le copiamos el CSS lindo del otro servidor) ==========
PAGE = """
<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Cartón médico - Autocompletado</title>
</head>
<body style="font-family: system-ui, sans-serif; background:#0f172a; color:#e5e7eb;">
  <div style="max-width:800px;margin:40px auto;padding:24px;border-radius:16px;background:#111827;">
    <h1 style="margin-top:0;">Cartón médico – Autocompletar desde Historia Clínica (PDF)</h1>
    <p>Subir la historia clínica en PDF y el servidor va a rellenar automáticamente algunos datos en la plantilla <b>Cartón médico.xlsx</b>.</p>

    {% if error %}
      <div style="margin:12px 0;padding:12px;border-radius:8px;background:rgba(248,113,113,.15);border:1px solid rgba(248,113,113,.6);">
        <b>Error:</b> {{ error }}
      </div>
    {% endif %}

    <form method="post" action="/generar" enctype="multipart/form-data">
      <label>Historia clínica (PDF):
        <input type="file" name="pdf" accept="application/pdf" required>
      </label>
      <br><br>
      <button type="submit" style="padding:10px 16px;border-radius:10px;border:none;
              background:linear-gradient(180deg,#22d3ee,#38bdf8);color:#022c22;font-weight:600;cursor:pointer;">
        Generar cartón médico
      </button>
    </form>

    <p style="font-size:12px;color:#9ca3af;margin-top:20px;">
      El archivo generado será un <b>.xlsx</b> que podés abrir e imprimir en LibreOffice Calc.
    </p>
  </div>
</body>
</html>
"""

# ========== PARSEAR TEXTO DEL PDF ==========

def extraer_texto_pdf(file_storage):
    """Devuelve TODO el texto del PDF como string."""
    with fitz.open(stream=file_storage.read(), filetype="pdf") as doc:
        partes = []
        for page in doc:
            partes.append(page.get_text())
    return "\n".join(partes)

def parsear_historia_clinica(texto):
    """
    Saca:
    - nombre_completo
    - hc
    - dni
    - edad
    Devuelve dict con esas keys (pueden ser None si no se encuentran).
    """
    data = {
        "nombre_completo": None,
        "hc": None,
        "dni": None,
        "edad": None,
        "peso": None,

        # acá más adelante agregamos: diagnostico, estadio, etc.
    }

    lineas = [l.strip() for l in texto.splitlines() if l.strip()]

    for i, linea in enumerate(lineas):
        # Nombre del paciente: en tu PDF es "Paciente" en una línea, y EN LA SIGUIENTE el nombre
        if linea.upper() == "PACIENTE" and i + 1 < len(lineas):
            data["nombre_completo"] = lineas[i + 1].strip()

        # HC: aparece como "HC:" y la línea siguiente tiene el número
        if linea.startswith("HC:") and i + 1 < len(lineas):
            candidato = lineas[i + 1].strip()
            # evitar que agarre "Documento..." por si acaso
            if not candidato.upper().startswith("DOCUMENTO"):
                data["hc"] = candidato

        # DNI: "Documento DNI 32310083"
        m_dni = re.search(r"Documento\s+DNI\s+(\d+)", linea, re.IGNORECASE)
        if m_dni:
            data["dni"] = m_dni.group(1)

        # Edad: "Edad" en una línea y en la siguiente "39 años"
        if linea.upper() == "EDAD" and i + 1 < len(lineas):
            m_edad = re.search(r"(\d+)", lineas[i + 1])
            if m_edad:
                data["edad"] = int(m_edad.group(1))

        # Peso corporal: aparece como "Peso corporal" y en la línea siguiente el valor
        if "peso corporal" in linea.lower() and i + 1 < len(lineas):
            m_peso = re.search(r"(\d+(?:[.,]\d+)?)", lineas[i+1])
            if m_peso:
                data["peso"] = float(m_peso.group(1).replace(",", "."))

    return data

def separar_apellido_nombre(nombre_completo):
    """
    Dado algo tipo 'LUDUEÑA CLAUDIA ESTEFANIA'
    devuelve ('LUDUEÑA', 'CLAUDIA ESTEFANIA')
    Si no se puede, todo va a Apellido.
    """
    if not nombre_completo:
        return None, None
    partes = nombre_completo.strip().split()
    if len(partes) == 1:
        return partes[0], ""
    apellido = partes[0]
    nombre = " ".join(partes[1:])
    return apellido, nombre

# ========== LLENAR PLANTILLA CARTÓN MÉDICO ==========

def completar_carton_medico(datos):
    """
    Abre 'Cartón médico.xlsx' (mismo directorio), rellena algunos campos en la hoja 'Frente'
    y devuelve el contenido del xlsx como bytes.
    """
    base_dir = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(base_dir, "Cartón médico.xlsx")

    if not os.path.exists(template_path):
        raise FileNotFoundError(f"No se encontró la plantilla Cartón médico.xlsx en {template_path}")

    wb = load_workbook(template_path)
    # === Márgenes en CERO para que el PDF salga sin bordes ===
    margins = PageMargins(
        left=0,   # margen izquierdo
        right=0,  # margen derecho
        top=0,    # margen superior
        bottom=0, # margen inferior
        header=0,
        footer=0
    )

    # Aplicar esos márgenes a todas las hojas (Frente y Dorso)
    for hoja in wb.worksheets:
        hoja.page_margins = margins
    ws_f = wb["Frente"]  # hoja Frente

    nombre_completo = datos.get("nombre_completo")
    hc = datos.get("hc")
    dni = datos.get("dni")
    edad = datos.get("edad")

    apellido, nombre = separar_apellido_nombre(nombre_completo)

    # celdas según la plantilla que miramos:
    # C9:F9  → Apellido
    # C10:F10 → Nombre
    # I9:J9  → Edad
    # (más cosas las vamos agregando luego)

    if apellido:
        ws_f["C9"] = apellido
    if nombre:
        ws_f["C10"] = nombre
    if edad is not None:
        ws_f["I9"] = edad
            # Peso corporal
        # Peso corporal
    peso = datos.get("peso")
    if peso is not None:
        ws_f["I10"] = f"{peso} kg"



    # Podríamos guardar HC y DNI en algún lugar del frente o dorso.
    # Por ahora los dejamos solo impresos en la parte superior de Dorso si definimos dónde:
    ws_d = wb["Dorso"]
    

    # Guardar a un buffer en memoria
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ========== RUTAS FLASK ==========

@app.route("/", methods=["GET"])
def home():
    return render_template_string(PAGE, error=None)

@app.route("/generar", methods=["POST"])
def generar():
    file = request.files.get("pdf")
    if not file or not file.filename.lower().endswith(".pdf"):
        return render_template_string(PAGE, error="Subí un archivo PDF válido.")

    # 1) Leer texto del PDF
    texto = extraer_texto_pdf(file)

    # 2) Parsear datos relevantes
    datos = parsear_historia_clinica(texto)

    # 3) Completar la plantilla en XLSX (en memoria)
    try:
        xlsx_bytes = completar_carton_medico(datos)
    except FileNotFoundError as e:
        return render_template_string(PAGE, error=str(e))

    # 4) Convertir ese XLSX a PDF con LibreOffice en modo headless
    try:
        pdf_bytes = xlsx_a_pdf_con_libreoffice(xlsx_bytes)
    except Exception as e:
        # Si algo falla, mostramos error en la página
        return render_template_string(
            PAGE,
            error=f"Error al convertir a PDF con LibreOffice: {e}"
        )

    # 5) Enviar el PDF como descarga
    nombre_archivo = "Carton_medico.pdf"
    return send_file(
        pdf_bytes,
        as_attachment=True,
        download_name=nombre_archivo,
        mimetype="application/pdf"
    )

def xlsx_a_pdf_con_libreoffice(xlsx_bytes):
    """
    Recibe un BytesIO con el XLSX,
    lo guarda en un archivo temporal,
    llama a LibreOffice en modo headless para convertir a PDF
    y devuelve otro BytesIO con el PDF.
    """
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "carton_temp.xlsx")
        pdf_path = os.path.join(tmpdir, "carton_temp.pdf")

        # Guardar XLSX en disco
        with open(xlsx_path, "wb") as f:
            f.write(xlsx_bytes.getvalue())

        # Ruta al ejecutable de LibreOffice.
        # Si 'soffice' no está en el PATH, podés poner la ruta completa, por ejemplo:
        # soffice_path = r"C:\Program Files\LibreOffice\program\soffice.exe"
        # Ruta del ejecutable de LibreOffice (ajustada para Windows)
        soffice_path = r"C:\Program Files\LibreOffice\program\soffice.exe"



        # Llamar a LibreOffice en modo headless
        cmd = [
            soffice_path,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", tmpdir,
            xlsx_path,
        ]

        resultado = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

        if resultado.returncode != 0 or not os.path.exists(pdf_path):
            raise RuntimeError("No se pudo convertir el XLSX a PDF con LibreOffice.")

        # === Recortar márgenes del PDF usando fitz ===
        doc = fitz.open(pdf_path)

        # margen a recortar (en milímetros)
        margen_mm = 30  # podés subirlo a 8-10 si querés aún menos borde
        margen_pt = margen_mm * 72.0 / 25.4  # conversión mm -> puntos

                # === Recortar márgenes del PDF usando fitz, por página ===
        # Márgenes en mm para cada página (índice 0 = página 1, índice 1 = página 2)
        # Cambiá estos valores a gusto:
        margen_pag1_mm = 30   # página 1
        margen_pag2_mm = 20   # página 2
        margen_default_mm = 5  # por si hubiera más páginas

        def mm_a_pt(mm):
            return mm * 72.0 / 25.4

                # === Recortar márgenes del PDF usando fitz, por página ===

        # Configuración de márgenes por página (en mm)
        # PÁGINA 1 → recorte total (ya te quedó perfecto)
        margen_pag1_mm = 30  

        # PÁGINA 2 → recortar SOLO los costados
        margen_left_right_pag2_mm = 40  # ajustá este valor si querés más o menos recorte
        # No tocamos el margen superior ni inferior en esta página

        def mm_to_pt(mm):
            return mm * 72.0 / 25.4

                # === Recortar márgenes del PDF usando fitz, por página ===

        # ----- CONFIGURACIÓN DE MÁRGENES (en mm) -----
        # Página 1 (ya te quedaba bien):
        margen1_left  = 28
        margen1_right = 28
        margen1_top   = 33
        margen1_bottom= 33

        # Página 2 (AHORA TOTALMENTE PERSONALIZABLE):
        margen2_left   = 47   # modificá este
        margen2_right  = 47  # modificá este
        margen2_top    = 17   # modificá este
        margen2_bottom = 17   # modificá este

        # Conversor mm -> puntos PDF
        def mm_to_pt(mm):
            return mm * 72.0 / 25.4

        for i, page in enumerate(doc):
            rect = page.rect

            if i == 0:   # ====== PÁGINA 1 ======
                nuevo = fitz.Rect(
                    rect.x0 + mm_to_pt(margen1_left),
                    rect.y0 + mm_to_pt(margen1_top),
                    rect.x1 - mm_to_pt(margen1_right),
                    rect.y1 - mm_to_pt(margen1_bottom)
                )

            elif i == 1: # ====== PÁGINA 2 ======
                nuevo = fitz.Rect(
                    rect.x0 + mm_to_pt(margen2_left),
                    rect.y0 + mm_to_pt(margen2_top),
                    rect.x1 - mm_to_pt(margen2_right),
                    rect.y1 - mm_to_pt(margen2_bottom)
                )

            else:        # Páginas extra (por si acaso)
                nuevo = rect

            page.set_cropbox(nuevo)




        pdf_bytes = io.BytesIO()
        doc.save(pdf_bytes)
        doc.close()
        pdf_bytes.seek(0)
        return pdf_bytes



if __name__ == "__main__":
    print(">> Servidor Cartón médico en http://127.0.0.1:5001")
    app.run(host="0.0.0.0", port=5001, debug=False)
