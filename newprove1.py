"""
Generador de certificados - Karate / Kobudo
- Lee la hoja SHEET del Excel y la columna "modalidad" de cada alumno:
      Karate -> Certificadoska.pptx     Kobudo -> CertificadosKo.pptx
- Genera un PDF por alumno (los PPTX son temporales y no se entregan).
- Une todos los PDF en uno solo: certificados_generados/certificados_completos.pdf
"""

import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

import pandas as pd
from pptx import Presentation
from PyPDF2 import PdfMerger

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# ============================================
# CONFIGURACIÓN
# ============================================

EXCEL_FILE = "DB-postulados.xlsx"
SHEET = "karate"                              # Única hoja del Excel a leer
PPTX_KARATE = "Certificadoska.pptx"
PPTX_KOBUDO = "CertificadosKo.pptx"
OUTPUT_DIR = "certificados_generados"
FINAL_PDF = os.path.join(OUTPUT_DIR, "certificados_completos.pdf")

FIELDS = ["nombre", "dojo", "cinturon", "modalidad", "reg",
          "gra", "d", "m", "ano", "instructor", "instructor2"]

# Campos obligatorios: todos menos instructor/instructor2 y dojo
# (ninguna plantilla tiene {{dojo}}).
REQUIRED = [f for f in FIELDS if f != "dojo" and not f.startswith("instructor")]


def clean(value):
    """Convierte un valor de Excel a texto limpio (sin NaN)."""
    return "" if pd.isna(value) else str(value).strip()


def missing_text(missing):
    """Texto del motivo: 'el campo cinturon vacío' o 'los campos ... vacíos'."""
    if len(missing) == 1:
        return f"el campo {missing[0]} vacío"
    return f"los campos {', '.join(missing)} vacíos"


def print_omitted(omitted):
    """Resumen final con los certificados que no se generaron y el motivo."""
    if not omitted:
        return
    print("\n" + "-" * 60)
    print(f"⚠ CERTIFICADOS OMITIDOS ({len(omitted)})")
    print("-" * 60)
    for item in omitted:
        print(f"• {item['nombre']}: tiene {missing_text(item['faltan'])}")


def validate_students(rows):
    """Devuelve (validos, omitidos) y avisa de los que tengan campos vacíos."""
    valid, omitted = [], []
    for number, data in enumerate(rows, 1):
        missing = [f for f in REQUIRED if not data[f]]
        if not missing:
            valid.append(data)
            continue

        if data["nombre"]:
            who, label = f"de {data['nombre']}", data["nombre"]
        else:
            who, label = f"del alumno #{number}", f"alumno #{number}"
        print(f"El certificado {who} no se pudo generar porque tiene {missing_text(missing)}.")
        omitted.append({"nombre": label, "faltan": missing})
    return valid, omitted


# --------------------------------------------
# 1. LEER EL EXCEL
# --------------------------------------------
def read_rows():
    """Lee la hoja del Excel y devuelve una lista de dicts con los alumnos."""
    raw = pd.read_excel(EXCEL_FILE, sheet_name=SHEET, header=None)
    header = next((i for i in range(min(10, len(raw)))
                   if "nombre" in [str(v).strip().lower() for v in raw.iloc[i]]), None)
    if header is None:
        print(f"⚠ La hoja '{SHEET}' no tiene columna 'nombre'")
        return []

    df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET, header=header)
    cols = {str(c).strip().lower(): c for c in df.columns}
    if "nombre" not in cols:
        return []

    rows = []
    for _, r in df.iterrows():
        data = {f: clean(r.get(cols[f])) if f in cols else "" for f in FIELDS}
        # Filtrar filas basura o sin nombre
        if data["nombre"] and "OJOOOO" not in data["nombre"]:
            rows.append(data)
    return rows


# --------------------------------------------
# 2. ELEGIR PLANTILLA SEGÚN "modalidad"
# --------------------------------------------
def template_for(data):
    return PPTX_KOBUDO if "kobu" in data["modalidad"].lower() else PPTX_KARATE


# --------------------------------------------
# 3. REEMPLAZAR PLACEHOLDERS CONSERVANDO FORMATO
# --------------------------------------------
def replace_placeholders(prs, values):
    """Reemplaza los placeholders manteniendo centrado, fuente, negrita, etc."""

    def replace_paragraph(paragraph):
        original = "".join(run.text for run in paragraph.runs)
        new = original
        for placeholder, value in values.items():
            new = new.replace(placeholder, str(value))
        if new != original and paragraph.runs:
            paragraph.runs[0].text = new          # conserva el formato del 1er run
            for run in paragraph.runs[1:]:
                run.text = ""

    def replace_frame(text_frame):
        for paragraph in text_frame.paragraphs:
            replace_paragraph(paragraph)

    def replace_shape(shape):
        if shape.has_text_frame:
            replace_frame(shape.text_frame)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    replace_frame(cell.text_frame)
        if hasattr(shape, "shapes"):               # formas agrupadas
            for child in shape.shapes:
                replace_shape(child)

    for slide in prs.slides:
        for shape in slide.shapes:
            replace_shape(shape)


# --------------------------------------------
# 4. CREAR UN CERTIFICADO POR ALUMNO
# --------------------------------------------
def make_certificates(rows):
    root = Path(OUTPUT_DIR) / "individual"
    folders = {"karate": root / "karate", "kobudo": root / "kobudo"}
    for folder in [root, *folders.values()]:
        folder.mkdir(parents=True, exist_ok=True)
        for old in list(folder.glob("*.pptx")) + list(folder.glob("*.pdf")):
            old.unlink(missing_ok=True)          # evitar archivos de corridas viejas

    work_dir = tempfile.mkdtemp()                # PPTX temporales
    certificates = []
    for number, data in enumerate(rows, 1):
        try:
            template = template_for(data)
            group = "kobudo" if template == PPTX_KOBUDO else "karate"

            prs = Presentation(template)
            values = {f"{{{{{f}}}}}": data[f] for f in FIELDS if f != "modalidad"}
            values["{{cinturón}}"] = data["cinturon"]    # plantilla de Kobudo
            if group == "kobudo":                        # los alumnos de kobudo no llevan instructor
                values["{{instructor}}"] = values["{{instructor2}}"] = ""
            replace_placeholders(prs, values)

            safe_name = re.sub(r"[-\s]+", "_", re.sub(r"[^\w\s-]", "", data["nombre"]))
            base = f"{number:03d}_{safe_name}"
            pptx_path = os.path.join(work_dir, base + ".pptx")
            prs.save(pptx_path)

            certificates.append({"nombre": data["nombre"],
                                 "modalidad": data["modalidad"],
                                 "grupo": group,
                                 "pptx": pptx_path,
                                 "pdf": str(folders[group] / (base + ".pdf"))})
            print(f"✓ [{number}] {data['nombre']} - {data['modalidad']}")
        except Exception as e:
            print(f"✗ {data['nombre']}: {e}")
    return certificates


# --------------------------------------------
# 5. CONVERTIR CADA PPTX A PDF (PowerPoint)
# --------------------------------------------
def ppts_to_pdf(certificates):
    import win32com.client

    app = win32com.client.Dispatch("PowerPoint.Application")
    close_app = app.Presentations.Count == 0      # solo cerrar si lo abrimos nosotros
    pdfs = []
    try:
        for cert in certificates:
            try:
                pptx = os.path.abspath(cert["pptx"])
                pdf = os.path.abspath(cert["pdf"])
                presentation = app.Presentations.Open(pptx, 0, 0, 0)
                presentation.SaveAs(pdf, 32)      # 32 = ppSaveAsPDF
                presentation.Saved = True
                presentation.Close()

                pdfs.append(pdf)
                print(f"✓ PDF: {os.path.basename(pdf)}")
            except Exception as e:
                print(f"✗ PDF {os.path.basename(cert['pptx'])}: {e}")
    finally:
        if close_app:
            app.Quit()
    return pdfs


# --------------------------------------------
# 6. UNIR TODOS LOS PDF EN UNO SOLO
# --------------------------------------------
def merge_pdfs(pdfs, output):
    merger = PdfMerger()
    try:
        for pdf in pdfs:
            merger.append(pdf)
        merger.write(output)
    finally:
        merger.close()
    return output


# --------------------------------------------
# 7. EJECUTAR TODO
# --------------------------------------------
def run():
    if not os.path.exists(EXCEL_FILE):
        print(f"✗ No se encuentra: {EXCEL_FILE}")
        return
    for template in (PPTX_KARATE, PPTX_KOBUDO):
        if not os.path.exists(template):
            print(f"✗ No se encuentra la plantilla: {template}")
            return

    rows = read_rows()
    if not rows:
        print(f"✗ No hay alumnos en la hoja '{SHEET}'")
        return

    valid, omitted = validate_students(rows)
    print(f"\n✓ Alumnos a procesar: {len(valid)}\n")
    if not valid:
        print("✗ No hay certificados para generar")
        return

    certificates = make_certificates(valid)
    work_dir = os.path.dirname(certificates[0]["pptx"]) if certificates else None
    try:
        pdfs = ppts_to_pdf(certificates)
        if not pdfs:
            print("✗ No se generó ningún PDF")
            return
        final = merge_pdfs(pdfs, FINAL_PDF)
    finally:
        if work_dir:
            shutil.rmtree(work_dir, ignore_errors=True)   # borrar PPTX temporales

    print("\n" + "=" * 60)
    print("✅ PROCESO COMPLETADO")
    print("=" * 60)
    karate_total = sum(c["grupo"] == "karate" for c in certificates)
    print(f"📁 Karate: {karate_total} PDF | Kobudo: {len(certificates) - karate_total} PDF")
    print(f"📄 PDF final: {os.path.abspath(final)} ({len(pdfs)} páginas)")
    print_omitted(omitted)


if __name__ == "__main__":
    run()
    input("\nPresiona ENTER para salir...")
