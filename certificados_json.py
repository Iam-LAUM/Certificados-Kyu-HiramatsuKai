"""
Generador de certificados - Karate / Kobudo (desde JSON)

- Lee los alumnos de postulados.json (en lugar del Excel).
- Elige la plantilla según "modalidad":
      karate -> Certificadoska.pptx      kobudo -> CertificadosKo.pptx
- Genera un PDF por alumno en individual/karate o individual/kobudo.
- Une todos los PDF en certificados_generados/certificados_completos.pdf.

Formato de postulados.json:

[
  {
    "nombre": "ALUMNO EJEMPLO",
    "cinturon": "Amarillo",
    "modalidad": "KarateDo",
    "reg": "KZD-KTD-000",
    "gra": "7mo",
    "d": "5",
    "m": "4",
    "ano": "2025",
    "instructor": "",
    "instructor2": ""
  }
]
"""

import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from PyPDF2 import PdfMerger

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE_DIR = Path(__file__).resolve().parent
JSON_FILE = BASE_DIR / "postulados.json"
PPTX_KARATE = BASE_DIR / "Certificadoska.pptx"
PPTX_KOBUDO = BASE_DIR / "CertificadosKo.pptx"
OUTPUT_DIR = BASE_DIR / "certificados_generados"
FINAL_PDF = OUTPUT_DIR / "certificados_completos.pdf"

FIELDS = ("nombre", "cinturon", "modalidad", "reg", "gra",
          "d", "m", "ano", "instructor", "instructor2")
REQUIRED = tuple(f for f in FIELDS if not f.startswith("instructor"))


def clean(value):
    """Convierte un valor de JSON a texto limpio (sin None)."""
    return "" if value is None else str(value).strip()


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


def validate_students(students):
    """Devuelve (validos, omitidos) y avisa de los que tengan campos vacíos."""
    valid, omitted = [], []
    for number, student in enumerate(students, 1):
        missing = [f for f in REQUIRED if not student[f]]
        if not missing:
            valid.append(student)
            continue

        if student["nombre"]:
            who, label = f"de {student['nombre']}", student["nombre"]
        else:
            who, label = f"del alumno #{number}", f"alumno #{number}"
        print(f"El certificado {who} no se pudo generar porque tiene {missing_text(missing)}.")
        omitted.append({"nombre": label, "faltan": missing})
    return valid, omitted


def read_students():
    """Devuelve los alumnos de postulados.json."""
    if not JSON_FILE.exists():
        print(f"✗ No se encuentra: {JSON_FILE.name}")
        return []

    data = json.loads(JSON_FILE.read_text(encoding="utf-8"))
    if isinstance(data, dict):
        data = data.get("alumnos", [])

    students = [{f: clean(s.get(f)) for f in FIELDS} for s in data]
    return students


def template_for(student):
    return PPTX_KOBUDO if "kobu" in student["modalidad"].lower() else PPTX_KARATE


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


def make_certificates(students):
    root = OUTPUT_DIR / "individual"
    folders = {"karate": root / "karate", "kobudo": root / "kobudo"}
    for folder in [root, *folders.values()]:
        folder.mkdir(parents=True, exist_ok=True)
        for old in [*folder.glob("*.pptx"), *folder.glob("*.pdf")]:
            old.unlink(missing_ok=True)          # evitar archivos de corridas viejas

    work_dir = tempfile.mkdtemp()                # PPTX temporales
    certificates = []
    for number, student in enumerate(students, 1):
        try:
            template = template_for(student)
            group = "kobudo" if template == PPTX_KOBUDO else "karate"

            prs = Presentation(template)
            values = {f"{{{{{f}}}}}": student[f] for f in FIELDS if f != "modalidad"}
            values["{{cinturón}}"] = student["cinturon"]    # plantilla de Kobudo
            if group == "kobudo":                           # kobudo no lleva instructor
                values["{{instructor}}"] = values["{{instructor2}}"] = ""
            replace_placeholders(prs, values)

            safe_name = re.sub(r"[-\s]+", "_", re.sub(r"[^\w\s-]", "", student["nombre"]))
            base = f"{number:03d}_{safe_name}"
            pptx_path = Path(work_dir) / f"{base}.pptx"
            prs.save(pptx_path)

            certificates.append({"nombre": student["nombre"],
                                 "grupo": group,
                                 "pptx": str(pptx_path),
                                 "pdf": str(folders[group] / f"{base}.pdf")})
            print(f"✓ [{number}] {student['nombre']} - {student['modalidad']}")
        except Exception as e:
            print(f"✗ {student['nombre']}: {e}")
    return certificates, work_dir


def ppts_to_pdf(certificates):
    """Convierte cada PPTX a PDF con PowerPoint (Windows)."""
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


def merge_pdfs(pdfs, output):
    merger = PdfMerger()
    try:
        for pdf in pdfs:
            merger.append(pdf)
        merger.write(output)
    finally:
        merger.close()
    return output


def run():
    for template in (PPTX_KARATE, PPTX_KOBUDO):
        if not template.exists():
            print(f"✗ No se encuentra la plantilla: {template.name}")
            return

    students = read_students()
    if not students:
        print(f"✗ No hay alumnos en {JSON_FILE.name}")
        return

    valid, omitted = validate_students(students)
    print(f"\n✓ Alumnos a procesar: {len(valid)}\n")
    if not valid:
        print("✗ No hay certificados para generar")
        return

    certificates, work_dir = make_certificates(valid)
    try:
        pdfs = ppts_to_pdf(certificates)
        if not pdfs:
            print("✗ No se generó ningún PDF")
            return
        final = merge_pdfs(pdfs, FINAL_PDF)
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)   # borrar PPTX temporales

    karate_total = sum(c["grupo"] == "karate" for c in certificates)
    print("\n" + "=" * 60)
    print("✅ PROCESO COMPLETADO")
    print("=" * 60)
    print(f"📁 Karate: {karate_total} PDF | Kobudo: {len(certificates) - karate_total} PDF")
    print(f"📄 PDF final: {final} ({len(pdfs)} páginas)")
    print_omitted(omitted)


if __name__ == "__main__":
    run()
    input("\nPresiona ENTER para salir...")
