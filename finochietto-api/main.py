from fastapi import FastAPI, HTTPException
from fastapi.responses import Response
from pydantic import BaseModel
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import io, re, os

app = FastAPI(title="Finochietto PPTX Generator")

TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "Tablero_Template.pptx")


# ── Modelo de datos ───────────────────────────────────────────────────────────

class KPIData(BaseModel):
    # Período
    PERIODO: str = "Mayo 2026"

    # E1 – Ingresos
    E1_INGRESOS: str        # ej: "$195 MM"
    E1_MIX_ASIST: str       # ej: "78"
    E1_MIX_INV: str         # ej: "8"
    E1_MIX_OTROS: str       # ej: "14"
    E1_PRESUP_ING: str      # ej: "$200 MM"
    E1_DESVIO_ING: str      # ej: "(-$5 MM)"

    # E2 – Resultado Operativo
    E2_RES_OP: str          # ej: "-12.0%"
    E2_PRESUP_RES_OP: str   # ej: "-8%"
    E2_DESVIO_RES_OP: str   # ej: "(-4 pp)"

    # E3 – Mix Medifé
    E3_PCT_MEDIFE: str      # ej: "35.0%"
    E3_META_MEDIFE: str     # ej: "40%"
    E3_DESVIO_MEDIFE: str   # ej: "(-5.0 pp)"

    # E4 – Desvío Real vs Presupuesto
    E4_DESVIO_PRESUP: str   # ej: "+2.1%"
    E4_PRESUP_DESV: str     # ej: "0%"
    E4_DESVIO_DESV: str     # ej: "(+2.1 pp)"

    # E5 – Cumplimiento de altas
    E5_CUMPL_ALTAS: str     # ej: "94%"

    # E6 – Giro de camas
    E6_GIRO_CAMAS: str      # ej: "1.9"
    E6_PRESUP_GIRO: str     # ej: "2.0"
    E6_DESVIO_GIRO: str     # ej: "-0.1"

    # E7 – Composición de costos
    E7_PCT_LABORAL: str     # ej: "57%"
    E7_PCT_TERC: str        # ej: "26%"
    E7_PCT_MED: str         # ej: "7%"
    E7_DESV_LAB: str        # ej: "(-1 pp)"
    E7_DESV_TERC: str       # ej: "(+1 pp)"
    E7_DESV_MED: str        # ej: "(0 pp)"

    # E8 – Ocupación crítica
    E8_OCUPACION: str       # ej: "91.5%"
    E8_SEM_PCT: str         # ej: "90"  (sin %, el template agrega %.)

    # Producción
    PROD_PCT_ROB: str       # ej: "1.8"
    PROD_CREC_ROB: str      # ej: "30.0"
    PROD_ING_ROB: str       # ej: "2.8"
    PROD_PCT_ALTA_COMP: str # ej: "3.2"
    PROD_OCUP_GEN: str      # ej: "91"
    PROD_CIRUGIAS: str      # ej: "1050"
    PROD_CONS_EMG: str      # ej: "4200"
    PROD_CONS_AMB: str      # ej: "4600"
    PROD_HEMODI: str        # ej: "1020"
    PROD_DIAS_IG: str       # ej: "240"
    PROD_DIAS_UTI: str      # ej: "210"

    # E9 – Dotación
    E9_DOTACION: str        # ej: "940"
    E9_PRESUP_DOT: str      # ej: "930"
    E9_DESVIO_DOT: str      # ej: "+10"

    # E10 – Calidad
    E10_SENALES: str        # ej: "3/3"
    E10_REINGRESOS: str     # ej: "5.8"
    E10_IIH: str            # ej: "0.25"
    E10_OBITOS: str         # ej: "1.2%"
    E10_SEM_COMPUESTO: str  # ej: "85"


# ── Lógica de reemplazo ───────────────────────────────────────────────────────

def _replace_in_run(run, mapping: dict):
    for placeholder, value in mapping.items():
        tag = "{{" + placeholder + "}}"
        if tag in run.text:
            run.text = run.text.replace(tag, str(value))


def replace_placeholders(prs: Presentation, mapping: dict):
    """Recorre todas las shapes (incluye groups y tables) y reemplaza placeholders."""
    def process_shapes(shapes):
        for shape in shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        _replace_in_run(run, mapping)
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                process_shapes(shape.shapes)
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                _replace_in_run(run, mapping)

    for slide in prs.slides:
        process_shapes(slide.shapes)


# ── Endpoints ─────────────────────────────────────────────────────────────────

@app.get("/health")
def health():
    return {"status": "ok", "template": os.path.exists(TEMPLATE_PATH)}


@app.post("/generate")
def generate_pptx(data: KPIData):
    if not os.path.exists(TEMPLATE_PATH):
        raise HTTPException(status_code=500, detail="Template no encontrado")

    prs = Presentation(TEMPLATE_PATH)
    replace_placeholders(prs, data.model_dump())

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)

    return Response(
        content=buf.read(),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": "attachment; filename=Tablero_Ejecutivo.pptx"}
    )
