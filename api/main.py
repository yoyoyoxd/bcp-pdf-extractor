"""
xtrae — API FastAPI v1
Endpoint principal: POST /procesar → devuelve Excel categorizado
"""

from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse, HTMLResponse
from fastapi.middleware.cors import CORSMiddleware
import tempfile, shutil, os, sys
from pathlib import Path

# Agregar el parser al path
sys.path.insert(0, str(Path(__file__).parent.parent))
from parser.bcp_parser import parsear_bcp

app = FastAPI(title="xtrae API", version="1.0.0")

# CORS — permite que el frontend llame a la API
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Ruta del frontend
web_path = Path(__file__).parent.parent / "web"


@app.get("/", response_class=HTMLResponse)
def frontend():
    """Sirve el frontend HTML."""
    html_file = web_path / "index.html"
    if html_file.exists():
        return HTMLResponse(content=html_file.read_text(encoding="utf-8"))
    return HTMLResponse(content="<h1>Frontend no encontrado</h1>", status_code=404)


@app.post("/procesar")
async def procesar_pdf(
    pdf: UploadFile = File(..., description="PDF del estado de cuenta BCP"),
    password: str = Form(default="", description="Contraseña del PDF (DNI o RUC)")
):
    """
    Recibe un PDF del BCP, lo procesa y devuelve un Excel categorizado.
    El PDF se elimina inmediatamente después de procesarlo.
    """

    # Validar que es PDF
    if not pdf.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Solo se aceptan archivos PDF.")

    # Validar tamaño máximo (20 MB)
    MAX_SIZE = 20 * 1024 * 1024
    contenido = await pdf.read()
    if len(contenido) > MAX_SIZE:
        raise HTTPException(status_code=400, detail="El PDF es demasiado grande (máx. 20 MB).")

    # Guardar PDF en directorio temporal
    tmp_dir = tempfile.mkdtemp(prefix="xtrae_")
    pdf_path = os.path.join(tmp_dir, "estado_cuenta.pdf")
    excel_path = os.path.join(tmp_dir, "resultado.xlsx")

    try:
        with open(pdf_path, "wb") as f:
            f.write(contenido)

        # Procesar con el parser BCP
        resultado = parsear_bcp(
            pdf_path=pdf_path,
            password=password,
            output_path=excel_path
        )

        # Eliminar PDF inmediatamente (cumplimiento Ley 29733)
        os.remove(pdf_path)

        # Verificar errores
        if resultado["errores"] and not resultado["movimientos"]:
            error_msg = resultado["errores"][0]
            if "contraseña" in error_msg.lower() or "password" in error_msg.lower():
                raise HTTPException(status_code=401, detail="Contraseña incorrecta.")
            elif "BCP" in error_msg:
                raise HTTPException(status_code=422, detail="El PDF no parece ser un estado de cuenta del BCP.")
            else:
                raise HTTPException(status_code=422, detail=error_msg)

        if not resultado["excel_path"] or not os.path.exists(excel_path):
            raise HTTPException(status_code=500, detail="Error generando el Excel.")

        # Nombre descriptivo para el archivo descargado
        n_movimientos = len(resultado["movimientos"])
        nombre_excel = f"xtrae_{pdf.filename.replace('.pdf','')}.xlsx"

        return FileResponse(
            path=excel_path,
            filename=nombre_excel,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            background=None
        )

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error interno: {str(e)}")
    finally:
        # Limpiar archivos temporales después de enviar
        try:
            if os.path.exists(pdf_path):
                os.remove(pdf_path)
        except Exception:
            pass


@app.get("/health")
def health():
    return {"status": "ok", "version": "1.0.0", "producto": "xtrae"}
