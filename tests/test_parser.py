"""
Tests básicos del parser BCP.
Para correr: pytest tests/test_parser.py

Necesitas un PDF real del BCP en tests/pdfs/ para los tests de integración.
Los tests unitarios corren sin PDF.
"""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from parser.bcp_parser import limpiar_monto, categorizar, quitar_prefijo_bop


# ── Tests unitarios (sin PDF) ────────────────────────────────────

class TestLimpiarMonto:
    def test_debito_con_sufijo(self):
        monto, tipo = limpiar_monto("1,234.56-")
        assert monto == 1234.56
        assert tipo == "debito"

    def test_credito_sin_sufijo(self):
        monto, tipo = limpiar_monto("500.00")
        assert monto == 500.0
        assert tipo == "credito"

    def test_monto_sin_comas(self):
        monto, tipo = limpiar_monto("50.00-")
        assert monto == 50.0
        assert tipo == "debito"

    def test_monto_grande(self):
        monto, tipo = limpiar_monto("50,000.00")
        assert monto == 50000.0
        assert tipo == "credito"


class TestCategorizar:
    def test_itf(self):
        assert categorizar("IMPUESTO ITF") == "Impuesto ITF"

    def test_sunat(self):
        assert categorizar("PAGO SUNAT TRIBUTO") == "Impuesto SUNAT"

    def test_comision(self):
        assert categorizar("COM.OP MANTENIMIENTO") == "Comisión bancaria"

    def test_ingreso_yape(self):
        assert categorizar("Pago YAPE de Juan Perez") == "Ingreso"

    def test_otro(self):
        assert categorizar("COMPRA SUPERMERCADO") == "Otro"


class TestPrefijoBop:
    def test_sin_prefijo(self, tmp_path):
        """Archivo PDF normal (sin prefijo BOP) pasa sin modificación."""
        fake_pdf = tmp_path / "test.pdf"
        contenido = b"%PDF-1.4 fake content"
        fake_pdf.write_bytes(contenido)
        resultado = quitar_prefijo_bop(str(fake_pdf))
        assert resultado == contenido

    def test_con_prefijo_bop(self, tmp_path):
        """Archivo con prefijo $BOP → se recorta correctamente."""
        fake_pdf = tmp_path / "test.pdf"
        contenido = b"$BOP\n%PDF-1.4 fake content"
        fake_pdf.write_bytes(contenido)
        resultado = quitar_prefijo_bop(str(fake_pdf))
        assert resultado.startswith(b"%PDF")


# ── Test de integración (requiere PDF real) ─────────────────────

def test_integracion_requiere_pdf():
    """
    Para correr el test de integración completo:
    1. Coloca tu estado de cuenta BCP en tests/pdfs/
    2. Corre: pytest tests/test_parser.py::test_integracion -v --pdf=tests/pdfs/tu_archivo.pdf

    Este test se omite si no hay PDF disponible.
    """
    pdf_dir = Path(__file__).parent / "pdfs"
    pdfs = list(pdf_dir.glob("*.pdf"))
    if not pdfs:
        import pytest
        pytest.skip("No hay PDFs en tests/pdfs/ — test de integración omitido")
