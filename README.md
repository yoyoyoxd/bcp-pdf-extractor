# 📄 BCP PDF Extractor — Parser de Estado de Cuenta del BCP para Python

![Python](https://img.shields.io/badge/Python-3.10%2B-blue?logo=python)
![License](https://img.shields.io/badge/License-MIT-green)
![Status](https://img.shields.io/badge/Status-Active-brightgreen)
![BCP](https://img.shields.io/badge/Banco-BCP%20Per%C3%BA-005b9e)

**Parser especializado para extraer y categorizar automáticamente los movimientos del estado de cuenta del Banco de Crédito del Perú (BCP) desde PDF a Excel.**

> 🇵🇪 Hecho en Lima, Perú · Optimizado para el formato real del BCP (cuenta corriente y ahorro)

---

## ¿Qué hace?

El BCP envía los estados de cuenta en PDF protegido con contraseña (tu DNI o RUC). Las herramientas genéricas de PDF→Excel no respetan el formato real del BCP y producen resultados ilegibles.

Este parser:

- ✅ Abre el PDF protegido con contraseña
- ✅ Detecta y elimina el prefijo `$BOP` que usa el BCP internamente
- ✅ Extrae **fecha, descripción, débito, crédito y saldo** de cada movimiento
- ✅ Categoriza automáticamente cada transacción (Ingreso, Comisión bancaria, ITF, SUNAT, Transferencia, etc.)
- ✅ Genera un **Excel con 3 hojas**: Dashboard visual, Transacciones limpias y Resumen por categoría
- ✅ Los débitos salen como **valores negativos** para que el saldo cuadre correctamente

### Antes vs Después

| PDF del BCP | Excel generado |
|---|---|
| Texto plano ilegible, protegido con contraseña | Tabla estructurada con columnas: Fecha, Descripción, Débito (negativo), Crédito, Saldo, Categoría |
| Sin categorización | Categorización automática por tipo de movimiento |
| Sin resumen | Dashboard con KPIs, gráficos de barras y línea de saldo |

---

## Instalación

```bash
git clone https://github.com/tu-usuario/bcp-pdf-extractor.git
cd bcp-pdf-extractor
pip install -r requirements.txt
```

---

## Uso rápido

### Como script (línea de comandos)

```bash
python parser/bcp_parser.py ruta/a/tu/estado_cuenta.pdf
```

Te pedirá la contraseña (tu DNI o RUC). El Excel se genera en la misma carpeta que el PDF.

```bash
# También puedes pasar la contraseña como argumento:
python parser/bcp_parser.py estado_cuenta.pdf 12345678
```

### Como módulo Python

```python
from parser.bcp_parser import parsear_bcp

resultado = parsear_bcp(
    pdf_path="mi_estado_cuenta.pdf",
    password="12345678",          # tu DNI o RUC
    output_path="resultado.xlsx"  # opcional
)

print(f"Movimientos extraídos: {len(resultado['movimientos'])}")
print(f"Excel generado: {resultado['excel_path']}")

# Acceder a los datos
for mov in resultado['movimientos'][:5]:
    print(mov)
# {'Fecha': '01/04/2026', 'Descripción': 'YAPE...', 'Débito': -50.0, 'Crédito': 0.0, 'Saldo': 1234.56, 'Categoría': 'Transferencia saliente'}
```

### Como API web (FastAPI)

```bash
uvicorn api.main:app --port 8000 --reload
```

Abre `http://localhost:8000` → interfaz web para subir el PDF y descargar el Excel.

O usa el endpoint directamente:

```bash
curl -X POST http://localhost:8000/procesar \
  -F "pdf=@estado_cuenta.pdf" \
  -F "password=12345678" \
  --output resultado.xlsx
```

---

## Estructura del Excel generado

### Hoja 1: Dashboard
- KPIs: Total Ingresos, Total Egresos, Balance Neto
- Gráfico de barras horizontales: Top egresos por categoría
- Gráfico de barras: Top ingresos por categoría
- Gráfico de línea: Evolución del saldo en el tiempo

### Hoja 2: Transacciones
| Fecha | Descripción | Débito | Crédito | Saldo | Categoría |
|---|---|---|---|---|---|
| 01/04/2026 | IMPUESTO ITF | -0.37 | 0 | 27,863.59 | Impuesto ITF |
| 02/04/2026 | ABONO YAPE | 0 | 500.00 | 28,363.59 | Ingreso |

> Los débitos son **negativos** para que `Saldo = Saldo_anterior + Débito + Crédito` cuadre correctamente.

### Hoja 3: Resumen por Categoría
| Categoría | Total Débito | Total Crédito | Transacciones |
|---|---|---|---|
| Ingreso | 0 | 1,287,828.98 | 89 |
| Otro | -198,432.10 | 0 | 203 |
| Comisión bancaria | -1,240.50 | 0 | 45 |

---

## Categorías detectadas automáticamente

| Categoría | Ejemplos de transacciones |
|---|---|
| Ingreso | ABONO, DEPOSITO, YAPE recibido, TRAN.CTAS.TERC |
| Comisión bancaria | COM.OP, MANTENIMIENTO, PORTES, COBRO |
| Impuesto ITF | IMPUESTO ITF |
| Impuesto SUNAT | SUNAT, IGV, RENTA, ONP, ESSALUD, AFP |
| Transferencia saliente | TRAN.CEL, PAGO INTERBANCARIO, CCI, PLIN |
| Pago proveedor | PAGO A, FACTURA, BOLETA |
| Tarjeta crédito | PAGO TC, CARGO TC, VISA |
| Préstamo | CUOTA PREST, CREDITO BCP |
| Otro | Todo lo que no cae en las categorías anteriores |

---

## Compatibilidad

Probado con estados de cuenta del BCP en formato:
- ✅ **Cuenta Corriente** (formato principal soportado)
- ✅ **Cuenta de Ahorros**
- ⚠️ **Tarjeta de crédito** — estructura diferente, soporte parcial
- ❌ **PDFs escaneados (imagen)** — requiere OCR, no incluido en esta versión

Formatos de fecha detectados: `DD-MM` (el BCP usa este formato internamente).

---

## Contexto técnico: ¿Por qué fue necesario este parser?

El PDF del BCP tiene particularidades que rompen los convertidores genéricos:

1. **Prefijo `$BOP`**: el BCP agrega bytes antes del header `%PDF`, lo que hace que pdfplumber falle al abrir el archivo directamente
2. **Layout basado en texto, no en tablas**: las coordenadas de los datos no siguen un patrón tabular estándar
3. **Formato de fecha `DD-MM`**: sin año explícito en cada línea
4. **Débitos con sufijo `-`**: `1,234.56-` indica débito en lugar de usar columnas separadas
5. **Protección por contraseña**: DNI (persona natural) o RUC (empresa)

---

## Contribuir

¿Tu estado de cuenta del BCP tiene un formato diferente y el parser no lo reconoce?

1. Abre un [Issue](../../issues) describiendo el problema
2. Si puedes, incluye el texto extraído del PDF (sin datos personales reales)
3. Los PRs son bienvenidos — especialmente para nuevos formatos o bancos

---

## Privacidad

- El parser corre **100% local** en tu máquina — ningún dato sale de tu computadora
- Si usas la API web (`api/main.py`), el PDF se elimina del servidor inmediatamente después de procesarse
- **Nunca subas PDFs reales a este repositorio** (están en `.gitignore`)

---

## ¿No quieres instalarlo tú mismo?

Estoy construyendo una versión web donde solo subes el PDF y descargas el Excel en segundos.

**→ [Próximamente en xtrae.lat](https://xtrae.lat)** · Sin instalación · Sin configuración · S/5 por PDF

---

## Licencia

MIT © 2026 Jheferson Soto — Lima, Perú

---

*Si este proyecto te fue útil, una ⭐ en GitHub ayuda mucho 🙏*
