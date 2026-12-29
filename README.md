# 05 — Auditoría y Calidad de Datos ERP (Data Quality)

Framework reproducible en Python para auditar lotes de facturación ERP (**Grupo Comercial Maya S.A.**, `seed=42`) antes de cargarlos a BI o cierre contable.

## Reglas evaluadas
* Unicidad de `Factura_ID` (detección de duplicados).
* Completitud de campos obligatorios (sin nulos).
* Formato de NIT guatemalteco.
* Coherencia de fechas (`Fecha_Vencimiento >= Fecha_Emision`).
* Cuadre matemático (`Subtotal + IVA == Total`) y montos positivos.

## Ejecución rápida
```bash
pip install -r requirements.txt
python generar_datos_demo.py
python -m src.main
python -m pytest -v