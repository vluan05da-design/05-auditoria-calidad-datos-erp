import json
import os
from typing import Dict, List
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from src.auditor_calidad import HallazgoFila


def exportar_reportes_auditoria(
    hallazgos: List[HallazgoFila],
    resumen: Dict[str, int],
    ruta_excel: str,
    ruta_json: str,
) -> None:
    os.makedirs(os.path.dirname(ruta_excel), exist_ok=True)
    os.makedirs(os.path.dirname(ruta_json), exist_ok=True)

    payload = {
        "resumen_calidad": resumen,
        "hallazgos": [
            {
                "fila_excel": h.fila_excel,
                "factura_id": h.factura_id,
                "nit": h.nit,
                "cliente": h.cliente,
                "total_gtq": h.total_gtq,
                "severidad": h.severidad,
                "reglas_fallidas": h.reglas_fallidas,
            }
            for h in hallazgos
        ],
    }
    with open(ruta_json, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)

    wb = openpyxl.Workbook()
    ws_res = wb.active
    ws_res.title = "Resumen_KPIs"
    ws_res.views.sheetView[0].showGridLines = False

    fill_hdr = PatternFill("solid", fgColor="1F4E78")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws_res["A1"] = "AUDITORÍA DE CALIDAD DE DATOS ERP — GRUPO COMERCIAL MAYA S.A."
    ws_res["A1"].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")

    ws_res.cell(3, 1, "Indicador").fill = fill_hdr
    ws_res.cell(3, 1).font = font_hdr
    ws_res.cell(3, 2, "Valor").fill = fill_hdr
    ws_res.cell(3, 2).font = font_hdr

    for idx, (k, v) in enumerate(resumen.items(), start=4):
        c1 = ws_res.cell(idx, 1, k)
        c2 = ws_res.cell(idx, 2, v)
        c1.border = borde
        c2.border = borde
        c2.alignment = Alignment(horizontal="right")

    ws_res.column_dimensions["A"].width = 30
    ws_res.column_dimensions["B"].width = 16

    ws_hal = wb.create_sheet("Hallazgos_Detalle")
    ws_hal.views.sheetView[0].showGridLines = False
    headers = ["Fila", "Factura_ID", "NIT", "Cliente", "Total_GTQ", "Severidad", "Reglas_Fallidas"]
    for c_i, h_txt in enumerate(headers, start=1):
        cell = ws_hal.cell(1, c_i, h_txt)
        cell.fill = fill_hdr
        cell.font = font_hdr
        cell.border = borde

    for r_i, h in enumerate(hallazgos, start=2):
        vals = [h.fila_excel, h.factura_id, h.nit, h.cliente, h.total_gtq, h.severidad, ", ".join(h.reglas_fallidas)]
        for c_i, val in enumerate(vals, start=1):
            cell = ws_hal.cell(r_i, c_i, val)
            cell.border = borde
            if c_i == 5:
                cell.number_format = "#,##0.00"

    for col_idx, ancho in enumerate([10, 16, 16, 28, 16, 13, 45], start=1):
        ws_hal.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = ancho

    wb.save(ruta_excel)