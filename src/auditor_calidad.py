import re
from dataclasses import dataclass
from datetime import date
from typing import Dict, List, Tuple
import openpyxl

NIT_REGEX = re.compile(r"^\d{6,9}-[\dK]$", re.IGNORECASE)


@dataclass
class HallazgoFila:
    fila_excel: int
    factura_id: str
    nit: str
    cliente: str
    total_gtq: float
    reglas_fallidas: List[str]
    severidad: str


def _parse_fecha(valor) -> date | None:
    if not valor:
        return None
    try:
        return date.fromisoformat(str(valor).strip()[:10])
    except ValueError:
        return None


def auditar_erp(ruta_excel: str) -> Tuple[List[HallazgoFila], Dict[str, int]]:
    """Ejecuta reglas de calidad de datos sobre la hoja ERP_Facturas."""
    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    ws = wb["ERP_Facturas"]

    vistos_id = set()
    hallazgos: List[HallazgoFila] = []
    resumen = {
        "total_filas": 0,
        "filas_limpias": 0,
        "filas_con_hallazgos": 0,
        "duplicados": 0,
        "nulos_obligatorios": 0,
        "nit_invalido": 0,
        "fechas_inconsistentes": 0,
        "descuadre_matematica": 0,
        "montos_invalidos": 0,
    }

    for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None for v in row):
            continue
        resumen["total_filas"] += 1
        fac_id, nit, cliente, f_emi_raw, f_ven_raw, sub_raw, iva_raw, tot_raw = row
        reglas: List[str] = []

        fac_str = str(fac_id).strip() if fac_id else ""
        nit_str = str(nit).strip() if nit else ""
        cli_str = str(cliente).strip() if cliente else ""

        if not fac_str or not cli_str or f_emi_raw is None or f_ven_raw is None:
            reglas.append("NULO_OBLIGATORIO")
            resumen["nulos_obligatorios"] += 1

        if fac_str:
            if fac_str in vistos_id:
                reglas.append("DUPLICADO_FACTURA_ID")
                resumen["duplicados"] += 1
            else:
                vistos_id.add(fac_str)

        if not NIT_REGEX.match(nit_str):
            reglas.append("NIT_FORMATO_INVALIDO")
            resumen["nit_invalido"] += 1

        f_emi = _parse_fecha(f_emi_raw)
        f_ven = _parse_fecha(f_ven_raw)
        if not f_emi or not f_ven or f_ven < f_emi:
            reglas.append("FECHA_INCONSISTENTE")
            resumen["fechas_inconsistentes"] += 1

        try:
            sub = float(sub_raw)
            iva = float(iva_raw)
            tot = float(tot_raw)
            if sub <= 0 or iva < 0 or tot <= 0:
                reglas.append("MONTO_NO_POSITIVO")
                resumen["montos_invalidos"] += 1
            if abs((sub + iva) - tot) > 0.05:
                reglas.append("DESCUADRE_IVA_TOTAL")
                resumen["descuadre_matematica"] += 1
        except (TypeError, ValueError):
            reglas.append("MONTO_NO_NUMERICO")
            resumen["montos_invalidos"] += 1
            tot = 0.0

        if reglas:
            resumen["filas_con_hallazgos"] += 1
            severidad = "ALTA" if any(x in reglas for x in ("DUPLICADO_FACTURA_ID", "DESCUADRE_IVA_TOTAL", "MONTO_NO_POSITIVO")) else "MEDIA"
            hallazgos.append(
                HallazgoFila(
                    fila_excel=r_idx,
                    factura_id=fac_str or "(VACÍO)",
                    nit=nit_str or "(VACÍO)",
                    cliente=cli_str or "(VACÍO)",
                    total_gtq=tot,
                    reglas_fallidas=reglas,
                    severidad=severidad,
                )
            )
        else:
            resumen["filas_limpias"] += 1

    return hallazgos, resumen
