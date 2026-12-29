import logging
import os
from src.auditor_calidad import auditar_erp
from src.reporte_auditoria import exportar_reportes_auditoria

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RUTA_ENTRADA = os.path.join(BASE_DIR, "data_demo", "erp_facturas_sucias_demo.xlsx")
RUTA_EXCEL = os.path.join(BASE_DIR, "output_demo", "Auditoria_Calidad_ERP.xlsx")
RUTA_JSON = os.path.join(BASE_DIR, "output_demo", "hallazgos_auditoria.json")


def ejecutar() -> None:
    logger.info("Iniciando auditoría de calidad de datos ERP...")
    hallazgos, resumen = auditar_erp(RUTA_ENTRADA)
    exportar_reportes_auditoria(hallazgos, resumen, RUTA_EXCEL, RUTA_JSON)

    tasa_limpieza = (resumen["filas_limpias"] / max(resumen["total_filas"], 1)) * 100
    logger.info(
        "Filas: %d | Limpias: %d (%.1f%%) | Hallazgos: %d",
        resumen["total_filas"],
        resumen["filas_limpias"],
        tasa_limpieza,
        resumen["filas_con_hallazgos"],
    )
    logger.info("Reportes generados en output_demo/")


if __name__ == "__main__":
    ejecutar()