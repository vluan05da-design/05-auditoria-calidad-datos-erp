import json
from generar_datos_demo import generar_erp_demo
from src.auditor_calidad import auditar_erp
from src.reporte_auditoria import exportar_reportes_auditoria


def test_detecta_anomalias_inyectadas(tmp_path):
    entrada = tmp_path / "erp.xlsx"
    generar_erp_demo(str(entrada), seed=42)

    hallazgos, resumen = auditar_erp(str(entrada))
    assert resumen["total_filas"] == 31
    assert resumen["duplicados"] >= 1
    assert resumen["nit_invalido"] >= 1
    assert resumen["nulos_obligatorios"] >= 1
    assert resumen["fechas_inconsistentes"] >= 1
    assert resumen["descuadre_matematica"] >= 1
    assert resumen["montos_invalidos"] >= 1
    assert len(hallazgos) >= 6


def test_exporta_excel_y_json(tmp_path):
    entrada = tmp_path / "erp.xlsx"
    excel_out = tmp_path / "auditoria.xlsx"
    json_out = tmp_path / "hallazgos.json"

    generar_erp_demo(str(entrada), seed=42)
    hallazgos, resumen = auditar_erp(str(entrada))
    exportar_reportes_auditoria(hallazgos, resumen, str(excel_out), str(json_out))

    assert excel_out.exists()
    assert json_out.exists()
    data = json.loads(json_out.read_text(encoding="utf-8"))
    assert "resumen_calidad" in data
    assert len(data["hallazgos"]) == len(hallazgos)