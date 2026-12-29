import os
import random
from datetime import date, timedelta
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_SALIDA_DEFAULT = os.path.join(BASE_DIR, "data_demo", "erp_facturas_sucias_demo.xlsx")


def generar_erp_demo(ruta_salida: str = RUTA_SALIDA_DEFAULT, seed: int = 42) -> str:
    """Genera un lote ERP sintético con anomalías controladas para auditoría de calidad."""
    random.seed(seed)
    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ERP_Facturas"
    ws.append([
        "Factura_ID",
        "NIT",
        "Cliente",
        "Fecha_Emision",
        "Fecha_Vencimiento",
        "Subtotal_GTQ",
        "IVA_GTQ",
        "Total_GTQ",
    ])

    clientes = [
        ("1045210-1", "Distribuidora Tikal S.A."),
        ("2089341-4", "Comercial Atitlán S.A."),
        ("3091822-7", "Industrias Quetzal S.A."),
        ("4012763-2", "Logística Pacaya S.A."),
        ("5078419-8", "Importadora Ceiba S.A."),
    ]

    base = date(2026, 10, 1)
    filas = []

    for i in range(1, 31):
        fac_id = f"FEL-ERP-{i:04d}"
        nit, cliente = random.choice(clientes)
        f_emi = base + timedelta(days=random.randint(0, 60))
        f_ven = f_emi + timedelta(days=30)
        subtotal = round(random.uniform(1200.0, 25000.0), 2)
        iva = round(subtotal * 0.12, 2)
        total = round(subtotal + iva, 2)
        filas.append([fac_id, nit, cliente, f_emi.isoformat(), f_ven.isoformat(), subtotal, iva, total])

    # Inyectar anomalías reproducibles para auditoría
    # 1. Duplicado de Factura_ID
    filas.append(list(filas[2]))
    # 2. NIT inválido
    filas[4][1] = "NIT-INVALIDO"
    # 3. Nulo / vacío en Cliente
    filas[7][2] = None
    # 4. Fecha vencimiento anterior a emisión
    filas[10][4] = "2026-09-01"
    # 5. Descuadre matemático Subtotal + IVA != Total
    filas[14][7] = round(filas[14][7] + 350.00, 2)
    # 6. Monto negativo
    filas[19][5] = -1500.00
    filas[19][7] = -1680.00

    for fila in filas:
        ws.append(fila)

    wb.save(ruta_salida)
    print(f"[OK] Lote ERP demo generado: {ruta_salida} ({len(filas)} filas)")
    return ruta_salida


if __name__ == "__main__":
    generar_erp_demo()