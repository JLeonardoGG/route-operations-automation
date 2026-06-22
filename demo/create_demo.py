from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
DEMO_DIR = ROOT / "demo"
RAW_DIR = DEMO_DIR / "gps_crudos"
TEMPLATE = DEMO_DIR / "plantilla_demo.xlsx"

UNITS = ("101", "102")
BASE = (19.432600, -99.133200)
HUB = (19.500000, -99.200000)
DESTINATION = (19.700000, -99.350000)


def create_template(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Reporte"

    labels = {
        3: "Salida Base Principal",
        4: "Arribo a Hub de Operaciones",
        5: "Inicio de Custodia",
        6: "Inicia Detencion",
        7: "Termina Detencion",
        10: "Inicia Pernocta",
        12: "Termina Pernocta",
        13: "Llegada a destino 1",
        17: "Inicio de regreso a base",
        19: "Arribo a Base Principal",
    }

    for block, unit in enumerate(UNITS):
        start = 1 + block * 4
        sheet.cell(1, start, f"PATRULLA {unit}")
        sheet.cell(1, start).font = Font(bold=True, color="FFFFFF")
        sheet.cell(1, start).fill = PatternFill("solid", fgColor="116B5F")
        sheet.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + 2)
        sheet.cell(2, start, datetime(2026, 6, 1))
        sheet.cell(2, start + 2, int(unit))
        for row, label in labels.items():
            if row == 13:
                sheet.cell(row, start, "Destino demo")
            sheet.cell(row, start + 2, label)
            for offset in range(3):
                cell = sheet.cell(row, start + offset)
                cell.fill = PatternFill("solid", fgColor="EAF3F1")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for row in range(20, 60):
            for offset in range(3):
                sheet.cell(row, start + offset).fill = PatternFill("solid", fgColor="FFFFFF")

    workbook.save(path)


def timestamp(day: date, hour: int, minute: int) -> str:
    dt = datetime.combine(day, datetime.min.time()) + timedelta(hours=hour, minutes=minute)
    return dt.strftime("%b %-d %-I:%M%p CDT")


def create_raw(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Telemetria"
    sheet.append(
        ["Vehículo", "Tiempo", "Estado", "Velocidad (km/h)", "Latitud", "Longitud", "Ubicación"]
    )
    day = date(2026, 6, 1)
    points = [
        (7, 30, "Vehículo detenido", 0, *BASE, "Base Principal"),
        (7, 40, "Comenzó movimiento", 35, 19.450000, -99.150000, "En ruta"),
        (8, 10, "Terminó movimiento", 0, *HUB, "Hub de Operaciones"),
        (8, 20, "Vehículo detenido", 0, *HUB, "Hub de Operaciones"),
        (8, 45, "Comenzó movimiento", 42, 19.530000, -99.230000, "Inicio de ruta"),
        (10, 30, "Terminó movimiento", 0, *DESTINATION, "Destino demo, MEX"),
        (11, 15, "Comenzó movimiento", 0, *DESTINATION, "Destino demo, MEX"),
        (11, 30, "Comenzó movimiento", 38, 19.620000, -99.270000, "Regreso"),
        (13, 0, "Terminó movimiento", 0, *BASE, "Base Principal"),
        (13, 20, "Vehículo detenido", 0, *BASE, "Base Principal"),
    ]
    for hour, minute, state, speed, lat, lon, location in points:
        sheet.append(
            ["PATRULLA 101", timestamp(day, hour, minute), state, speed, lat, lon, location]
        )
    workbook.save(path)


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    create_template(TEMPLATE)
    create_raw(RAW_DIR / "telemetria_demo_101.xlsx")
    print(f"Plantilla demo: {TEMPLATE}")
    print(f"Telemetria demo: {RAW_DIR}")


if __name__ == "__main__":
    main()
