from __future__ import annotations

import copy
import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


# Coordenadas sinteticas para la demostracion publica. En un despliegue real se
# cargarian desde configuracion local, nunca desde el repositorio.
BASE = (19.432600, -99.133200)
HUB = (19.500000, -99.200000)

BASE_RADIUS_M = 650
HUB_RADIUS_M = 900
HUB_TIGHT_RADIUS_M = 350

DATA_START_ROW = 21
STOP_ESTADIA_MIN = 30
STOP_PERNOCTA_MIN = 360
MIN_VALID_STOP_MIN = 5
MIN_ROUTE_MINUTES = 20
STOP_MERGE_GAP_MIN = 5
STOP_MERGE_RADIUS_M = 5_000
DESTINATION_DISTANCE_RATIO = 0.97
DESTINATION_DISTANCE_TOLERANCE_M = 25_000
DATE_NUMBER_FORMAT = "mm-dd-yy"
TIME_NUMBER_FORMAT = "[$-F400]h:mm:ss\\ AM/PM"

MONTHS_EN = {
    "Jan": 1,
    "Feb": 2,
    "Mar": 3,
    "Apr": 4,
    "May": 5,
    "Jun": 6,
    "Jul": 7,
    "Aug": 8,
    "Sep": 9,
    "Oct": 10,
    "Nov": 11,
    "Dec": 12,
}

MONTHS_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}

STATE_NAMES = {
    "AGS": "AGUASCALIENTES",
    "BC": "BAJA CALIFORNIA",
    "BCN": "BAJA CALIFORNIA",
    "BCS": "BAJA CALIFORNIA SUR",
    "CAM": "CAMPECHE",
    "CHP": "CHIAPAS",
    "CHH": "CHIHUAHUA",
    "COA": "COAHUILA",
    "COL": "COLIMA",
    "DIF": "CDMX",
    "DUR": "DURANGO",
    "GUA": "GUANAJUATO",
    "GRO": "GUERRERO",
    "HID": "HIDALGO",
    "JAL": "JALISCO",
    "MEX": "ESTADO DE MEXICO",
    "MIC": "MICHOACÁN",
    "MOR": "MORELOS",
    "NAY": "NAYARIT",
    "NLE": "NUEVO LEÓN",
    "OAX": "OAXACA",
    "PUE": "PUEBLA",
    "QUE": "QUERÉTARO",
    "ROO": "QUINTANA ROO",
    "SLP": "SAN LUIS POTOSÍ",
    "SIN": "SINALOA",
    "SON": "SONORA",
    "TAB": "TABASCO",
    "TAM": "TAMAULIPAS",
    "TLA": "TLAXCALA",
    "VER": "VERACRUZ",
    "YUC": "YUCATÁN",
    "ZAC": "ZACATECAS",
}

KNOWN_PATROLS = {
    "101",
    "102",
    "103",
    "104",
    "105",
    "106",
}

TIME_RE = re.compile(r"([A-Z][a-z]{2})\s+(\d{1,2})\s+(\d{1,2}):(\d{2})(AM|PM)\s+\w+")
PATROL_MARKER_RE = re.compile(r"(?:--|PATRULLA[\s_\-]*)(\d{3})(?=\D|$)", re.IGNORECASE)
PATROL_NUMBER_RE = re.compile(r"(?<!\d)(\d{3})(?!\d)")


@dataclass(frozen=True)
class RawPoint:
    patrol: str
    dt: datetime
    state: str
    speed: float
    lat: float | None
    lon: float | None
    location: str
    row_number: int

    @property
    def in_base(self) -> bool:
        text = self.location.upper()
        if "BASE PRINCIPAL" in text:
            return True
        return self.distance_to(BASE) <= BASE_RADIUS_M

    @property
    def in_hub(self) -> bool:
        text = self.location.upper()
        if "HUB" in text:
            return True
        return self.distance_to(HUB) <= HUB_RADIUS_M

    @property
    def in_hub_tight(self) -> bool:
        text = self.location.upper()
        if "HUB" in text:
            return True
        return self.distance_to(HUB) <= HUB_TIGHT_RADIUS_M

    def distance_to(self, coord: tuple[float, float]) -> float:
        if self.lat is None or self.lon is None:
            return float("inf")
        return haversine_m(self.lat, self.lon, coord[0], coord[1])


@dataclass(frozen=True)
class StopSpan:
    start: RawPoint
    end: RawPoint | None

    @property
    def minutes(self) -> float:
        if self.end is None:
            return 0
        return max(0.0, (self.end.dt - self.start.dt).total_seconds() / 60)

    @property
    def midpoint_distance(self) -> float:
        if self.start.lat is None or self.start.lon is None:
            return -1
        return self.start.distance_to(HUB)


@dataclass
class ReportEvent:
    dt: datetime
    label: str
    destination: str = ""


@dataclass
class CustodyTrip:
    patrol: str
    salida_base: RawPoint | None
    arribo_hub: RawPoint | None
    inicio_custodia: RawPoint
    llegada_destino: StopSpan | None
    arribo_base: RawPoint | None
    stops: list[StopSpan]

    def events(self) -> list[ReportEvent]:
        output: list[ReportEvent] = []
        if self.salida_base:
            output.append(ReportEvent(self.salida_base.dt, "Salida Base Principal"))
        if self.arribo_hub:
            output.append(ReportEvent(self.arribo_hub.dt, "Arribo a Hub de Operaciones"))
        output.append(ReportEvent(self.inicio_custodia.dt, "Inicio de Custodía"))

        destination_span = self.llegada_destino
        destination_distance = destination_span.midpoint_distance if destination_span else 0
        for stop in self.stops:
            if (
                destination_span
                and destination_span.end
                and stop.start.dt > destination_span.end.dt
            ):
                continue
            if destination_span and stop.start.dt == destination_span.start.dt:
                output.append(
                    ReportEvent(
                        stop.start.dt,
                        "Llegada a destino 1",
                        destination_label(stop.start),
                    )
                )
                if stop.end:
                    output.append(ReportEvent(stop.end.dt, "Inicio de regreso a base"))
                continue

            if not should_include_stop(stop, destination_distance):
                continue

            if stop.end is None:
                continue

            if stop.minutes >= STOP_PERNOCTA_MIN and crosses_night(stop.start.dt, stop.end.dt):
                output.append(ReportEvent(stop.start.dt, "Inicia Pernocta"))
                output.append(ReportEvent(stop.end.dt, "Termina Pernocta"))
            elif stop.minutes >= STOP_ESTADIA_MIN:
                output.append(ReportEvent(stop.start.dt, "Inicia Estadia (Mayor a 30 min)."))
                output.append(ReportEvent(stop.end.dt, "Termina Estadia (mayor a 30 min)."))
            else:
                output.append(ReportEvent(stop.start.dt, "Inicia Detención"))
                output.append(ReportEvent(stop.end.dt, "Termina Detención"))

        if self.arribo_base:
            output.append(ReportEvent(self.arribo_base.dt, "Arribo a Base Principal"))
        return sorted(output, key=lambda event: event.dt)


@dataclass
class CellFormat:
    style: object
    number_format: str
    alignment: object
    border: object
    fill: object
    font: object
    protection: object


@dataclass
class RowFormat:
    cells: list[CellFormat]
    height: float | None


@dataclass
class StyleCatalog:
    by_patrol: dict[str, dict[str, RowFormat]]
    generic: dict[str, RowFormat]

    def get(self, patrol: str, key: str) -> RowFormat | None:
        patrol_styles = self.by_patrol.get(patrol, {})
        return (
            patrol_styles.get(key)
            or self.generic.get(key)
            or self.generic.get("event_default")
        )


def haversine_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    radius = 6_371_000
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    d_phi = math.radians(lat2 - lat1)
    d_lam = math.radians(lon2 - lon1)
    a = math.sin(d_phi / 2) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(d_lam / 2) ** 2
    return radius * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def parse_float(value: object) -> float | None:
    if value in (None, "", "-"):
        return None
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return None


def parse_samsara_time(value: object, report_start: date, hour_adjustment: float = 0) -> datetime | None:
    if value is None:
        return None
    match = TIME_RE.fullmatch(str(value).strip())
    if not match:
        return None

    month_text, day_text, hour_text, minute_text, ampm = match.groups()
    month = MONTHS_EN[month_text]
    year = report_start.year
    if report_start.month >= 11 and month <= 2:
        year += 1

    hour = int(hour_text) % 12
    if ampm == "PM":
        hour += 12

    parsed = datetime(year, month, int(day_text), hour, int(minute_text))
    return parsed + timedelta(hours=hour_adjustment)


def extract_patrol(value: object) -> str | None:
    text = str(value or "")
    for match in PATROL_MARKER_RE.finditer(text):
        patrol = match.group(1)
        if patrol in KNOWN_PATROLS:
            return patrol
    for patrol in PATROL_NUMBER_RE.findall(text):
        if patrol in KNOWN_PATROLS:
            return patrol
    return None


def patrol_from_value(value: object, fallback: str) -> str | None:
    return extract_patrol(value) or extract_patrol(fallback)


def read_gps_files(
    files: Iterable[Path],
    report_start: date,
    hour_adjustment: float = 0,
) -> dict[str, list[RawPoint]]:
    by_patrol, _ = read_gps_files_with_summary(files, report_start, hour_adjustment)
    return by_patrol


def read_gps_files_with_summary(
    files: Iterable[Path],
    report_start: date,
    hour_adjustment: float = 0,
) -> tuple[dict[str, list[RawPoint]], list[dict[str, object]]]:
    by_patrol: dict[str, list[RawPoint]] = {}
    summaries: list[dict[str, object]] = []
    for file_path in files:
        file_points: dict[str, list[RawPoint]] = {}
        summary: dict[str, object] = {
            "file": file_path.name,
            "path": str(file_path),
            "status": "omitido",
            "message": "",
            "patrols": [],
            "points": 0,
            "first_time": "",
            "last_time": "",
        }

        if file_path.name.startswith("~$") or file_path.suffix.lower() != ".xlsx":
            summary["message"] = "No es un XLSX valido de entrada."
            summaries.append(summary)
            continue

        try:
            workbook = load_workbook(file_path, read_only=True, data_only=True)
        except Exception as exc:
            summary["status"] = "error"
            summary["message"] = f"No se pudo abrir: {exc}"
            summaries.append(summary)
            continue

        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        try:
            header = [str(cell).strip() if cell is not None else "" for cell in next(rows)]
        except StopIteration:
            summary["message"] = "El archivo esta vacio."
            summaries.append(summary)
            continue

        index = {name: pos for pos, name in enumerate(header)}
        required = {"Vehículo", "Tiempo", "Estado", "Velocidad (km/h)", "Latitud", "Longitud", "Ubicación"}
        if not required.issubset(index):
            missing = sorted(required - set(index))
            summary["message"] = f"No tiene columnas GPS requeridas: {', '.join(missing)}."
            summaries.append(summary)
            continue

        patrol: str | None = None
        for row_number, row in enumerate(rows, start=2):
            detected_patrol = patrol_from_value(row[index["Vehículo"]], file_path.name)
            if detected_patrol:
                patrol = detected_patrol
            if patrol is None:
                continue
            dt = parse_samsara_time(row[index["Tiempo"]], report_start, hour_adjustment)
            if dt is None:
                continue
            speed = parse_float(row[index["Velocidad (km/h)"]]) or 0.0
            lat = parse_float(row[index["Latitud"]])
            lon = parse_float(row[index["Longitud"]])
            point = RawPoint(
                patrol=patrol,
                dt=dt,
                state=str(row[index["Estado"]] or "").strip(),
                speed=speed,
                lat=lat,
                lon=lon,
                location=str(row[index["Ubicación"]] or "").strip(),
                row_number=row_number,
            )
            file_points.setdefault(patrol, []).append(point)

        if not file_points:
            summary["message"] = "No encontre puntos con patrulla y tiempo validos."
            summaries.append(summary)
            continue

        all_points = [point for points in file_points.values() for point in points]
        summary.update(
            {
                "status": "leido",
                "message": "",
                "patrols": sorted(file_points),
                "points": len(all_points),
                "first_time": min(point.dt for point in all_points).isoformat(sep=" ", timespec="minutes"),
                "last_time": max(point.dt for point in all_points).isoformat(sep=" ", timespec="minutes"),
            }
        )
        summaries.append(summary)

        for patrol, points in file_points.items():
            by_patrol.setdefault(patrol, []).extend(points)

    for patrol in by_patrol:
        by_patrol[patrol].sort(key=lambda point: (point.dt, point.row_number))
    return by_patrol, summaries


def detect_trips(points: list[RawPoint], report_start: date, report_end: date) -> list[CustodyTrip]:
    trips: list[CustodyTrip] = []
    if not points:
        return trips

    used_until = -1
    for candidate_index in custody_departure_indices(points):
        if candidate_index <= used_until:
            continue

        inicio = choose_inicio_custodia(points, candidate_index)
        if not (report_start <= inicio.dt.date() <= report_end):
            continue

        end_index = find_route_end(points, candidate_index)
        arribo_base = points[end_index] if end_index is not None else None

        arribo_hub_index = find_arribo_hub(points, candidate_index)
        arribo_hub = points[arribo_hub_index] if arribo_hub_index is not None else None
        salida_base = find_salida_base(points, arribo_hub_index or candidate_index)

        active_end = end_index if end_index is not None else len(points) - 1
        stops = [
            stop
            for stop in merge_related_stops(find_stops(points, candidate_index, active_end))
            if not is_base_stop(stop)
        ]
        destination = choose_destination_stop(stops)

        trips.append(
            CustodyTrip(
                patrol=inicio.patrol,
                salida_base=salida_base,
                arribo_hub=arribo_hub,
                inicio_custodia=inicio,
                llegada_destino=destination,
                arribo_base=arribo_base,
                stops=stops,
            )
        )
        used_until = active_end

    return trips


def custody_departure_indices(points: list[RawPoint]) -> list[int]:
    indices: list[int] = []
    in_visit = False
    visit_start = 0
    last_hub_index = 0

    for i, point in enumerate(points):
        if point.in_hub and not in_visit:
            in_visit = True
            visit_start = i
            last_hub_index = i
            continue
        if point.in_hub:
            last_hub_index = i
            continue

        if not in_visit:
            continue

        dwell_minutes = (points[last_hub_index].dt - points[visit_start].dt).total_seconds() / 60
        if dwell_minutes >= 5 and valid_route_after_departure(points, i):
            indices.append(i)
        in_visit = False

    filtered: list[int] = []
    last_dt: datetime | None = None
    for index in indices:
        if last_dt is None or points[index].dt - last_dt > timedelta(minutes=60):
            filtered.append(index)
            last_dt = points[index].dt
    return filtered


def valid_route_after_departure(points: list[RawPoint], start_index: int) -> bool:
    start_dt = points[start_index].dt
    max_distance = 0.0
    saw_base = False
    for point in points[start_index : min(start_index + 150, len(points))]:
        if point.dt - start_dt > timedelta(hours=3):
            break
        if point.in_base:
            saw_base = True
        max_distance = max(max_distance, point.distance_to(HUB))
        if point.in_hub and point.dt - start_dt > timedelta(minutes=10):
            break
    return saw_base or max_distance >= 5_000


def choose_inicio_custodia(points: list[RawPoint], candidate_index: int) -> RawPoint:
    cross_index = candidate_index
    for i in range(candidate_index, min(candidate_index + 35, len(points))):
        if not points[i].in_hub_tight and points[i].distance_to(HUB) > 350:
            cross_index = i
            break

    movement_start: RawPoint | None = None
    for point in reversed(points[max(0, cross_index - 20) : cross_index + 1]):
        if point.state == "Comenzó movimiento" and point.in_hub:
            movement_start = point
            break

    cross_point = points[cross_index]
    if movement_start and cross_point.dt - movement_start.dt <= timedelta(minutes=5):
        return movement_start
    return cross_point


def find_route_end(points: list[RawPoint], start_index: int) -> int | None:
    min_dt = points[start_index].dt + timedelta(minutes=MIN_ROUTE_MINUTES)
    for i in range(start_index + 1, len(points)):
        point = points[i]
        if point.dt < min_dt:
            continue
        stopped_at_base = point.speed <= 5 or point.state in {"Terminó movimiento", "Vehículo detenido"}
        if point.in_base and stopped_at_base:
            return i
    return None


def find_arribo_hub(points: list[RawPoint], start_index: int) -> int | None:
    first_index: int | None = None
    for i in range(start_index, -1, -1):
        if points[i].in_hub:
            first_index = i
        elif first_index is not None and points[first_index].dt - points[i].dt > timedelta(minutes=5):
            break

    if first_index is None:
        return None

    best = first_index
    for i in range(first_index, start_index + 1):
        point = points[i]
        if point.state == "Terminó movimiento" and point.in_hub:
            best = i
            break
        if point.in_hub_tight:
            best = i
            break
    return best


def find_salida_base(points: list[RawPoint], before_index: int) -> RawPoint | None:
    last_base_index: int | None = None
    for i in range(before_index, -1, -1):
        if points[i].in_base:
            last_base_index = i
            break
    if last_base_index is None:
        return None

    cluster_start = last_base_index
    for i in range(last_base_index - 1, -1, -1):
        if not points[i].in_base or points[cluster_start].dt - points[i].dt > timedelta(minutes=45):
            break
        cluster_start = i

    cluster = points[cluster_start : last_base_index + 1]
    for point in reversed(cluster):
        if point.state == "Comenzó movimiento":
            return point
    for point in cluster:
        if "BASE" in point.location.upper():
            return point
    return cluster[-1]


def find_stops(points: list[RawPoint], start_index: int, end_index: int) -> list[StopSpan]:
    spans: list[StopSpan] = []
    current_start: RawPoint | None = None
    for point in points[start_index : end_index + 1]:
        if point.state == "Terminó movimiento":
            if current_start is None:
                current_start = point
        elif point.state == "Vehículo detenido":
            if current_start is None:
                current_start = point
        elif point.state == "Comenzó movimiento":
            if current_start and point.dt > current_start.dt:
                spans.append(StopSpan(current_start, point))
            current_start = None

    if current_start:
        spans.append(StopSpan(current_start, None))
    return [span for span in spans if span.end is None or span.minutes >= MIN_VALID_STOP_MIN]


def merge_related_stops(stops: list[StopSpan]) -> list[StopSpan]:
    merged: list[StopSpan] = []
    for stop in stops:
        if not merged:
            merged.append(stop)
            continue

        previous = merged[-1]
        if should_merge_stops(previous, stop):
            merged[-1] = StopSpan(previous.start, stop.end)
        else:
            merged.append(stop)
    return merged


def should_merge_stops(previous: StopSpan, current: StopSpan) -> bool:
    if previous.end is None or current.end is None:
        return False

    gap = (current.start.dt - previous.end.dt).total_seconds() / 60
    if gap < 0 or gap > STOP_MERGE_GAP_MIN:
        return False

    return stop_distance_m(previous, current) <= STOP_MERGE_RADIUS_M


def stop_distance_m(first: StopSpan, second: StopSpan) -> float:
    if (
        first.start.lat is None
        or first.start.lon is None
        or second.start.lat is None
        or second.start.lon is None
    ):
        return float("inf")
    return haversine_m(
        first.start.lat,
        first.start.lon,
        second.start.lat,
        second.start.lon,
    )


def is_base_stop(stop: StopSpan) -> bool:
    points = [stop.start]
    if stop.end:
        points.append(stop.end)
    return any(point.in_base or point.in_hub for point in points)


def choose_destination_stop(stops: list[StopSpan]) -> StopSpan | None:
    closed = [stop for stop in stops if stop.end is not None]
    if not closed:
        return None

    max_distance = max(stop.midpoint_distance for stop in closed)
    threshold = max(
        max_distance * DESTINATION_DISTANCE_RATIO,
        max_distance - DESTINATION_DISTANCE_TOLERANCE_M,
    )
    farthest_area = [
        stop
        for stop in closed
        if stop.midpoint_distance >= threshold
    ]
    if not farthest_area:
        return max(closed, key=lambda stop: (stop.midpoint_distance, stop.minutes))

    for index, stop in enumerate(farthest_area):
        if (
            stop.end
            and stop.minutes >= STOP_PERNOCTA_MIN
            and crosses_night(stop.start.dt, stop.end.dt)
        ):
            after_pernocta = [
                candidate
                for candidate in farthest_area[index + 1 :]
                if candidate.start.dt >= stop.end.dt
            ]
            if after_pernocta:
                return after_pernocta[0]

    return farthest_area[0]


def should_include_stop(stop: StopSpan, destination_distance: float) -> bool:
    if stop.end is None:
        return False
    if stop.minutes >= STOP_PERNOCTA_MIN and crosses_night(stop.start.dt, stop.end.dt):
        return True
    if stop.minutes >= STOP_ESTADIA_MIN:
        return True
    if destination_distance < 40_000:
        return False
    if stop.midpoint_distance < 15_000:
        return False
    return stop.minutes >= MIN_VALID_STOP_MIN


def crosses_night(start: datetime, end: datetime) -> bool:
    if start.date() != end.date():
        return True
    return start.hour >= 18 and end.hour <= 9


def destination_label(point: RawPoint) -> str:
    manual_zone = destination_from_known_zone(point)
    if manual_zone:
        return manual_zone

    parts = [part.strip() for part in point.location.split(",") if part.strip()]
    if len(parts) >= 2:
        state_code = None
        state_index = None
        for i, part in enumerate(parts):
            token = part.upper()
            if token in STATE_NAMES:
                state_code = token
                state_index = i
                break
        if state_code:
            state = STATE_NAMES[state_code]
            city = parts[state_index - 1].upper() if state_index and state_index > 0 else ""
            city = clean_city(city)
            if city and city not in {state, "MEXICO CITY"}:
                return f"{state}, {city}"
            return state

    if parts:
        return clean_city(parts[-1].upper())
    return ""


def destination_from_known_zone(point: RawPoint) -> str:
    location = point.location.upper()
    if "AVENIDA UNIVERSIDAD" in location and "MEXICO CITY" in location:
        return "CDMX, ÁLVARO OBREGÓN"

    if point.lat is None or point.lon is None:
        return ""

    known = [
        ("CDMX, IZTAPALAPA", 19.39, -99.06, 5_500),
        ("CDMX, COYOACÁN", 19.34, -99.17, 5_500),
        ("CDMX, ÁLVARO OBREGÓN", 19.37, -99.22, 6_000),
        ("HIDALGO, PACHUCA", 20.10, -98.75, 12_000),
        ("MICHOACÁN, MORELIA", 19.70, -101.19, 16_000),
    ]
    for label, lat, lon, radius in known:
        if haversine_m(point.lat, point.lon, lat, lon) <= radius:
            return label
    return ""


def clean_city(value: str) -> str:
    value = value.replace("(OCOTLAN)", "").strip()
    if value.endswith(" CITY"):
        value = value.removesuffix(" CITY").strip()
    return re.sub(r"\s+", " ", value)


def generate_custody_report(
    gps_files: Iterable[Path],
    template_path: Path,
    output_path: Path,
    report_start: date,
    report_end: date,
    updated_until: date | None = None,
    hour_adjustment: float = 0,
) -> dict[str, object]:
    updated_until = updated_until or report_end
    by_patrol, file_summaries = read_gps_files_with_summary(
        gps_files,
        report_start,
        hour_adjustment,
    )
    trips_by_patrol = {
        patrol: detect_trips(points, report_start, report_end)
        for patrol, points in by_patrol.items()
    }
    workbook = load_workbook(template_path)
    sheet = workbook.active

    block_columns = patrol_blocks(sheet)
    style_catalog = build_style_catalog(sheet, block_columns)
    prepare_template(sheet, block_columns, required_max_row(trips_by_patrol), style_catalog)
    open_trips = write_events(sheet, block_columns, trips_by_patrol, updated_until, style_catalog)
    autosize_report_columns(sheet, block_columns)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)

    return {
        "output_path": str(output_path),
        "patrols_read": sorted(by_patrol),
        "files": file_summaries,
        "updated_until": updated_until.isoformat(),
        "open_trips": open_trips,
        "trips": {patrol: len(trips) for patrol, trips in trips_by_patrol.items()},
        "events": {patrol: sum(len(trip.events()) for trip in trips) for patrol, trips in trips_by_patrol.items()},
    }


def patrol_blocks(sheet) -> dict[str, int]:
    blocks: dict[str, int] = {}
    for column in range(1, sheet.max_column + 1):
        value = sheet.cell(1, column).value
        if isinstance(value, str) and value.strip().upper().startswith("PATRULLA"):
            patrol = re.sub(r"\D+", "", value)
            if patrol:
                blocks[patrol] = column
    return blocks


def build_style_catalog(sheet, block_columns: dict[str, int]) -> StyleCatalog:
    catalog = StyleCatalog(by_patrol={}, generic={})

    for patrol, column in block_columns.items():
        patrol_styles: dict[str, RowFormat] = legend_style_map(sheet, column)
        for key, row_format in patrol_styles.items():
            catalog.generic.setdefault(key, row_format)

        for row in range(DATA_START_ROW, sheet.max_row + 1):
            values = [sheet.cell(row, column + offset).value for offset in range(3)]
            if not any(value is not None for value in values):
                if "blank" not in patrol_styles:
                    row_format = capture_row_format(sheet, row, column)
                    patrol_styles["blank"] = row_format
                    catalog.generic.setdefault("blank", row_format)
                continue
            key = row_style_key(values)
            if key and key not in patrol_styles:
                row_format = capture_row_format(sheet, row, column)
                patrol_styles[key] = row_format
                catalog.generic.setdefault(key, row_format)
        catalog.by_patrol[patrol] = patrol_styles

    fallback_pairs = {
        "pernocta_start": "stop_start",
        "pernocta_end": "stop_end",
        "event_default": "arribo_hub",
        "updated_marker": "blank",
    }
    for key, fallback in fallback_pairs.items():
        if key not in catalog.generic and fallback in catalog.generic:
            catalog.generic[key] = catalog.generic[fallback]

    return catalog


def legend_style_map(sheet, column: int) -> dict[str, RowFormat]:
    # La plantilla nueva solo trae la leyenda superior; de ahi sale el estilo
    # para generar el cuerpo del reporte desde cero.
    row_by_key = {
        "date_header": 2,
        "salida_base": 3,
        "arribo_hub": 4,
        "inicio_custodia": 5,
        "stop_start": 6,
        "stop_end": 7,
        "pernocta_start": 10,
        "pernocta_end": 12,
        "destination": 13,
        "regreso_base": 17,
        "arribo_base": 19,
    }
    styles: dict[str, RowFormat] = {}
    for key, row in row_by_key.items():
        if row <= sheet.max_row:
            styles[key] = capture_row_format(sheet, row, column)

    blank_row = max(sheet.max_row + 1, DATA_START_ROW)
    styles["blank"] = capture_row_format(sheet, blank_row, column)
    styles["updated_marker"] = styles["blank"]
    return styles


def row_style_key(values: list[object]) -> str | None:
    first, _, label = values
    if isinstance(first, (datetime, date)):
        return "date_header"
    if isinstance(first, str) and first.strip().upper().startswith("ACTUALIZADO"):
        return "updated_marker"
    return label_style_key(label)


def label_style_key(label: object) -> str | None:
    if not isinstance(label, str):
        return None

    normalized = label.strip().upper()
    if normalized == "SALIDA BASE PRINCIPAL":
        return "salida_base"
    if normalized == "ARRIBO A HUB DE OPERACIONES":
        return "arribo_hub"
    if normalized == "INICIO DE CUSTODÍA":
        return "inicio_custodia"
    if normalized.startswith("LLEGADA A DESTINO"):
        return "destination"
    if normalized == "INICIO DE REGRESO A BASE":
        return "regreso_base"
    if normalized.startswith("ARRIBO A BASE"):
        return "arribo_base"
    if normalized in {
        "INICIA DETENCIÓN",
        "INICIA ESTADIA (MAYOR A 30 MIN).",
    }:
        return "stop_start"
    if normalized in {
        "TERMINA DETENCIÓN",
        "TERMINA ESTADIA (MAYOR A 30 MIN).",
    }:
        return "stop_end"
    if normalized == "INICIA PERNOCTA":
        return "pernocta_start"
    if normalized == "TERMINA PERNOCTA":
        return "pernocta_end"
    return "event_default"


def capture_row_format(sheet, row: int, column: int) -> RowFormat:
    return RowFormat(
        cells=[
            capture_cell_format(sheet.cell(row, column + offset))
            for offset in range(3)
        ],
        height=sheet.row_dimensions[row].height,
    )


def capture_cell_format(cell) -> CellFormat:
    return CellFormat(
        style=copy.copy(cell._style),
        number_format=cell.number_format,
        alignment=copy.copy(cell.alignment),
        border=copy.copy(cell.border),
        fill=copy.copy(cell.fill),
        font=copy.copy(cell.font),
        protection=copy.copy(cell.protection),
    )


def required_max_row(trips_by_patrol: dict[str, list[CustodyTrip]]) -> int:
    max_report_rows = 1
    for trips in trips_by_patrol.values():
        report_rows = count_report_rows(trips) + 2
        max_report_rows = max(max_report_rows, report_rows)
    return DATA_START_ROW + max_report_rows - 1


def count_report_rows(trips: list[CustodyTrip]) -> int:
    row_count = 0
    last_event_date: date | None = None
    for trip in trips:
        for event in trip.events():
            if last_event_date != event.dt.date():
                row_count += 1
                last_event_date = event.dt.date()
            row_count += 1
    return row_count


def prepare_template(
    sheet,
    block_columns: dict[str, int],
    required_row: int,
    style_catalog: StyleCatalog,
) -> None:
    data_merges = [
        str(cell_range)
        for cell_range in sheet.merged_cells.ranges
        if cell_range.min_row >= DATA_START_ROW
    ]
    for cell_range in data_merges:
        sheet.unmerge_cells(cell_range)

    max_needed_row = max(sheet.max_row, required_row)
    if sheet.max_row < max_needed_row:
        add_rows_with_style(sheet, max_needed_row - sheet.max_row)

    for row in range(DATA_START_ROW - 1, max_needed_row + 1):
        for patrol, column in block_columns.items():
            clear_block_cells(sheet, row, column)
            apply_row_format(sheet, row, column, patrol, "blank", style_catalog)


def add_rows_with_style(sheet, count: int) -> None:
    source_row = sheet.max_row
    sheet.insert_rows(source_row + 1, amount=count)
    for row in range(source_row + 1, source_row + count + 1):
        sheet.row_dimensions[row].height = sheet.row_dimensions[source_row].height
        for column in range(1, sheet.max_column + 1):
            source = sheet.cell(source_row, column)
            target = sheet.cell(row, column)
            if source.has_style:
                target._style = copy.copy(source._style)
            target.number_format = source.number_format
            target.alignment = copy.copy(source.alignment)
            target.border = copy.copy(source.border)
            target.fill = copy.copy(source.fill)
            target.font = copy.copy(source.font)


def clear_block_cells(sheet, row: int, column: int) -> None:
    for offset in range(3):
        cell = sheet.cell(row, column + offset)
        if not isinstance(cell, MergedCell):
            cell.value = None


def apply_row_format(
    sheet,
    row: int,
    column: int,
    patrol: str,
    key: str,
    style_catalog: StyleCatalog,
) -> None:
    row_format = style_catalog.get(patrol, key)
    if not row_format:
        return

    if row_format.height is not None:
        sheet.row_dimensions[row].height = row_format.height

    for offset, cell_format in enumerate(row_format.cells):
        target = sheet.cell(row, column + offset)
        target._style = copy.copy(cell_format.style)
        target.number_format = cell_format.number_format
        target.alignment = copy.copy(cell_format.alignment)
        target.border = copy.copy(cell_format.border)
        target.fill = copy.copy(cell_format.fill)
        target.font = copy.copy(cell_format.font)
        target.protection = copy.copy(cell_format.protection)


def write_events(
    sheet,
    block_columns: dict[str, int],
    trips_by_patrol: dict[str, list[CustodyTrip]],
    updated_until: date,
    style_catalog: StyleCatalog,
) -> list[dict[str, object]]:
    open_trips: list[dict[str, object]] = []
    for patrol, column in block_columns.items():
        row = DATA_START_ROW
        trips = trips_by_patrol.get(patrol, [])
        last_event_date: date | None = None
        for trip in trips:
            events = trip.events()
            for event in events:
                if last_event_date != event.dt.date():
                    write_date_header(
                        sheet,
                        row,
                        column,
                        event.dt.date(),
                        patrol,
                        style_catalog,
                    )
                    row += 1
                    last_event_date = event.dt.date()
                write_event(sheet, row, column, patrol, event, style_catalog)
                row += 1

        open_trip = next((trip for trip in reversed(trips) if trip.arribo_base is None), None)
        if open_trip:
            events = open_trip.events()
            last_event = events[-1] if events else None
            open_trips.append(
                {
                    "patrol": patrol,
                    "inicio_custodia": open_trip.inicio_custodia.dt.isoformat(sep=" ", timespec="minutes"),
                    "last_event": last_event.dt.isoformat(sep=" ", timespec="minutes") if last_event else "",
                    "last_label": last_event.label if last_event else "",
                }
            )
            clear_remaining_block_rows(sheet, row, column, patrol, style_catalog)
            continue

        marker_row = row
        if row > DATA_START_ROW:
            marker_row += 1
        write_updated_marker(sheet, marker_row, column, patrol, updated_until, style_catalog)
        clear_remaining_block_rows(sheet, marker_row + 1, column, patrol, style_catalog)
    return open_trips


def write_date_header(
    sheet,
    row: int,
    column: int,
    event_date: date,
    patrol: str,
    style_catalog: StyleCatalog,
) -> None:
    clear_block_cells(sheet, row, column)
    apply_row_format(sheet, row, column, patrol, "date_header", style_catalog)
    sheet.cell(row, column).value = datetime.combine(event_date, time())
    sheet.cell(row, column + 2).value = int(patrol) if patrol.isdigit() else patrol
    sheet.cell(row, column).number_format = DATE_NUMBER_FORMAT


def write_event(
    sheet,
    row: int,
    column: int,
    patrol: str,
    event: ReportEvent,
    style_catalog: StyleCatalog,
) -> None:
    clear_block_cells(sheet, row, column)
    apply_row_format(
        sheet,
        row,
        column,
        patrol,
        label_style_key(event.label) or "event_default",
        style_catalog,
    )
    if event.destination:
        sheet.cell(row, column).value = event.destination
    sheet.cell(row, column + 1).value = event.dt.time()
    sheet.cell(row, column + 2).value = event.label
    sheet.cell(row, column + 1).number_format = TIME_NUMBER_FORMAT


def write_updated_marker(
    sheet,
    row: int,
    column: int,
    patrol: str,
    report_end: date,
    style_catalog: StyleCatalog,
) -> None:
    clear_block_cells(sheet, row, column)
    apply_row_format(sheet, row, column, patrol, "updated_marker", style_catalog)
    marker = f"ACTUALIZADO HASTA EL {report_end.day} DE {MONTHS_ES[report_end.month]}"
    marker_cell = sheet.cell(row, column)
    marker_cell.value = marker
    marker_cell.alignment = centered_alignment(marker_cell.alignment)
    sheet.merge_cells(
        start_row=row,
        start_column=column,
        end_row=row,
        end_column=column + 2,
    )


def centered_alignment(alignment) -> Alignment:
    return Alignment(
        horizontal="center",
        vertical=alignment.vertical or "center",
        text_rotation=alignment.text_rotation,
        wrap_text=alignment.wrap_text,
        shrink_to_fit=alignment.shrink_to_fit,
        indent=alignment.indent,
    )


def autosize_report_columns(sheet, block_columns: dict[str, int]) -> None:
    merged_top_left = {
        (cell_range.min_row, cell_range.min_col): cell_range
        for cell_range in sheet.merged_cells.ranges
    }
    report_columns = sorted(
        column + offset
        for column in block_columns.values()
        for offset in range(3)
    )

    for column in report_columns:
        max_width = 0.0
        for row in range(1, sheet.max_row + 1):
            cell = sheet.cell(row, column)
            if isinstance(cell, MergedCell) or cell.value is None:
                continue

            display = display_width_value(cell.value)
            if not display:
                continue

            width = len(display)
            merged_range = merged_top_left.get((row, column))
            if merged_range:
                width = width / max(1, merged_range.max_col - merged_range.min_col + 1)
            max_width = max(max_width, width)

        if max_width:
            sheet.column_dimensions[get_column_letter(column)].width = min(max(max_width + 2, 9), 34)


def display_width_value(value: object) -> str:
    if isinstance(value, datetime):
        return f"{value.month}/{value.day}/{str(value.year)[-2:]}"
    if isinstance(value, time):
        hour = value.hour % 12 or 12
        suffix = "a.m." if value.hour < 12 else "p.m."
        return f"{hour}:{value.minute:02d}:00 {suffix}"
    return str(value)


def clear_remaining_block_rows(
    sheet,
    start_row: int,
    column: int,
    patrol: str,
    style_catalog: StyleCatalog,
) -> None:
    for row in range(start_row, sheet.max_row + 1):
        clear_block_cells(sheet, row, column)
        apply_row_format(sheet, row, column, patrol, "blank", style_catalog)


def files_from_folder(folder: Path) -> list[Path]:
    return sorted(path for path in folder.glob("*.xlsx") if not path.name.startswith("~$"))


def default_output_name(report_start: date, report_end: date) -> str:
    return f"RUTAS_{report_start:%Y-%m-%d}_a_{report_end:%Y-%m-%d}.xlsx"


def excel_column_name(column: int) -> str:
    return get_column_letter(column)
