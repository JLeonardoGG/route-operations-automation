from datetime import date, datetime

from custodias_app.engine import BASE, HUB, RawPoint, haversine_m, parse_samsara_time


def test_haversine_zero_distance():
    assert haversine_m(BASE[0], BASE[1], BASE[0], BASE[1]) == 0


def test_demo_locations_are_distinct():
    assert haversine_m(BASE[0], BASE[1], HUB[0], HUB[1]) > 1_000


def test_parse_gps_timestamp():
    parsed = parse_samsara_time("Jun 1 8:30AM CDT", date(2026, 6, 1))
    assert parsed == datetime(2026, 6, 1, 8, 30)


def test_raw_point_location_shortcuts():
    base = RawPoint("101", datetime.now(), "CDMX", 0, None, None, "Base Principal", 2)
    hub = RawPoint("101", datetime.now(), "CDMX", 0, None, None, "Hub de Operaciones", 3)
    assert base.in_base
    assert hub.in_hub
