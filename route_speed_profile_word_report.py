#!/usr/bin/env python3
"""Создаёт отчёт Word (.docx) на основе TSV профиля скорости маршрута TAD."""

from __future__ import annotations

import argparse
import colorsys
import csv
import io
import math
import sys
import urllib.request
from pathlib import Path
from typing import NamedTuple

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw, ImageFont

DEFAULT_DATA_ROOT = Path("/Users/rinat/Downloads/result/msq")
ROUTE_EXTENDED_SUBDIR = "extended"
SPEED_PROFILE_FILE_PREFIX = "route.speed_profile."
SPEED_PROFILE_EVENT_SUFFIX = ".event"
SPEED_PROFILE_EXTENTION_SUFFIX = ".extention"
REPORT_CITY = "г.Минск"
REPORT_YEAR = "2026"
TITLE_FONT_SIZE = Pt(20)
TITLE_IMAGE_PATH = Path(__file__).resolve().parent / "image.png"
TITLE_IMAGE_WIDTH = Inches(2.5)
TITLE_IMAGE_BLOCK_HEIGHT = TITLE_IMAGE_WIDTH * (111 / 316) + Pt(12)
PAGE_MARGIN = Inches(0.8)
EMU_PER_INCH = 914400
START_COLUMN = "start_e, start_n"
STOP_COLUMN = "stop_e, stop_n"
IDX_COLUMN = "idx"
LIM_COLUMN = "lim"
MAP_ZOOM = 19
MAP_HEIGHT_PX = 300
MAP_TILE_SIZE = 256
MAP_MARKER_RADIUS = 6
MAP_LABEL_FONT_SIZE = 12
EVENT_SEGMENT_COLOR = (0, 80, 200)
EVENT_SEGMENT_LINE_WIDTH = 2
SPEED_PROFILE_LABEL_FONT_SIZE = 8
SPEED_PROFILE_LABEL_INTERVAL_M = 50.0
MAP_USER_AGENT = "tad_word_exporter/1.0"
REPORT_TITLE_TEMPLATE = (
    "ПАСПОРТ МАРШРУТА. ПРОФИЛИ УЧАСТКОВ ПУТИ ДВИЖЕНИЯ ТРАМВАЕВ И ПРОФИЛИ СКОРОСТИ МАРШРУТОВ ДВИЖЕНИЯ ТРАМВАЕВ\n"
    "ДЛЯ СИСТЕМЫ АКТИВНОЙ БЕЗОПАСНОСТИ И ПОМОЩИ ВОДИТЕЛЮ COGNITIVE TRAM PILOT\n"
    "МАРШРУТ №1 ПРОФИЛЬ №{route_number} (ПРОФИЛЬ СКОРОСТИ)"
)

CONTENT_HEADING_TEMPLATE = "Таблицы профиля скорости маршрута №1 профиля №{route_number}"
RESTRICTIONS_LIST_HEADING = "ПЕРЕЧЕНЬ ОГРАНИЧЕНИЙ ПРОФИЛЯ СКОРОСТИ"
ANNOTATION_HEADING = "АННОТАЦИЯ"
ANNOTATION_FONT_SIZE = Pt(14)
ANNOTATION_PARAGRAPHS = (
    (
        "Профиль маршрута содержит следующие данные о маршруте: перечень ограничений, "
        "визуализацию маршрута с нанесенными ограничениями и ID спецчастей и ограничений, "
        "а так же визуализацию Профиля скорости."
    ),
    (
        "ID спецчасти перечня ограничений скорости на маршруте имеет вид XXX.YZZPPP "
        "(например SW.877008), где:"
    ),
    "XXX - название спецчасти (SW – стрелочный перевод, CRV – кривая, RSW – железнодорожный переезд, TRS - остановка);",
    "Y - дистанция нахождения спецчасти;",
    (
        "ZZ - резервные поля номера;"
    ),
    (
        "PPP - порядковый номер части (для каждого типа спецчасти или участка порядковый "
        "номер начинается с 0, нумеруется в формате от 001 до 999, нумерация сквозная "
        "для всех Профилей маршрутов)."
    ),
)

PATH_METER_POS_COLUMN = "path_meter_pos[m]"
SPEED_KMPH_COLUMN = "speed[kmph]"
LAT_COLUMN = "lat[deg]"
LONG_COLUMN = "long[deg]"
SPEED_AXIS_LABEL = "скорость,км/ч"
ROUTE_METER_AXIS_LABEL = "метр маршрута"
SPEED_MIN_KMPH = 5.0
SPEED_MAX_KMPH = 55.0
SPEED_HUE_MIN = 0.0
SPEED_HUE_MAX = 120.0 / 360.0
SPEED_PROFILE_POINT_RADIUS = 2
SPEED_LEGEND_BAR_HEIGHT_PX = 24
SPEED_LEGEND_FONT_SIZE = 11
SPEED_PROFILE_CHART_TITLE = "Профиль скорости маршрута"
LOCAL_SPEED_PROFILE_CHART_HEIGHT_PX = 250
SPEED_PROFILE_CHART_MARGIN_LEFT = 85
SPEED_PROFILE_CHART_MARGIN_RIGHT = 20
SPEED_PROFILE_CHART_MARGIN_TOP = 50
SPEED_PROFILE_CHART_MARGIN_BOTTOM = 50
SPEED_PROFILE_CHART_TITLE_FONT_SIZE = 14
SPEED_PROFILE_CHART_AXIS_FONT_SIZE = 11
MERGE_COLUMN_GROUPS = (
    (("start_e", "start_n"), "start_e, start_n"),
    (("stop_e", "stop_n"), "stop_e, stop_n"),
)
COLUMN_LABELS = {
    "start": "начало,\nметр маршрута",
    "stop": "конец,\nметр маршрута",
    "start_e, start_n": "начало,\nкоординаты GPS/ГЛОНАСС",
    "stop_e, stop_n": "конец,\nкоординаты GPS/ГЛОНАСС",
    "idx": "идентификатор",
    "lim": "ограничение скорости",
}
RESTRICTIONS_TABLE_HEADERS = [
    "№",
    "ID спецчасти",
    "тип спецчасти",
    "номер маршрута",
    "начало и конец,\nкоординаты GPS/ГЛОНАСС",
    "ограничение скорости, км/ч",
    "начало и конец,\nметр маршрута",
]
SPECIAL_PART_TYPE_NAMES = {
    "SW": "Стрелочный перевод",
    "CRV": "Кривая",
    "TRS": "Остановка",
}


class EventSegment(NamedTuple):
    start_latitude: float
    start_longitude: float
    stop_latitude: float
    stop_longitude: float
    label: str
    speed_limit_kmph: float


class SpeedProfilePoint(NamedTuple):
    position_m: float
    speed: float
    latitude: float
    longitude: float


MAP_LABEL_MARGIN_PX = MAP_MARKER_RADIUS + 30


def speed_color(speed_kmph: float) -> tuple[int, int, int]:
    if SPEED_MAX_KMPH == SPEED_MIN_KMPH:
        ratio = 1.0
    else:
        ratio = (speed_kmph - SPEED_MIN_KMPH) / (SPEED_MAX_KMPH - SPEED_MIN_KMPH)
        ratio = max(0.0, min(1.0, ratio))
    hue = SPEED_HUE_MIN + ratio * (SPEED_HUE_MAX - SPEED_HUE_MIN)
    red, green, blue = colorsys.hsv_to_rgb(hue, 1.0, 1.0)
    return int(red * 255), int(green * 255), int(blue * 255)


def format_speed_limit(value: str) -> str:
    try:
        speed = float(value)
        if speed == int(speed):
            return f"{int(speed)} км/ч"
        return f"{speed:g} км/ч"
    except ValueError:
        return f"{value} км/ч"


def parse_speed_limit_value(value: str) -> float:
    try:
        return float(value)
    except ValueError:
        return float("inf")


def special_part_type(idx: str) -> str:
    code = idx.strip().split(".", 1)[0].upper()
    return SPECIAL_PART_TYPE_NAMES.get(code, code)


def _table_field(row: list[str], column_index: dict[str, int], column_name: str) -> str:
    index = column_index.get(column_name)
    if index is None or index >= len(row):
        return ""
    return row[index].strip()


def restrictions_table_rows(
    header: list[str],
    rows: list[list[str]],
    route: str,
) -> list[list[str]]:
    column_index = {name: index for index, name in enumerate(header)}
    table_rows: list[list[str]] = []

    for row_number, row in enumerate(rows, start=1):
        idx = _table_field(row, column_index, IDX_COLUMN)
        start_m = _table_field(row, column_index, "start")
        stop_m = _table_field(row, column_index, "stop")
        start_coords = _table_field(row, column_index, START_COLUMN)
        stop_coords = _table_field(row, column_index, STOP_COLUMN)
        speed_limit = _table_field(row, column_index, LIM_COLUMN)

        table_rows.append(
            [
                str(row_number),
                idx,
                special_part_type(idx),
                route,
                f"{start_coords}\n{stop_coords}",
                format_speed_limit(speed_limit),
                f"{start_m}\n{stop_m}",
            ]
        )

    return table_rows


def segment_label(idx: str, lim: str) -> str:
    return f"{idx}\n{format_speed_limit(lim)}"


def parse_coordinates(value: str) -> tuple[float, float] | None:
    parts = [part.strip() for part in value.split(",")]
    if len(parts) != 2:
        return None
    try:
        longitude = float(parts[0])
        latitude = float(parts[1])
    except ValueError:
        return None
    return latitude, longitude


def event_segment_from_row(header: list[str], row: list[str]) -> EventSegment | None:
    start_index = header.index(START_COLUMN)
    stop_index = header.index(STOP_COLUMN)
    idx_index = header.index(IDX_COLUMN)
    lim_index = header.index(LIM_COLUMN)

    idx = row[idx_index].strip() if idx_index < len(row) else ""
    lim = row[lim_index].strip() if lim_index < len(row) else ""
    label = segment_label(idx, lim)

    start = parse_coordinates(row[start_index] if start_index < len(row) else "")
    stop = parse_coordinates(row[stop_index] if stop_index < len(row) else "")
    if start is None or stop is None:
        return None

    return EventSegment(start[0], start[1], stop[0], stop[1], label, parse_speed_limit_value(lim))


def segments_for_map_draw(segments: list[EventSegment]) -> list[EventSegment]:
    # Сначала рисуем объекты с большей скоростью, последними — с меньшей (они сверху).
    return sorted(segments, key=lambda segment: segment.speed_limit_kmph, reverse=True)


def event_segments_from_rows(
    header: list[str],
    rows: list[list[str]],
) -> list[EventSegment]:
    segments: list[EventSegment] = []
    for row in rows:
        segment = event_segment_from_row(header, row)
        if segment is not None:
            segments.append(segment)
    return segments


def segment_points(segment: EventSegment) -> list[tuple[float, float]]:
    return [
        (segment.start_latitude, segment.start_longitude),
        (segment.stop_latitude, segment.stop_longitude),
    ]


def points_fit_map_view(
    points: list[tuple[float, float]],
    width_px: int,
    height_px: int,
    zoom: int,
    margin_px: int = MAP_LABEL_MARGIN_PX,
) -> bool:
    if not points:
        return True

    latitude = sum(point[0] for point in points) / len(points)
    longitude = sum(point[1] for point in points) / len(points)
    center_x, center_y = _lat_lon_to_pixel(latitude, longitude, zoom)
    map_left = center_x - width_px // 2
    map_top = center_y - height_px // 2

    for point_latitude, point_longitude in points:
        point_x, point_y = _lat_lon_to_pixel(point_latitude, point_longitude, zoom)
        map_x = point_x - map_left
        map_y = point_y - map_top
        if not (
            margin_px <= map_x < width_px - margin_px
            and margin_px <= map_y < height_px - margin_px
        ):
            return False
    return True


def group_rows_for_maps(
    header: list[str],
    rows: list[list[str]],
    width_px: int,
) -> list[list[list[str]]]:
    groups: list[list[list[str]]] = []
    current_group: list[list[str]] = []
    current_segments: list[EventSegment] = []

    for row in rows:
        segment = event_segment_from_row(header, row)
        if segment is None:
            if current_group:
                groups.append(current_group)
                current_group = []
                current_segments = []
            groups.append([row])
            continue

        combined_segments = current_segments + [segment]
        combined_points = [
            point for item in combined_segments for point in segment_points(item)
        ]
        if current_group and not points_fit_map_view(
            combined_points,
            width_px,
            MAP_HEIGHT_PX,
            MAP_ZOOM,
        ):
            groups.append(current_group)
            current_group = [row]
            current_segments = [segment]
        else:
            current_group.append(row)
            current_segments = combined_segments

    if current_group:
        groups.append(current_group)

    return groups


def center_from_segments(segments: list[EventSegment]) -> tuple[float, float]:
    points = [point for segment in segments for point in segment_points(segment)]
    latitude = sum(point[0] for point in points) / len(points)
    longitude = sum(point[1] for point in points) / len(points)
    return latitude, longitude


def content_width_inches(section) -> float:
    content_width = section.page_width - section.left_margin - section.right_margin
    return content_width / EMU_PER_INCH


def map_width_px(section) -> int:
    return int(content_width_inches(section) * 96)


def map_cache_key(segments: list[EventSegment], width_px: int) -> tuple:
    segment_key = tuple(
        sorted(
            (
                round(segment.start_latitude, 6),
                round(segment.start_longitude, 6),
                round(segment.stop_latitude, 6),
                round(segment.stop_longitude, 6),
                segment.label,
                round(segment.speed_limit_kmph, 3),
            )
            for segment in segments
        )
    )
    return (width_px, MAP_HEIGHT_PX, MAP_ZOOM, segment_key)


def _lat_lon_to_pixel(latitude: float, longitude: float, zoom: int) -> tuple[float, float]:
    latitude_rad = math.radians(latitude)
    scale = 2.0 ** zoom
    pixel_x = (longitude + 180.0) / 360.0 * scale * MAP_TILE_SIZE
    pixel_y = (
        (1.0 - math.asinh(math.tan(latitude_rad)) / math.pi) / 2.0 * scale * MAP_TILE_SIZE
    )
    return pixel_x, pixel_y


def profile_points_in_map_view(
    profile_points: list[SpeedProfilePoint],
    center_latitude: float,
    center_longitude: float,
    width_px: int,
    height_px: int,
    zoom: int,
) -> list[SpeedProfilePoint]:
    center_x, center_y = _lat_lon_to_pixel(center_latitude, center_longitude, zoom)
    map_left = center_x - width_px // 2
    map_top = center_y - height_px // 2

    visible_points: list[SpeedProfilePoint] = []
    for point in profile_points:
        point_x, point_y = _lat_lon_to_pixel(point.latitude, point.longitude, zoom)
        map_x = point_x - map_left
        map_y = point_y - map_top
        if 0 <= map_x < width_px and 0 <= map_y < height_px:
            visible_points.append(point)
    return visible_points


def _system_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    font_candidates = (
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/Library/Fonts/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    )
    for font_path in font_candidates:
        path = Path(font_path)
        if path.is_file():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def _map_label_font() -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    return _system_font(MAP_LABEL_FONT_SIZE)


def _draw_centered_label(
    draw: ImageDraw.ImageDraw,
    center_x: int,
    center_y: int,
    label: str,
    font,
) -> None:
    lines = label.split("\n")
    line_height = MAP_LABEL_FONT_SIZE + 2
    line_widths = []
    total_height = 0
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        line_widths.append(bbox[2] - bbox[0])
        total_height += line_height

    text_top = center_y - total_height // 2
    for line_index, line in enumerate(lines):
        line_width = line_widths[line_index]
        text_x = center_x - line_width // 2
        text_y = text_top + line_index * line_height
        text_bbox = draw.textbbox((text_x, text_y), line, font=font)
        draw.rectangle(text_bbox, fill=(255, 255, 255))
        draw.text((text_x, text_y), line, fill=(0, 0, 0), font=font)


def _draw_event_segment(
    draw: ImageDraw.ImageDraw,
    segment: EventSegment,
    map_left: int,
    map_top: int,
    zoom: int,
    font,
) -> None:
    start_x, start_y = _lat_lon_to_pixel(
        segment.start_latitude,
        segment.start_longitude,
        zoom,
    )
    stop_x, stop_y = _lat_lon_to_pixel(
        segment.stop_latitude,
        segment.stop_longitude,
        zoom,
    )
    map_start_x = int(start_x - map_left)
    map_start_y = int(start_y - map_top)
    map_stop_x = int(stop_x - map_left)
    map_stop_y = int(stop_y - map_top)

    draw.line(
        (map_start_x, map_start_y, map_stop_x, map_stop_y),
        fill=EVENT_SEGMENT_COLOR,
        width=EVENT_SEGMENT_LINE_WIDTH,
    )

    radius = MAP_MARKER_RADIUS
    for map_x, map_y in ((map_start_x, map_start_y), (map_stop_x, map_stop_y)):
        draw.ellipse(
            (map_x - radius, map_y - radius, map_x + radius, map_y + radius),
            fill=EVENT_SEGMENT_COLOR,
            outline=(0, 0, 0),
            width=1,
        )

    _draw_centered_label(
        draw,
        (map_start_x + map_stop_x) // 2,
        (map_start_y + map_stop_y) // 2,
        segment.label,
        font,
    )


def _is_path_label_position(position_m: float) -> bool:
    rounded_position = round(position_m)
    if abs(position_m - rounded_position) > 0.01:
        return False
    interval = int(SPEED_PROFILE_LABEL_INTERVAL_M)
    return int(rounded_position) % interval == 0


def _draw_speed_profile_dots(
    draw: ImageDraw.ImageDraw,
    profile_points: list[SpeedProfilePoint],
    map_left: int,
    map_top: int,
    width_px: int,
    height_px: int,
    zoom: int,
) -> None:
    radius = SPEED_PROFILE_POINT_RADIUS
    for point in profile_points:
        point_x, point_y = _lat_lon_to_pixel(point.latitude, point.longitude, zoom)
        map_x = int(point_x - map_left)
        map_y = int(point_y - map_top)
        if not (0 <= map_x < width_px and 0 <= map_y < height_px):
            continue
        color = speed_color(point.speed)
        draw.ellipse(
            (map_x - radius, map_y - radius, map_x + radius, map_y + radius),
            fill=color,
        )


def _draw_speed_profile_path_labels(
    draw: ImageDraw.ImageDraw,
    profile_points: list[SpeedProfilePoint],
    map_left: int,
    map_top: int,
    width_px: int,
    height_px: int,
    zoom: int,
) -> None:
    label_font = _system_font(SPEED_PROFILE_LABEL_FONT_SIZE)
    for point in profile_points:
        if not _is_path_label_position(point.position_m):
            continue
        point_x, point_y = _lat_lon_to_pixel(point.latitude, point.longitude, zoom)
        map_x = int(point_x - map_left)
        map_y = int(point_y - map_top)
        if not (0 <= map_x < width_px and 0 <= map_y < height_px):
            continue

        label = f"{int(round(point.position_m))}"
        text_x = map_x + 3
        text_y = map_y - SPEED_PROFILE_LABEL_FONT_SIZE - 3
        text_bbox = draw.textbbox((text_x, text_y), label, font=label_font)
        draw.rectangle(text_bbox, fill=(255, 255, 255))
        draw.text((text_x, text_y), label, fill=(90, 90, 90), font=label_font)


def _draw_speed_profile_points(
    draw: ImageDraw.ImageDraw,
    profile_points: list[SpeedProfilePoint],
    map_left: int,
    map_top: int,
    width_px: int,
    height_px: int,
    zoom: int,
) -> None:
    _draw_speed_profile_dots(
        draw,
        profile_points,
        map_left,
        map_top,
        width_px,
        height_px,
        zoom,
    )


def fetch_osm_map_image(
    center_latitude: float,
    center_longitude: float,
    segments: list[EventSegment],
    width_px: int,
    height_px: int,
    profile_points: list[SpeedProfilePoint] | None = None,
) -> bytes:
    center_x, center_y = _lat_lon_to_pixel(center_latitude, center_longitude, MAP_ZOOM)
    left = int(center_x - width_px // 2)
    top = int(center_y - height_px // 2)

    tile_x_min = left // MAP_TILE_SIZE
    tile_y_min = top // MAP_TILE_SIZE
    tile_x_max = (left + width_px - 1) // MAP_TILE_SIZE
    tile_y_max = (top + height_px - 1) // MAP_TILE_SIZE

    canvas_width = (tile_x_max - tile_x_min + 1) * MAP_TILE_SIZE
    canvas_height = (tile_y_max - tile_y_min + 1) * MAP_TILE_SIZE
    canvas = Image.new("RGB", (canvas_width, canvas_height))

    headers = {"User-Agent": MAP_USER_AGENT}
    for tile_x in range(tile_x_min, tile_x_max + 1):
        for tile_y in range(tile_y_min, tile_y_max + 1):
            tile_url = f"https://tile.openstreetmap.org/{MAP_ZOOM}/{tile_x}/{tile_y}.png"
            request = urllib.request.Request(tile_url, headers=headers)
            with urllib.request.urlopen(request, timeout=30) as response:
                tile_image = Image.open(io.BytesIO(response.read())).convert("RGB")
            canvas.paste(
                tile_image,
                ((tile_x - tile_x_min) * MAP_TILE_SIZE, (tile_y - tile_y_min) * MAP_TILE_SIZE),
            )

    crop_box = (
        left - tile_x_min * MAP_TILE_SIZE,
        top - tile_y_min * MAP_TILE_SIZE,
        left - tile_x_min * MAP_TILE_SIZE + width_px,
        top - tile_y_min * MAP_TILE_SIZE + height_px,
    )
    map_image = canvas.crop(crop_box)
    draw = ImageDraw.Draw(map_image)
    if profile_points:
        _draw_speed_profile_points(
            draw,
            profile_points,
            left,
            top,
            width_px,
            height_px,
            MAP_ZOOM,
        )
    font = _map_label_font()
    for segment in segments_for_map_draw(segments):
        _draw_event_segment(draw, segment, left, top, MAP_ZOOM, font)
    if profile_points:
        _draw_speed_profile_path_labels(
            draw,
            profile_points,
            left,
            top,
            width_px,
            height_px,
            MAP_ZOOM,
        )

    buffer = io.BytesIO()
    map_image.save(buffer, format="PNG")
    return buffer.getvalue()


def route_data_dir(route: str) -> Path:
    return DEFAULT_DATA_ROOT / route / ROUTE_EXTENDED_SUBDIR


def route_from_data_path(path: Path) -> str | None:
    parts = path.resolve().parts
    try:
        msq_index = parts.index("msq")
        return parts[msq_index + 1]
    except (ValueError, IndexError):
        return None


def route_number_from_route(route: str) -> str:
    if "." in route:
        return route.split(".", 1)[1]
    return route


def route_number_from_source(source_path: Path, route: str | None = None) -> str:
    route_id = route or route_from_data_path(source_path)
    if route_id is not None:
        return route_number_from_route(route_id)

    parts = source_path.stem.split(".")
    if len(parts) >= 3:
        return parts[2]
    raise ValueError(f"Не удалось определить номер маршрута из имени файла: {source_path.name}")


def report_title_for(source_path: Path, route: str | None = None) -> str:
    return REPORT_TITLE_TEMPLATE.format(
        route_number=route_number_from_source(source_path, route=route),
    )


def read_table(path: Path, delimiter: str, encoding: str) -> tuple[list[str], list[list[str]]]:
    with path.open(encoding=encoding, newline="") as file:
        rows = list(csv.reader(file, delimiter=delimiter))

    if not rows:
        raise ValueError(f"Файл пуст: {path}")

    header = rows[0]
    if not header:
        raise ValueError(f"В файле нет заголовков: {path}")

    data_start = 1
    if len(rows) > 1 and _looks_like_type_row(rows[1]):
        data_start = 2

    return header, rows[data_start:]


def _looks_like_type_row(row: list[str]) -> bool:
    known_types = {"string", "double", "long", "int", "float", "bool"}
    values = {cell.strip().lower() for cell in row if cell.strip()}
    return bool(values) and values.issubset(known_types)


def _cell_value(row: list[str], column_index: dict[str, int], column_name: str) -> str:
    index = column_index.get(column_name)
    if index is None or index >= len(row):
        return ""
    return row[index].strip()


def transform_table(header: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    column_names = [name.strip() for name in header]
    column_index = {name: index for index, name in enumerate(column_names)}
    merged_secondary_columns = {
        column_name
        for columns, _ in MERGE_COLUMN_GROUPS
        for column_name in columns[1:]
    }

    output_header: list[str] = []
    for column_name in column_names:
        if column_name in merged_secondary_columns:
            continue

        merged_group = next(
            (label for columns, label in MERGE_COLUMN_GROUPS if columns[0] == column_name),
            None,
        )
        output_header.append(merged_group or column_name)

    output_rows: list[list[str]] = []
    for row in rows:
        output_row: list[str] = []
        for column_name in column_names:
            if column_name in merged_secondary_columns:
                continue

            merged_group = next(
                (columns for columns, _ in MERGE_COLUMN_GROUPS if columns[0] == column_name),
                None,
            )
            if merged_group:
                value = ", ".join(
                    _cell_value(row, column_index, name) for name in merged_group
                )
            else:
                value = _cell_value(row, column_index, column_name)
            output_row.append(value)
        output_rows.append(output_row)

    return output_header, output_rows


def label_header(header: list[str]) -> list[str]:
    return [COLUMN_LABELS.get(column_name, column_name) for column_name in header]


def is_speed_profile_event_file(path: Path) -> bool:
    return (
        path.suffix == ".tsv"
        and path.stem.startswith(SPEED_PROFILE_FILE_PREFIX)
        and path.stem.endswith(SPEED_PROFILE_EVENT_SUFFIX)
    )


def speed_profile_vehicle_name(path: Path) -> str | None:
    if not is_speed_profile_event_file(path):
        return None
    return path.stem[
        len(SPEED_PROFILE_FILE_PREFIX) : -len(SPEED_PROFILE_EVENT_SUFFIX)
    ]


def list_speed_profile_event_files(data_dir: Path) -> list[Path]:
    if not data_dir.is_dir():
        return []

    return sorted(
        path for path in data_dir.iterdir() if path.is_file() and is_speed_profile_event_file(path)
    )


def find_speed_profile_event_file(
    data_dir: Path,
    vehicle_name: str | None = None,
) -> Path:
    matched = list_speed_profile_event_files(data_dir)
    if vehicle_name:
        matched = [
            path for path in matched if speed_profile_vehicle_name(path) == vehicle_name
        ]

    if not matched:
        if vehicle_name:
            raise ValueError(
                f"Не найден файл {SPEED_PROFILE_FILE_PREFIX}{vehicle_name}"
                f"{SPEED_PROFILE_EVENT_SUFFIX}.tsv в {data_dir}"
            )
        raise ValueError(
            f"Не найден файл {SPEED_PROFILE_FILE_PREFIX}*{SPEED_PROFILE_EVENT_SUFFIX}.tsv "
            f"в {data_dir}"
        )
    if len(matched) > 1:
        names = "\n  ".join(path.name for path in matched)
        raise ValueError(
            "Найдено несколько файлов профиля скорости:\n  "
            f"{names}\nУкажите --vehicle, например "
            f"{speed_profile_vehicle_name(matched[0])!r}"
        )
    return matched[0]


def list_source_files(data_dir: Path, marker: str | None = None) -> list[Path]:
    if not data_dir.is_dir():
        return []

    files = [
        path
        for path in data_dir.iterdir()
        if path.is_file() and path.suffix == ".tsv"
    ]
    if marker:
        files = [
            path
            for path in files
            if path.stem == marker or path.name.endswith(f"{marker}.tsv")
        ]
    return sorted(files)


def list_all_speed_profile_event_files() -> list[Path]:
    if not DEFAULT_DATA_ROOT.is_dir():
        return []

    files: list[Path] = []
    for route_dir in sorted(DEFAULT_DATA_ROOT.iterdir()):
        if not route_dir.is_dir():
            continue
        files.extend(list_speed_profile_event_files(route_data_dir(route_dir.name)))
    return files


def list_all_extended_files(marker: str | None = None) -> list[Path]:
    if not DEFAULT_DATA_ROOT.is_dir():
        return []

    files: list[Path] = []
    for route_dir in sorted(DEFAULT_DATA_ROOT.iterdir()):
        if not route_dir.is_dir():
            continue
        files.extend(list_source_files(route_data_dir(route_dir.name), marker=marker))
    return files


def companion_extention_path(event_path: Path) -> Path:
    if event_path.name.endswith(".event.tsv"):
        return event_path.with_name(event_path.name.replace(".event.tsv", ".extention.tsv"))
    raise ValueError(f"Ожидается файл *.event.tsv, получен: {event_path.name}")


def find_unique_file(data_dir: Path, marker: str) -> Path:
    matched = list_source_files(data_dir, marker=marker)
    if not matched:
        raise ValueError(f"Не найден файл *.{marker}.tsv в {data_dir}")
    if len(matched) > 1:
        names = "\n  ".join(path.name for path in matched)
        raise ValueError(f"Найдено несколько файлов для marker={marker}:\n  {names}")
    return matched[0]


def resolve_input_files(
    input_file: Path | None,
    route: str | None,
    vehicle_name: str | None = None,
) -> tuple[Path, Path, str]:
    if input_file is not None:
        event_path = input_file.expanduser().resolve()
        if not event_path.is_file():
            raise ValueError(f"Файл не найден: {event_path}")

        extention_path = companion_extention_path(event_path)
        if not extention_path.is_file():
            raise ValueError(f"Не найден парный файл: {extention_path}")

        route_id = route or route_from_data_path(event_path)
        if route_id is None:
            raise ValueError(
                "Не удалось определить маршрут. Укажите --route, например 001.9"
            )
        return event_path, extention_path, route_id

    if route is None:
        raise ValueError("Укажите файл или маршрут через --route, например 001.9")

    data_dir = route_data_dir(route)
    if not data_dir.is_dir():
        raise ValueError(f"Папка не найдена: {data_dir}")

    event_path = find_speed_profile_event_file(data_dir, vehicle_name=vehicle_name)
    extention_path = companion_extention_path(event_path)
    if not extention_path.is_file():
        raise ValueError(f"Не найден парный файл: {extention_path}")
    return event_path, extention_path, route


def _set_cell_vertical_alignment(cell, alignment: str) -> None:
    tc_pr = cell._element.get_or_add_tcPr()
    v_align = OxmlElement("w:vAlign")
    v_align.set(qn("w:val"), alignment)
    tc_pr.append(v_align)


def _remove_table_borders(table) -> None:
    table_element = table._tbl
    table_pr = table_element.tblPr
    if table_pr is None:
        table_pr = OxmlElement("w:tblPr")
        table_element.insert(0, table_pr)

    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "nil")
        borders.append(border)
    table_pr.append(borders)


def render_speed_color_legend(width_px: int) -> bytes:
    label_height = SPEED_LEGEND_FONT_SIZE + 8
    height_px = SPEED_LEGEND_BAR_HEIGHT_PX + label_height
    image = Image.new("RGB", (width_px, height_px), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    font = _system_font(SPEED_LEGEND_FONT_SIZE)

    for x in range(width_px):
        speed = SPEED_MIN_KMPH + (x / max(width_px - 1, 1)) * (SPEED_MAX_KMPH - SPEED_MIN_KMPH)
        draw.line((x, 0, x, SPEED_LEGEND_BAR_HEIGHT_PX), fill=speed_color(speed))

    draw.rectangle(
        (0, 0, width_px - 1, SPEED_LEGEND_BAR_HEIGHT_PX),
        outline=(0, 0, 0),
        width=1,
    )

    left_label = f"{int(SPEED_MIN_KMPH)}"
    right_label = f"{int(SPEED_MAX_KMPH)}"
    label_y = SPEED_LEGEND_BAR_HEIGHT_PX + 4
    draw.text((0, label_y), left_label, fill=(0, 0, 0), font=font)
    right_bbox = draw.textbbox((0, 0), right_label, font=font)
    right_width = right_bbox[2] - right_bbox[0]
    draw.text((width_px - right_width, label_y), right_label, fill=(0, 0, 0), font=font)

    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def add_speed_color_legend(document: Document, section) -> None:
    legend_width_inches = content_width_inches(section) * 0.6
    legend_width_px = int(legend_width_inches * 96)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(
        io.BytesIO(render_speed_color_legend(legend_width_px)),
        width=Inches(legend_width_inches),
    )
    document.add_paragraph()


def add_title_page(document: Document, section, title: str, image_path: Path) -> None:
    if not image_path.is_file():
        raise ValueError(f"Изображение для титульной страницы не найдено: {image_path}")

    available_height = int(section.page_height - section.top_margin - section.bottom_margin)
    image_row_height = int(TITLE_IMAGE_BLOCK_HEIGHT)
    footer_row_height = int(Pt(36))
    title_row_height = available_height - image_row_height - footer_row_height

    table = document.add_table(rows=3, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _remove_table_borders(table)

    image_row = table.rows[0]
    image_row.height = image_row_height
    image_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    image_cell = image_row.cells[0]
    _set_cell_vertical_alignment(image_cell, "center")
    image_paragraph = image_cell.paragraphs[0]
    image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_paragraph.add_run().add_picture(str(image_path), width=TITLE_IMAGE_WIDTH)

    title_row = table.rows[1]
    title_row.height = title_row_height
    title_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    title_cell = title_row.cells[0]
    _set_cell_vertical_alignment(title_cell, "center")
    title_paragraph = title_cell.paragraphs[0]
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for line_index, line in enumerate(title.split("\n")):
        if line_index > 0:
            title_paragraph.add_run().add_break()
        run = title_paragraph.add_run(line)
        run.font.size = TITLE_FONT_SIZE
        run.bold = True

    footer_row = table.rows[2]
    footer_row.height = footer_row_height
    footer_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    footer_cell = footer_row.cells[0]
    _set_cell_vertical_alignment(footer_cell, "bottom")
    city_paragraph = footer_cell.paragraphs[0]
    city_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    city_paragraph.add_run(REPORT_CITY)
    year_paragraph = footer_cell.add_paragraph()
    year_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    year_paragraph.add_run(REPORT_YEAR)


def start_content_section(document: Document) -> None:
    section = document.add_section(WD_SECTION.NEW_PAGE)
    section.left_margin = PAGE_MARGIN
    section.right_margin = PAGE_MARGIN


def add_annotation_page(document: Document) -> None:
    start_content_section(document)
    heading = document.add_heading(ANNOTATION_HEADING, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for paragraph_text in ANNOTATION_PARAGRAPHS:
        paragraph = document.add_paragraph(paragraph_text)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for run in paragraph.runs:
            run.font.size = ANNOTATION_FONT_SIZE


def add_restrictions_list_page(
    document: Document,
    header: list[str],
    rows: list[list[str]],
    route: str,
) -> None:
    start_content_section(document)
    document.add_heading(RESTRICTIONS_LIST_HEADING, level=1)
    add_multi_row_table(
        document,
        RESTRICTIONS_TABLE_HEADERS,
        restrictions_table_rows(header, rows, route),
    )


def add_content_heading(document: Document, route_number: str) -> None:
    document.add_heading(
        CONTENT_HEADING_TEMPLATE.format(route_number=route_number),
        level=1,
    )


def add_map_snapshot(
    document: Document,
    section,
    segments: list[EventSegment],
    cache: dict[tuple, bytes],
    profile_points: list[SpeedProfilePoint],
) -> None:
    width_px = map_width_px(section)
    center_latitude, center_longitude = center_from_segments(segments)
    cache_key = map_cache_key(segments, width_px)
    if cache_key not in cache:
        cache[cache_key] = fetch_osm_map_image(
            center_latitude,
            center_longitude,
            segments,
            width_px,
            MAP_HEIGHT_PX,
            profile_points=profile_points,
        )

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(
        io.BytesIO(cache[cache_key]),
        width=Inches(content_width_inches(section)),
    )
    add_local_speed_profile_chart(
        document,
        section,
        center_latitude,
        center_longitude,
        width_px,
        profile_points,
    )


def add_local_speed_profile_chart(
    document: Document,
    section,
    center_latitude: float,
    center_longitude: float,
    width_px: int,
    profile_points: list[SpeedProfilePoint],
) -> None:
    visible_points = profile_points_in_map_view(
        profile_points,
        center_latitude,
        center_longitude,
        width_px,
        MAP_HEIGHT_PX,
        MAP_ZOOM,
    )
    if len(visible_points) < 2:
        return

    positions = [point.position_m for point in visible_points]
    speeds = [point.speed for point in visible_points]
    chart_bytes = render_speed_profile_chart(
        positions,
        speeds,
        width_px,
        LOCAL_SPEED_PROFILE_CHART_HEIGHT_PX,
        SPEED_PROFILE_CHART_TITLE,
    )
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(
        io.BytesIO(chart_bytes),
        width=Inches(content_width_inches(section)),
    )


def add_single_row_table(document: Document, header: list[str], row: list[str]) -> None:
    table = document.add_table(rows=2, cols=len(header))
    table.style = "Table Grid"

    for column_index, column_name in enumerate(header):
        cell = table.rows[0].cells[column_index]
        cell.text = column_name.strip()
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    for column_index in range(len(header)):
        value = row[column_index] if column_index < len(row) else ""
        table.rows[1].cells[column_index].text = value.strip()

    document.add_paragraph()


def add_multi_row_table(
    document: Document,
    header: list[str],
    rows: list[list[str]],
) -> None:
    table = document.add_table(rows=1 + len(rows), cols=len(header))
    table.style = "Table Grid"

    for column_index, column_name in enumerate(header):
        cell = table.rows[0].cells[column_index]
        cell.text = column_name.strip()
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    for row_index, row in enumerate(rows, start=1):
        for column_index in range(len(header)):
            value = row[column_index] if column_index < len(row) else ""
            table.rows[row_index].cells[column_index].text = value.strip()

    document.add_paragraph()


def parse_speed_profile_points(
    header: list[str],
    rows: list[list[str]],
) -> list[SpeedProfilePoint]:
    column_index = {name.strip(): index for index, name in enumerate(header)}
    position_index = column_index.get(PATH_METER_POS_COLUMN)
    speed_index = column_index.get(SPEED_KMPH_COLUMN)
    latitude_index = column_index.get(LAT_COLUMN)
    longitude_index = column_index.get(LONG_COLUMN)
    if None in (position_index, speed_index, latitude_index, longitude_index):
        raise ValueError(
            "В файле профиля скорости нет столбцов "
            f"{PATH_METER_POS_COLUMN!r}, {SPEED_KMPH_COLUMN!r}, "
            f"{LAT_COLUMN!r} и/или {LONG_COLUMN!r}"
        )

    points: list[SpeedProfilePoint] = []
    for row in rows:
        if max(position_index, speed_index, latitude_index, longitude_index) >= len(row):
            continue
        try:
            points.append(
                SpeedProfilePoint(
                    position_m=float(row[position_index].strip()),
                    speed=float(row[speed_index].strip()),
                    latitude=float(row[latitude_index].strip()),
                    longitude=float(row[longitude_index].strip()),
                )
            )
        except ValueError:
            continue

    if not points:
        raise ValueError("В файле профиля скорости нет числовых данных")

    return points


def render_speed_profile_chart(
    positions: list[float],
    speeds: list[float],
    width_px: int,
    height_px: int,
    title: str,
) -> bytes:
    image = Image.new("RGB", (width_px, height_px), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    title_font = _system_font(SPEED_PROFILE_CHART_TITLE_FONT_SIZE)
    axis_font = _system_font(SPEED_PROFILE_CHART_AXIS_FONT_SIZE)

    plot_left = SPEED_PROFILE_CHART_MARGIN_LEFT
    plot_right = width_px - SPEED_PROFILE_CHART_MARGIN_RIGHT
    plot_top = SPEED_PROFILE_CHART_MARGIN_TOP
    plot_bottom = height_px - SPEED_PROFILE_CHART_MARGIN_BOTTOM

    min_position = min(positions)
    max_position = max(positions)
    min_speed = min(speeds)
    max_speed = max(speeds)
    if min_position == max_position:
        max_position += 1.0
    if min_speed == max_speed:
        max_speed += 1.0

    def to_plot_x(position: float) -> float:
        return plot_left + (position - min_position) / (max_position - min_position) * (
            plot_right - plot_left
        )

    def to_plot_y(speed: float) -> float:
        return plot_bottom - (speed - min_speed) / (max_speed - min_speed) * (
            plot_bottom - plot_top
        )

    title_bbox = draw.textbbox((0, 0), title, font=title_font)
    title_width = title_bbox[2] - title_bbox[0]
    draw.text(
        ((width_px - title_width) / 2, 10),
        title,
        fill=(0, 0, 0),
        font=title_font,
    )

    draw.rectangle(
        (plot_left, plot_top, plot_right, plot_bottom),
        outline=(0, 0, 0),
        width=1,
    )

    for grid_index in range(5):
        fraction = grid_index / 4
        grid_y = plot_bottom - fraction * (plot_bottom - plot_top)
        draw.line((plot_left, grid_y, plot_right, grid_y), fill=(220, 220, 220), width=1)
        speed_value = min_speed + fraction * (max_speed - min_speed)
        label = f"{speed_value:.0f}"
        draw.text((8, grid_y - 6), label, fill=(0, 0, 0), font=axis_font)

    for grid_index in range(5):
        fraction = grid_index / 4
        grid_x = plot_left + fraction * (plot_right - plot_left)
        draw.line((grid_x, plot_top, grid_x, plot_bottom), fill=(220, 220, 220), width=1)
        position_value = min_position + fraction * (max_position - min_position)
        label = f"{position_value:.0f}"
        label_bbox = draw.textbbox((0, 0), label, font=axis_font)
        label_width = label_bbox[2] - label_bbox[0]
        draw.text(
            (grid_x - label_width / 2, plot_bottom + 8),
            label,
            fill=(0, 0, 0),
            font=axis_font,
        )

    x_label_bbox = draw.textbbox((0, 0), ROUTE_METER_AXIS_LABEL, font=axis_font)
    x_label_width = x_label_bbox[2] - x_label_bbox[0]
    draw.text(
        ((plot_left + plot_right - x_label_width) / 2, height_px - 18),
        ROUTE_METER_AXIS_LABEL,
        fill=(0, 0, 0),
        font=axis_font,
    )

    y_label_bbox = draw.textbbox((0, 0), SPEED_AXIS_LABEL, font=axis_font)
    y_label_width = y_label_bbox[2] - y_label_bbox[0]
    draw.text(
        (plot_left - y_label_width - 8, (plot_top + plot_bottom) / 2),
        SPEED_AXIS_LABEL,
        fill=(0, 0, 0),
        font=axis_font,
    )

    plot_points = [
        (to_plot_x(position), to_plot_y(speed))
        for position, speed in zip(positions, speeds, strict=True)
    ]
    if len(plot_points) >= 2:
        draw.line(plot_points, fill=(0, 102, 204), width=2)
    elif plot_points:
        x, y = plot_points[0]
        draw.ellipse((x - 2, y - 2, x + 2, y + 2), fill=(0, 102, 204))

    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def add_row_sections(
    document: Document,
    header: list[str],
    rows: list[list[str]],
    route_number: str,
    profile_points: list[SpeedProfilePoint],
) -> None:
    add_content_heading(document, route_number)
    section = document.sections[-1]
    add_speed_color_legend(document, section)
    display_header = label_header(header)
    map_cache: dict[tuple, bytes] = {}
    row_groups = group_rows_for_maps(header, rows, map_width_px(section))

    for group in row_groups:
        segments = event_segments_from_rows(header, group)
        if segments:
            center_latitude, center_longitude = center_from_segments(segments)
            width_px = map_width_px(section)
            try:
                add_map_snapshot(document, section, segments, map_cache, profile_points)
            except OSError as error:
                print(
                    f"Предупреждение: не удалось загрузить карту "
                    f"({center_latitude}, {center_longitude}): {error}",
                    file=sys.stderr,
                )
                add_local_speed_profile_chart(
                    document,
                    section,
                    center_latitude,
                    center_longitude,
                    width_px,
                    profile_points,
                )
        if len(group) == 1:
            add_single_row_table(document, display_header, group[0])
        else:
            add_multi_row_table(document, display_header, group)


def build_report(
    event_path: Path,
    extention_path: Path,
    output_path: Path,
    route: str,
    delimiter: str,
    encoding: str,
) -> None:
    header, rows = read_table(event_path, delimiter=delimiter, encoding=encoding)
    extention_header, extention_rows = read_table(
        extention_path,
        delimiter=delimiter,
        encoding=encoding,
    )
    header, all_rows = transform_table(header, rows)
    profile_points = parse_speed_profile_points(extention_header, extention_rows)
    route_number = route_number_from_route(route)

    document = Document()
    section = document.sections[0]
    section.left_margin = PAGE_MARGIN
    section.right_margin = PAGE_MARGIN

    add_title_page(document, section, report_title_for(event_path, route=route), TITLE_IMAGE_PATH)
    add_annotation_page(document)
    add_restrictions_list_page(document, header, all_rows, route)
    start_content_section(document)
    add_row_sections(document, header, all_rows, route_number, profile_points)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Создаёт отчёт Word (.docx) на основе TSV профиля скорости маршрута TAD.",
    )
    parser.add_argument(
        "input_file",
        nargs="?",
        type=Path,
        help="Путь к *.event.tsv (если не указан — ищем пару файлов по --route)",
    )
    parser.add_argument(
        "--route",
        help=(
            "Маршрут, например 001.9 → "
            f"{DEFAULT_DATA_ROOT}/001.9/{ROUTE_EXTENDED_SUBDIR}/"
        ),
    )
    parser.add_argument(
        "--vehicle",
        help=(
            "Имя модели в файле профиля, например Bogatyr71-923M → "
            f"{SPEED_PROFILE_FILE_PREFIX}Bogatyr71-923M{SPEED_PROFILE_EVENT_SUFFIX}.tsv"
        ),
    )
    parser.add_argument(
        "--list",
        action="store_true",
        help="Показать доступные TSV-файлы профиля скорости",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Путь к выходному .doc",
    )
    parser.add_argument(
        "-d",
        "--delimiter",
        default="\t",
        help="Разделитель (по умолчанию: табуляция для TSV)",
    )
    parser.add_argument(
        "-e",
        "--encoding",
        default="utf-8",
        help="Кодировка (по умолчанию: utf-8)",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])

    if args.list:
        if not DEFAULT_DATA_ROOT.is_dir():
            print(f"Ошибка: папка не найдена: {DEFAULT_DATA_ROOT}", file=sys.stderr)
            return 1
        files = list_all_speed_profile_event_files()
        if not files:
            print(f"Файлы профиля скорости не найдены в {DEFAULT_DATA_ROOT}/*/extended/")
            return 0
        for path in files:
            print(path)
        return 0

    try:
        event_path, extention_path, route = resolve_input_files(
            input_file=args.input_file,
            route=args.route,
            vehicle_name=args.vehicle,
        )
    except ValueError as error:
        print(f"Ошибка: {error}", file=sys.stderr)
        return 1

    output_path = args.output
    if output_path is None:
        output_path = Path.cwd() / event_path.with_suffix(".doc").name
    else:
        output_path = output_path.expanduser().resolve()

    try:
        build_report(
            event_path=event_path,
            extention_path=extention_path,
            output_path=output_path,
            route=route,
            delimiter=args.delimiter,
            encoding=args.encoding,
        )
    except ValueError as error:
        print(f"Ошибка: {error}", file=sys.stderr)
        return 1

    print(f"Отчёт сохранён: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
