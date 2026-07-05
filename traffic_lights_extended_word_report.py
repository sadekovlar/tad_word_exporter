#!/usr/bin/env python3
"""Создаёт отчёт Word (.docx) на основе TSV/CSV-файлов TAD."""

from __future__ import annotations

import argparse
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
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw

DEFAULT_DATA_ROOT = Path("/Users/rinat/Downloads/result/msq")
ROUTE_EVENTS_SUBDIR = "events"
TRAFFIC_LIGHTS_FILENAME = "traffic_lights_extended.tsv"
REPORT_CITY = "г.Минск"
REPORT_YEAR = "2026"
TITLE_FONT_SIZE = Pt(20)
TITLE_IMAGE_PATH = Path(__file__).resolve().parent / "image.png"
TITLE_IMAGE_WIDTH = Inches(2.5)
TITLE_IMAGE_BLOCK_HEIGHT = TITLE_IMAGE_WIDTH * (111 / 316) + Pt(12)
REPORT_TITLE_TEMPLATE = (
    "ПАСПОРТ МАРШРУТА\n"
    "ДЛЯ СИСТЕМЫ АКТИВНОЙ БЕЗОПАСНОСТИ И ПОМОЩИ ВОДИТЕЛЮ COGNITIVE TRAM PILOT\n"
    "МАРШРУТ 1 ПРОФИЛЬ №{route_number} (КАРТА СВЕТОФОРОВ)"
)

def route_events_dir(route: str) -> Path:
    return DEFAULT_DATA_ROOT / route / ROUTE_EVENTS_SUBDIR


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


DROP_COLUMNS = {"geomap_id"}
MERGE_COLUMN_GROUPS = (
    (("at_e", "at_n"), "at_e, at_n"),
    (("stop_line_e", "stop_line_n"), "stop_line_e, stop_line_n"),
)
COLUMN_LABELS = {
    "type": "тип светофора",
    "at_m": "светофор,\nметр маршрута",
    "stop_line_m": "стоп-линия,\nметр маршрута",
    "side": "сторона",
    "group_id": "номер группы",
    "at_e, at_n": "светофор,\nкоординаты GPS/ГЛОНАСС",
    "stop_line_e, stop_line_n": "стоп-линия,\nкоординаты GPS/ГЛОНАСС",
}
GROUP_COLUMN = "group_id"
COORDINATES_COLUMN = "at_e, at_n"
STOP_LINE_COLUMN = "stop_line_e, stop_line_n"
MAP_ZOOM = 19
MAP_TILE_SIZE = 256
MAP_PADDING_PX = 60
MAP_MIN_HEIGHT_PX = 220
MAP_MARKER_RADIUS = 5
MAP_USER_AGENT = "tad_word_exporter/1.0"
PAGE_MARGIN = Inches(0.8)
EMU_PER_INCH = 914400
CONTENT_HEADING_TEMPLATE = "Таблица светофоров маршрута {route_number}"
MARKER_COLORS = {
    "red": (255, 0, 0),
    "yellow": (255, 215, 0),
    "blue": (0, 0, 255),
}
TRAFFIC_LIGHT_MARKER_COLORS = {
    "автомобильный": "red",
    "трамвайный": "yellow",
    "rgrl": "red",
    "rgtl": "red",
    "whtl": "yellow",
    "wmtl": "yellow",
}
MAP_LEGEND_ITEMS = (
    ("red", "красный", "автомобильный"),
    ("blue", "синий", "стоп-линия"),
    ("yellow", "желтый", "трамвайный"),
)


class MapPoint(NamedTuple):
    latitude: float
    longitude: float
    color: str
TYPE_LABELS = {
    "whtl": "трамвайный",
    "wmtl": "трамвайный",
    "rgrl": "автомобильный",
    "rgtl": "автомобильный",
}
SIDE_LABELS = {
    "left": "слева",
    "right": "справа",
}


def format_type_value(value: str) -> str:
    return TYPE_LABELS.get(value.strip().lower(), value)


def format_side_value(value: str) -> str:
    return SIDE_LABELS.get(value.strip().lower(), value)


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


def markers_from_group(header: list[str], rows: list[list[str]]) -> list[MapPoint]:
    type_index = header.index("type")
    traffic_light_index = header.index(COORDINATES_COLUMN)
    stop_line_index = header.index(STOP_LINE_COLUMN)
    markers: list[MapPoint] = []

    for row in rows:
        traffic_light = parse_coordinates(
            row[traffic_light_index] if traffic_light_index < len(row) else ""
        )
        if traffic_light is not None:
            type_value = row[type_index].strip().lower() if type_index < len(row) else ""
            color = TRAFFIC_LIGHT_MARKER_COLORS.get(type_value, "red")
            markers.append(MapPoint(traffic_light[0], traffic_light[1], color))

        stop_line = parse_coordinates(
            row[stop_line_index] if stop_line_index < len(row) else ""
        )
        if stop_line is not None:
            markers.append(MapPoint(stop_line[0], stop_line[1], "blue"))

    return markers


def center_from_markers(markers: list[MapPoint]) -> tuple[float, float]:
    latitude = sum(marker.latitude for marker in markers) / len(markers)
    longitude = sum(marker.longitude for marker in markers) / len(markers)
    return latitude, longitude


def content_width_inches(section) -> float:
    content_width = section.page_width - section.left_margin - section.right_margin
    return content_width / EMU_PER_INCH


def map_dimensions(section, markers: list[MapPoint]) -> tuple[int, int]:
    width_px = int(content_width_inches(section) * 96)

    marker_y_values = [
        _lat_lon_to_pixel(marker.latitude, marker.longitude, MAP_ZOOM)[1]
        for marker in markers
    ]
    span_y = max(marker_y_values) - min(marker_y_values) + 2 * MAP_PADDING_PX
    height_px = max(int(span_y), MAP_MIN_HEIGHT_PX)

    return width_px, height_px


def map_cache_key(markers: list[MapPoint], width_px: int, height_px: int) -> tuple:
    return (width_px, height_px, map_cache_key_markers(markers))


def map_cache_key_markers(markers: list[MapPoint]) -> tuple[tuple[float, float, str], ...]:
    return tuple(
        sorted(
            (round(marker.latitude, 6), round(marker.longitude, 6), marker.color)
            for marker in markers
        )
    )


def _lat_lon_to_pixel(latitude: float, longitude: float, zoom: int) -> tuple[float, float]:
    latitude_rad = math.radians(latitude)
    scale = 2.0 ** zoom
    pixel_x = (longitude + 180.0) / 360.0 * scale * MAP_TILE_SIZE
    pixel_y = (
        (1.0 - math.asinh(math.tan(latitude_rad)) / math.pi) / 2.0 * scale * MAP_TILE_SIZE
    )
    return pixel_x, pixel_y


def _draw_map_marker(draw: ImageDraw.ImageDraw, x: int, y: int, color_name: str) -> None:
    radius = MAP_MARKER_RADIUS
    fill_color = MARKER_COLORS[color_name]
    draw.ellipse(
        (x - radius, y - radius, x + radius, y + radius),
        fill=fill_color,
        outline=(0, 0, 0),
        width=1,
    )


def fetch_osm_map_image(
    center_latitude: float,
    center_longitude: float,
    markers: list[MapPoint],
    width_px: int,
    height_px: int,
) -> bytes:
    center_x, center_y = _lat_lon_to_pixel(center_latitude, center_longitude, MAP_ZOOM)
    left = int(center_x - width_px // 2)
    top = int(center_y - height_px // 2)
    right = left + width_px
    bottom = top + height_px

    tile_x_min = left // MAP_TILE_SIZE
    tile_y_min = top // MAP_TILE_SIZE
    tile_x_max = (right - 1) // MAP_TILE_SIZE
    tile_y_max = (bottom - 1) // MAP_TILE_SIZE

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

    for marker in markers:
        marker_x, marker_y = _lat_lon_to_pixel(marker.latitude, marker.longitude, MAP_ZOOM)
        map_x = int(marker_x - left)
        map_y = int(marker_y - top)
        _draw_map_marker(draw, map_x, map_y, marker.color)

    buffer = io.BytesIO()
    map_image.save(buffer, format="PNG")
    return buffer.getvalue()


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
        if column_name in DROP_COLUMNS or column_name in merged_secondary_columns:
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
            if column_name in DROP_COLUMNS or column_name in merged_secondary_columns:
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
                if column_name == "type":
                    value = format_type_value(value)
                elif column_name == "side":
                    value = format_side_value(value)
            output_row.append(value)
        output_rows.append(output_row)

    return output_header, output_rows


def label_header(header: list[str]) -> list[str]:
    return [COLUMN_LABELS.get(column_name, column_name) for column_name in header]


def group_rows_by(header: list[str], rows: list[list[str]], column_name: str) -> list[list[list[str]]]:
    column_index = header.index(column_name)
    group_order: list[str] = []
    grouped_rows: dict[str, list[list[str]]] = {}

    for row in rows:
        group_id = row[column_index] if column_index < len(row) else ""
        if group_id not in grouped_rows:
            group_order.append(group_id)
            grouped_rows[group_id] = []
        grouped_rows[group_id].append(row)

    return [grouped_rows[group_id] for group_id in group_order]


def list_source_files(data_dir: Path) -> list[Path]:
    if not data_dir.is_dir():
        return []

    return sorted(
        path
        for path in data_dir.iterdir()
        if path.is_file() and path.suffix == ".tsv"
    )


def list_all_event_files() -> list[Path]:
    if not DEFAULT_DATA_ROOT.is_dir():
        return []

    files: list[Path] = []
    for route_dir in sorted(DEFAULT_DATA_ROOT.iterdir()):
        if not route_dir.is_dir():
            continue
        event_file = route_events_dir(route_dir.name) / TRAFFIC_LIGHTS_FILENAME
        if event_file.is_file():
            files.append(event_file)
    return files


def resolve_input_file(
    input_file: Path | None,
    route: str | None,
) -> tuple[Path, str]:
    if input_file is not None:
        path = input_file.expanduser().resolve()
        if not path.is_file():
            raise ValueError(f"Файл не найден: {path}")

        route_id = route or route_from_data_path(path)
        if route_id is None:
            raise ValueError(
                "Не удалось определить маршрут. Укажите --route, например 001.9"
            )
        return path, route_id

    if route is None:
        raise ValueError("Укажите файл или маршрут через --route, например 001.9")

    source_path = route_events_dir(route) / TRAFFIC_LIGHTS_FILENAME
    if not source_path.is_file():
        raise ValueError(f"Файл не найден: {source_path}")

    return source_path, route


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


def add_content_heading(document: Document, route_number: str) -> None:
    document.add_heading(
        CONTENT_HEADING_TEMPLATE.format(route_number=route_number),
        level=1,
    )


def add_map_legend(document: Document) -> None:
    paragraph = document.add_paragraph()
    for index, (color_name, color_label, description) in enumerate(MAP_LEGEND_ITEMS):
        if index > 0:
            paragraph.add_run("  ")
        color_run = paragraph.add_run(color_label)
        red, green, blue = MARKER_COLORS[color_name]
        color_run.font.color.rgb = RGBColor(red, green, blue)
        paragraph.add_run(f" — {description}")


def add_map_snapshot(
    document: Document,
    section,
    markers: list[MapPoint],
    cache: dict[tuple, bytes],
) -> None:
    width_px, height_px = map_dimensions(section, markers)
    cache_key = map_cache_key(markers, width_px, height_px)
    if cache_key not in cache:
        center_latitude, center_longitude = center_from_markers(markers)
        cache[cache_key] = fetch_osm_map_image(
            center_latitude,
            center_longitude,
            markers,
            width_px,
            height_px,
        )

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(
        io.BytesIO(cache[cache_key]),
        width=Inches(content_width_inches(section)),
    )


def add_table(document: Document, header: list[str], rows: list[list[str]]) -> None:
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


def add_grouped_tables(
    document: Document,
    header: list[str],
    rows: list[list[str]],
    route_number: str,
) -> None:
    add_content_heading(document, route_number)
    add_map_legend(document)
    display_header = label_header(header)
    section = document.sections[-1]
    map_cache: dict[tuple, bytes] = {}

    for group_rows in group_rows_by(header, rows, GROUP_COLUMN):
        markers = markers_from_group(header, group_rows)
        if markers:
            try:
                add_map_snapshot(document, section, markers, map_cache)
            except OSError as error:
                center_latitude, center_longitude = center_from_markers(markers)
                print(
                    f"Предупреждение: не удалось загрузить карту "
                    f"({center_latitude}, {center_longitude}): {error}",
                    file=sys.stderr,
                )
        add_table(document, display_header, group_rows)


def build_report(
    source_path: Path,
    output_path: Path,
    route: str,
    delimiter: str,
    encoding: str,
) -> None:
    header, rows = read_table(source_path, delimiter=delimiter, encoding=encoding)
    header, rows = transform_table(header, rows)
    route_number = route_number_from_route(route)

    document = Document()
    section = document.sections[0]
    section.left_margin = PAGE_MARGIN
    section.right_margin = PAGE_MARGIN

    add_title_page(document, section, report_title_for(source_path, route=route), TITLE_IMAGE_PATH)
    start_content_section(document)
    add_grouped_tables(
        document,
        header,
        rows,
        route_number,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Создаёт отчёт Word (.docx) на основе TSV/CSV-файлов TAD.",
    )
    parser.add_argument(
        "input_file",
        nargs="?",
        type=Path,
        help="Путь к TSV (если не указан — ищем по --route)",
    )
    parser.add_argument(
        "--route",
        help=(
            "Маршрут, например 001.9 → "
            f"{DEFAULT_DATA_ROOT}/001.9/{ROUTE_EVENTS_SUBDIR}/{TRAFFIC_LIGHTS_FILENAME}"
        ),
    )
    parser.add_argument(
        "--list",
        action="store_true",
        help="Показать доступные TSV-файлы светофоров",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Путь к выходному .docx",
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
        files = list_all_event_files()
        if not files:
            print(
                f"Файлы светофоров не найдены в "
                f"{DEFAULT_DATA_ROOT}/*/{ROUTE_EVENTS_SUBDIR}/{TRAFFIC_LIGHTS_FILENAME}"
            )
            return 0
        for path in files:
            print(path)
        return 0

    try:
        source_path, route = resolve_input_file(
            input_file=args.input_file,
            route=args.route,
        )
    except ValueError as error:
        print(f"Ошибка: {error}", file=sys.stderr)
        return 1

    output_path = args.output
    if output_path is None:
        output_path = Path.cwd() / f"msq.{route}.{TRAFFIC_LIGHTS_FILENAME.replace('.tsv', '.doc')}"
    else:
        output_path = output_path.expanduser().resolve()

    try:
        build_report(
            source_path=source_path,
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
