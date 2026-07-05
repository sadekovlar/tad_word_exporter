#!/usr/bin/env python3
"""Генерирует полный комплект Word-отчётов по всем маршрутам в msq."""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

DEFAULT_DATA_ROOT = Path("/Users/rinat/Downloads/result/msq")
SCRIPT_DIR = Path(__file__).resolve().parent
SPEED_PROFILE_SCRIPT = SCRIPT_DIR / "route_speed_profile_word_report.py"
TRAFFIC_LIGHTS_SCRIPT = SCRIPT_DIR / "traffic_lights_extended_word_report.py"
ROUTE_EVENTS_SUBDIR = "events"
ROUTE_EXTENDED_SUBDIR = "extended"
TRAFFIC_LIGHTS_FILENAME = "traffic_lights_extended.tsv"
SPEED_PROFILE_FILE_PREFIX = "route.speed_profile."
SPEED_PROFILE_EVENT_SUFFIX = ".event"
TRAFFIC_LIGHTS_OUTPUT_NAME = "traffic_lights_extended.doc"


def is_speed_profile_event_file(path: Path) -> bool:
    return (
        path.suffix == ".tsv"
        and path.stem.startswith(SPEED_PROFILE_FILE_PREFIX)
        and path.stem.endswith(SPEED_PROFILE_EVENT_SUFFIX)
    )


def list_routes(data_root: Path) -> list[str]:
    if not data_root.is_dir():
        return []

    return sorted(
        route_dir.name
        for route_dir in data_root.iterdir()
        if route_dir.is_dir() and not route_dir.name.startswith(".")
    )


def traffic_lights_source(data_root: Path, route: str) -> Path | None:
    source_path = data_root / route / ROUTE_EVENTS_SUBDIR / TRAFFIC_LIGHTS_FILENAME
    if source_path.is_file():
        return source_path
    return None


def speed_profile_event_files(data_root: Path, route: str) -> list[Path]:
    extended_dir = data_root / route / ROUTE_EXTENDED_SUBDIR
    if not extended_dir.is_dir():
        return []

    return sorted(
        path
        for path in extended_dir.iterdir()
        if path.is_file() and is_speed_profile_event_file(path)
    )


def run_report_script(script_path: Path, args: list[str], dry_run: bool) -> int:
    command = [sys.executable, str(script_path), *args]
    label = " ".join(command)
    print(f"  $ {label}")
    if dry_run:
        return 0

    completed = subprocess.run(command, cwd=SCRIPT_DIR, check=False)
    return completed.returncode


def generate_traffic_lights_report(
    route: str,
    data_root: Path,
    output_dir: Path,
    dry_run: bool,
) -> tuple[bool, int]:
    source_path = traffic_lights_source(data_root, route)
    if source_path is None:
        print(f"[{route}] светофоры: пропуск — нет {TRAFFIC_LIGHTS_FILENAME}")
        return False, 0

    route_output_dir = output_dir / route
    output_path = route_output_dir / TRAFFIC_LIGHTS_OUTPUT_NAME
    exit_code = run_report_script(
        TRAFFIC_LIGHTS_SCRIPT,
        ["--route", route, "-o", str(output_path)],
        dry_run=dry_run,
    )
    if exit_code == 0:
        print(f"[{route}] светофоры: OK → {output_path}")
    else:
        print(f"[{route}] светофоры: ошибка (код {exit_code})", file=sys.stderr)
    return True, exit_code


def generate_speed_profile_reports(
    route: str,
    data_root: Path,
    output_dir: Path,
    vehicle_name: str | None,
    dry_run: bool,
) -> tuple[int, int]:
    event_files = speed_profile_event_files(data_root, route)
    if not event_files:
        print(f"[{route}] профиль скорости: пропуск — нет *.event.tsv")
        return 0, 0

    if vehicle_name:
        event_files = [
            path
            for path in event_files
            if path.stem
            == f"{SPEED_PROFILE_FILE_PREFIX}{vehicle_name}{SPEED_PROFILE_EVENT_SUFFIX}"
        ]
        if not event_files:
            print(
                f"[{route}] профиль скорости: пропуск — нет профиля для vehicle={vehicle_name!r}",
                file=sys.stderr,
            )
            return 0, 1

    route_output_dir = output_dir / route
    attempted = 0
    failures = 0

    for event_path in event_files:
        attempted += 1
        output_path = route_output_dir / event_path.with_suffix(".doc").name
        script_args = ["--route", route, "-o", str(output_path)]
        vehicle = event_path.stem[
            len(SPEED_PROFILE_FILE_PREFIX) : -len(SPEED_PROFILE_EVENT_SUFFIX)
        ]
        if len(event_files) > 1 or vehicle_name:
            script_args.extend(["--vehicle", vehicle])

        exit_code = run_report_script(
            SPEED_PROFILE_SCRIPT,
            script_args,
            dry_run=dry_run,
        )
        if exit_code == 0:
            print(f"[{route}] профиль скорости: OK → {output_path}")
        else:
            failures += 1
            print(
                f"[{route}] профиль скорости ({event_path.name}): ошибка (код {exit_code})",
                file=sys.stderr,
            )

    return attempted, failures


def generate_route_reports(
    route: str,
    data_root: Path,
    output_dir: Path,
    *,
    skip_traffic_lights: bool,
    skip_speed_profile: bool,
    vehicle_name: str | None,
    dry_run: bool,
) -> tuple[int, int]:
    print(f"\n=== Маршрут {route} ===")
    route_output_dir = output_dir / route
    if not dry_run:
        route_output_dir.mkdir(parents=True, exist_ok=True)

    attempted = 0
    failures = 0

    if not skip_traffic_lights:
        ran, exit_code = generate_traffic_lights_report(
            route,
            data_root,
            output_dir,
            dry_run=dry_run,
        )
        if ran:
            attempted += 1
            if exit_code != 0:
                failures += 1

    if not skip_speed_profile:
        speed_attempted, speed_failures = generate_speed_profile_reports(
            route,
            data_root,
            output_dir,
            vehicle_name=vehicle_name,
            dry_run=dry_run,
        )
        attempted += speed_attempted
        failures += speed_failures

    return attempted, failures


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Запускает генерацию отчётов по светофорам и профилю скорости "
            "для всех маршрутов в каталоге msq."
        ),
    )
    parser.add_argument(
        "--data-root",
        type=Path,
        default=DEFAULT_DATA_ROOT,
        help=f"Корень данных (по умолчанию: {DEFAULT_DATA_ROOT})",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=SCRIPT_DIR / "output",
        help="Каталог для сохранения отчётов (по умолчанию: ./output)",
    )
    parser.add_argument(
        "--route",
        action="append",
        dest="routes",
        metavar="ROUTE",
        help="Обработать только указанный маршрут (можно повторять)",
    )
    parser.add_argument(
        "--vehicle",
        help="Генерировать профиль скорости только для указанной модели",
    )
    parser.add_argument(
        "--skip-traffic-lights",
        action="store_true",
        help="Не генерировать отчёты по светофорам",
    )
    parser.add_argument(
        "--skip-speed-profile",
        action="store_true",
        help="Не генерировать отчёты по профилю скорости",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Показать команды без запуска",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    data_root = args.data_root.expanduser().resolve()
    output_dir = args.output.expanduser().resolve()

    if not data_root.is_dir():
        print(f"Ошибка: папка не найдена: {data_root}", file=sys.stderr)
        return 1

    if not SPEED_PROFILE_SCRIPT.is_file() or not TRAFFIC_LIGHTS_SCRIPT.is_file():
        print("Ошибка: не найдены скрипты генерации отчётов рядом с generate_all_reports.py", file=sys.stderr)
        return 1

    routes = args.routes or list_routes(data_root)
    if not routes:
        print(f"Маршруты не найдены в {data_root}", file=sys.stderr)
        return 1

    if not args.dry_run:
        output_dir.mkdir(parents=True, exist_ok=True)

    print(f"Данные: {data_root}")
    print(f"Выход:  {output_dir}")
    print(f"Маршрутов: {len(routes)}")

    total_attempted = 0
    total_failures = 0

    for route in routes:
        attempted, failures = generate_route_reports(
            route,
            data_root,
            output_dir,
            skip_traffic_lights=args.skip_traffic_lights,
            skip_speed_profile=args.skip_speed_profile,
            vehicle_name=args.vehicle,
            dry_run=args.dry_run,
        )
        total_attempted += attempted
        total_failures += failures

    print(
        f"\nГотово: запущено {total_attempted}, "
        f"ошибок {total_failures}, маршрутов {len(routes)}"
    )
    return 1 if total_failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
