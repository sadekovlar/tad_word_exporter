# tad_word_exporter

Генераторы отчётов Word (.docx) на основе TSV-файлов TAD.

| Скрипт | Назначение |
|--------|------------|
| `route_speed_profile_word_report.py` | Паспорт маршрута — профиль скорости |
| `traffic_lights_extended_word_report.py` | Паспорт маршрута — карта светофоров |
| `generate_all_reports.py` | Пакетная генерация отчётов по всем маршрутам |

## Требования

- Python 3.10+
- Доступ в интернет при генерации отчётов (загрузка карт OpenStreetMap)

## Установка

```shell
cd tad_word_exporter
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Структура данных

По умолчанию скрипты ищут данные в каталоге `DEFAULT_DATA_ROOT` (константа в начале каждого `.py`):

```
/Users/rinat/Downloads/result/msq/
  001.9/
    events/
      traffic_lights_extended.tsv
    extended/
      route.speed_profile.<модель>.event.tsv
      route.speed_profile.<модель>.extention.tsv
```

`<модель>` — произвольное имя, например `Bogatyr71-923M`. Если в папке несколько профилей, укажите `--vehicle`.

Чтобы использовать другой каталог данных, измените `DEFAULT_DATA_ROOT` в нужном скрипте или передайте путь к TSV первым аргументом (`input_file`).

## Профиль скорости

```shell
python route_speed_profile_word_report.py --route 001.9
```

Создаст файл `route.speed_profile.<модель>.event.doc` в текущей папке.

Другие примеры:

```shell
python route_speed_profile_word_report.py --route 001.9 -o report.doc
python route_speed_profile_word_report.py --route 001.9 --vehicle Bogatyr71-923M
python route_speed_profile_word_report.py /path/to/route.speed_profile.Model.event.tsv --route 001.9
python route_speed_profile_word_report.py --list
```

### Состав отчёта (профиль скорости)

1. Титульный лист
2. Аннотация
3. Перечень ограничений (полная таблица, включая TRS) и цветовая шкала скорости
4. Таблицы и карты по участкам с локальным графиком профиля под каждой картой

### Аргументы (`route_speed_profile_word_report.py`)

| Аргумент | Описание |
|----------|----------|
| `input_file` | Путь к `*.event.tsv` (необязательно, если указан `--route`) |
| `--route` | Маршрут, например `001.9` |
| `--vehicle` | Имя модели в имени файла, если профилей несколько |
| `--list` | Показать найденные `*.event.tsv` профиля скорости |
| `-o`, `--output` | Путь к выходному `.doc` |
| `-d`, `--delimiter` | Разделитель (по умолчанию: табуляция) |
| `-e`, `--encoding` | Кодировка (по умолчанию: `utf-8`) |

Пара `*.event.tsv` / `*.extention.tsv` обязательна: точки профиля на картах и графики берутся из extention-файла.

## Светофоры

```shell
python traffic_lights_extended_word_report.py --route 001.9
```

Создаст файл `traffic_lights_extended.doc` в текущей папке.

```shell
python traffic_lights_extended_word_report.py --route 001.9 -o report.doc
python traffic_lights_extended_word_report.py --list
```

### Аргументы (`traffic_lights_extended_word_report.py`)

| Аргумент | Описание |
|----------|----------|
| `input_file` | Путь к TSV (необязательно, если указан `--route`) |
| `--route` | Маршрут, например `001.9` |
| `--list` | Показать доступные файлы светофоров |
| `-o`, `--output` | Путь к выходному `.doc` |
| `-d`, `--delimiter` | Разделитель (по умолчанию: табуляция) |
| `-e`, `--encoding` | Кодировка (по умолчанию: `utf-8`) |

## Файлы проекта

| Файл | Назначение |
|------|------------|
| `image.png` | Логотип на титульном листе (обязателен) |
| `requirements.txt` | Зависимости Python |
| `.venv/` | Виртуальное окружение (не передаётся, создаётся локально) |

## Формат TSV

Первая строка — заголовки, вторая (опционально) — типы полей, далее данные:

```tsv
start	stop	start_e	start_n	stop_e	stop_n	idx	lim
string	string	double	double	double	double	string	string
0.00	10.80	27.605151	53.906190	27.605024	53.906252	SW.100017	15.0
```

## Зависимости

См. `requirements.txt`:

- `python-docx` — создание Word-документов
- `Pillow` — карты, графики, легенда

Остальное — стандартная библиотека Python (`csv`, `urllib`, `colorsys` и т.д.).

## Пакетная генерация по всем маршрутам

Скрипт `generate_all_reports.py` обходит все папки в `msq` и для каждого маршрута запускает оба генератора (если есть исходные TSV):

```shell
python generate_all_reports.py
```

Отчёты сохраняются в `./output/<маршрут>/`:

```
output/
  001.9/
    traffic_lights_extended.doc
    route.speed_profile.Bogatyr71-923M.event.doc
```

Полезные опции:

```shell
python generate_all_reports.py --dry-run
python generate_all_reports.py --route 001.9 --route 001.10
python generate_all_reports.py -o /path/to/reports
python generate_all_reports.py --data-root /path/to/msq
python generate_all_reports.py --skip-traffic-lights
python generate_all_reports.py --vehicle Bogatyr71-923M
```

Генерация всех маршрутов может занять много времени (загрузка карт OSM для каждого отчёта).
