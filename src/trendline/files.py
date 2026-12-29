"""Reading and writing entries as files. Columns are known by their headers."""

import csv
import datetime as dt
import re
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import NamedTuple
from zipfile import BadZipFile

lazy from openpyxl import load_workbook
lazy from openpyxl.utils.exceptions import InvalidFileException

from trendline.entries import (
    MAX_KCAL,
    BodyFat,
    Entry,
    Food,
    Measurements,
    WeighIn,
    explain,
    not_over,
    number,
    percent_range,
    possible_date,
    read_date,
)
from trendline.planning import overlapping, possible_break
from trendline.profile import CM_PER, KG_PER
from trendline.store import Store
from trendline.targets import Break

DAILY = (WeighIn, Food, Measurements)
BODY_FAT = ("body_fat", "body_fat_method", "body_fat_device")
AMOUNTS = [name for kind in DAILY for name in kind.model_fields if name != "date"]
COLUMNS = ["date", *AMOUNTS, *BODY_FAT]
# A break's last day, on the row for its first. It's only written if there are any
# breaks, as 0.6.0 and older refuse it.
BREAK_UNTIL = "break_until"

# This one has dozens of columns, so the ones not stored here are skipped.
MIXED_SHEET = "Micronutrients"
BODY_SHEET = "Body Metrics"
# The only sheets read from a spreadsheet. Others repeat these or are calculated.
SHEETS = ("Calories & Macros", MIXED_SHEET, "Scale Weight", "Measurements", BODY_SHEET)
# What the body sheet's headers mean here.
BODY_NAMES = {
    "Bust": "Chest",
    "Chest": "Underbust",
    "Hips": "Hip",
    "Bicep": "Upper Arm",
    "Visual Body Fat Assessment": "Body Fat",
}
ALIASES = {"calories_kcal": "kcal", "fiber_g": "fibre_g", "fat_percent": "body_fat"}
CALCULATED = {
    "waist_to_hip_ratio",
    "waist_to_height_ratio",
    "est_dress_size_uk",
    "est_bra_size_uk",
}
UNITS = {
    "lb": ("kg", KG_PER["lb"]),
    "lbs": ("kg", KG_PER["lb"]),
    "in": ("cm", CM_PER["in"]),
}


class FileProblem(Exception):
    pass


class Unsourced(NamedTuple):
    """A body fat reading whose file doesn't say where it came from."""

    date: dt.date
    low: float
    high: float


class Column(NamedTuple):
    name: str
    factor: float = 1


class Contents(NamedTuple):
    """What's in a file."""

    entries: list[Entry]
    unsourced: list[Unsourced]
    # The body sheet's.
    estimates: list[BodyFat]
    breaks: list[Break]


def read(path: Path) -> Contents:
    entries: dict[tuple, Entry] = {}
    unsourced: list[Unsourced] = []
    estimates: list[BodyFat] = []
    breaks: list[Break] = []
    for where, title, header, rows in _tables(path):
        try:
            columns = [
                _column(str(name or ""), title == MIXED_SHEET) for name in header
            ]
            names = [column.name for column in columns if column and column.name]
            if "date" not in names:
                raise ValueError("there's no date column")
            if len(set(names)) < len(names):
                raise ValueError("two columns are for the same thing")
        except ValueError as error:
            raise FileProblem(f"{where}: {error}") from None
        seen = set()
        for line, row in enumerate(rows, 2):
            try:
                for item in _items(columns, row):
                    if isinstance(item, Break):
                        if other := overlapping(item, breaks):
                            raise ValueError(
                                f"that break overlaps the file's one from {other.first} "
                                f"to {other.last}"
                            )
                        breaks.append(item)
                        continue
                    key = item.key if isinstance(item, Entry) else (item.date,)
                    if key in seen:
                        raise ValueError(f"{item.date} is already in this file")
                    seen.add(key)
                    if isinstance(item, Unsourced) and title == BODY_SHEET:
                        estimates.append(BodyFat(method="eye", **item._asdict()))
                    elif isinstance(item, Unsourced):
                        unsourced.append(item)
                    else:
                        other = entries.get(key, item)
                        if item.onto(other) != other.onto(item):
                            raise ValueError(f"another sheet differs for {item.date}")
                        entries[key] = item.onto(other)
            except ValueError as error:
                raise FileProblem(f"{where}, row {line}: {explain(error)}") from None
    return Contents(list(entries.values()), sorted(unsourced), estimates, breaks)


class Changes(NamedTuple):
    """What importing some entries would change. The saved ones are by their key."""

    added: list[Entry]
    # Saved entries with their blanks filled in.
    filled: dict[tuple, Entry]
    # Saved entries that differ, with the file's values in place of their own.
    replaced: dict[tuple, Entry]


def changes(entries: list[Entry], store: Store) -> Changes:
    if len({entry.key for entry in entries}) < len(entries):
        raise FileProblem(
            "Two body fat readings on one day would have the same source. "
            "Nothing was saved."
        )
    found = Changes([], {}, {})
    for entry in entries:
        old = store.find(entry)
        if old is None:
            found.added.append(entry)
            continue
        filled, replaced = old.onto(entry), entry.onto(old)
        if filled != old:
            found.filled[entry.key] = filled
        if replaced != filled:
            found.replaced[entry.key] = replaced
    return found


class BreakChanges(NamedTuple):
    """What importing some breaks would change. Saved ones always stay as they are."""

    added: list[Break]
    # Each one that's left out, and the saved one it overlaps.
    clashes: list[tuple[Break, Break]]
    # Ones that are saved already.
    known: list[Break]


def break_changes(breaks: list[Break], store: Store) -> BreakChanges:
    saved = store.breaks()
    found = BreakChanges([], [], [])
    for rest in breaks:
        if rest in saved:
            found.known.append(rest)
        elif other := overlapping(rest, saved):
            found.clashes.append((rest, other))
        else:
            found.added.append(rest)
    return found


def _tables(path: Path) -> Iterator[tuple[str, str, list, Iterable]]:
    """Each table: its name for errors, its sheet if it has one, header and rows."""
    if path.suffix.lower() == ".csv":
        try:
            with path.open(newline="", encoding="utf-8-sig") as file:
                rows = list(csv.reader(file))
        except UnicodeDecodeError, csv.Error:
            raise FileProblem(f"{path.name} isn't a CSV file in UTF-8") from None
        tables = {"": rows}
    elif path.suffix.lower() == ".xlsx":
        try:
            book = load_workbook(path, data_only=True)
        except BadZipFile, InvalidFileException, KeyError:
            raise FileProblem(f"{path.name} isn't a spreadsheet I can read") from None
        tables = {
            title: list(book[title].values)
            for title in SHEETS
            if title in book.sheetnames
        }
        if not tables:
            raise FileProblem(
                f"{path.name} has none of the sheets: {', '.join(SHEETS)}"
            )
    else:
        raise FileProblem(f"{path.name} isn't a .csv or .xlsx file")
    for title, rows in tables.items():
        where = f"{path.name}, {title}" if title else path.name
        if not rows:
            raise FileProblem(f"{where} is empty")
        header = list(rows[0])
        if title == BODY_SHEET:
            header = _body_header(header, rows[1:])
        yield where, title, header, rows[1:]


def _body_header(header: list, rows: list) -> list[str]:
    """The body sheet's header, with the names used here."""
    titles = [str(title or "") for title in header]
    names = BODY_NAMES
    busts = [n for n, title in enumerate(titles) if title.startswith("Bust")]
    if not any(_filled(row[n]) for row in rows for n in busts):
        names = names | {"Bust": "Underbust", "Chest": "Chest"}
    return [
        re.sub("|".join(names), lambda found: names[found[0]], title)
        for title in titles
    ]


def _column(title: str, skip_unknown: bool) -> Column | None:
    """What a header such as 'Left Calf (in)' or 'left_calf_cm' holds."""
    name = re.sub(r"[^a-z0-9]+", "_", title.lower()).strip("_")
    name = ALIASES.get(name, name)
    if not name or name in (*COLUMNS, BREAK_UNTIL):
        return Column(name)
    if name in CALCULATED:
        return None
    stem, _, unit = name.rpartition("_")
    if unit in UNITS:
        metric, factor = UNITS[unit]
        if f"{stem}_{metric}" in COLUMNS:
            return Column(f"{stem}_{metric}", factor)
    if skip_unknown:
        return None
    raise ValueError(f"I don't know the column {title!r}")


def _items(
    columns: list[Column | None], row: Iterable
) -> Iterator[Entry | Unsourced | Break]:
    cells = list(row)
    unnamed = [
        cell
        for index, cell in enumerate(cells)
        if index >= len(columns) or columns[index] == Column("")
    ]
    if any(_filled(cell) for cell in unnamed):
        raise ValueError("there's a value outside the named columns")
    values = {
        column.name: (cell, column.factor)
        for column, cell in zip(columns, cells, strict=False)
        if column and _filled(cell)
    }
    if not values:
        return
    if "date" not in values:
        raise ValueError("the date is missing")
    day = _day(values["date"][0])
    if BREAK_UNTIL in values:
        yield possible_break(day, _day(values[BREAK_UNTIL][0]))
        if values.keys() == {"date", BREAK_UNTIL}:
            return
    possible_date(day)
    amounts = {
        name: number(cell) * factor
        for name, (cell, factor) in values.items()
        if name in AMOUNTS
    }
    if "kcal" in amounts:
        not_over("Calories", amounts["kcal"], MAX_KCAL)
    for kind in DAILY:
        given = {name: amounts[name] for name in kind.model_fields if name in amounts}
        if given:
            yield kind.model_validate({"date": day, **given})

    fat, method, device = (str(values.get(name, ("",))[0]) for name in BODY_FAT)
    if not fat:
        if method or device:
            raise ValueError("there's a body fat source but no body fat")
        return
    reading = Unsourced(day, *percent_range(fat))
    source = {"method": method or "scale", "device": device}
    checked = BodyFat.model_validate(reading._asdict() | source)
    yield checked if method or device else reading


def _filled(cell: object) -> bool:
    return cell is not None and str(cell).strip() != ""


def _day(cell: object) -> dt.date:
    return cell.date() if isinstance(cell, dt.datetime) else read_date(str(cell))


def write(path: Path, entries: Iterable[Entry], breaks: list[Break]) -> None:
    """One row a day. A day's second body fat reading gets a row of its own."""
    rows: dict[tuple[dt.date, int], dict[str, object]] = {}
    readings: dict[dt.date, int] = {}
    for entry in entries:
        values = entry.model_dump(exclude_none=True)
        number = 0
        if isinstance(entry, BodyFat):
            number = readings.get(entry.date, 0)
            readings[entry.date] = number + 1
            span = str(entry.low)
            if entry.high != entry.low:
                span += f"-{entry.high}"
            fat = (span, entry.method, entry.device)
            values = {"date": entry.date, **dict(zip(BODY_FAT, fat, strict=True))}
        rows.setdefault((entry.date, number), {}).update(values)
    for first, last in breaks:
        rows.setdefault((first, 0), {"date": first})[BREAK_UNTIL] = last
    if path.suffix.lower() != ".csv":
        raise FileProblem(f"{path.name} needs to end in .csv")
    try:
        file = path.open("w", newline="", encoding="utf-8")
    except OSError as error:
        raise FileProblem(f"can't write {path}: {error.strerror}") from None
    with file:
        columns = [*COLUMNS, BREAK_UNTIL] if breaks else COLUMNS
        writer = csv.DictWriter(file, columns)
        writer.writeheader()
        writer.writerows(rows[key] for key in sorted(rows))
