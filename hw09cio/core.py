from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from typing import Any, Sequence

AUTUMN_MONTHS = {9, 10, 11}
PIE_WINDS = ("В", "СВ", "ЮВ")
NORTH_WIND = "С"

# Russian and English autumn month stems with left word-boundary check
_AUTUMN_TEXT_RE = re.compile(
    r"(?<![а-яёa-z])(сен|окт|ноя|sep|oct|nov)",
    re.IGNORECASE,
)
_ISO_DATE_RE = re.compile(r"^\s*(\d{4})-(\d{1,2})-(\d{1,2})")
_DMY_DATE_RE = re.compile(r"^\s*(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?\s*$")

# Accidental Latin homoglyphs -> Cyrillic
_LATIN_TO_CYRILLIC = str.maketrans({
    "C": "С",
    "B": "В",
    "c": "С",
    "b": "В",
})


@dataclass
class Task14Result:
    """Computed results and metadata for Task 14 (Вариант ИН2290203)."""

    last_data_row: int
    autumn_rows: list[int]
    autumn_is_contiguous: bool
    avg_autumn_precip: float
    north_count: int
    avg_north_temp: float
    wind_counts: dict[str, int]
    wind_values_clean: bool


def parse_float(value: Any) -> float | None:
    """Parse float from numeric or Russian-formatted string cell value."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    text = (
        text.replace("\xa0", "")
        .replace(" ", "")
        .replace("\u2212", "-")
        .replace("\u2013", "-")
        .replace(",", ".")
    )
    try:
        return float(text)
    except ValueError:
        return None


def is_autumn_date(value: Any) -> bool:
    """Return True if cell value represents a date in September, October, or November."""
    if value is None:
        return False

    if isinstance(value, (dt.datetime, dt.date)):
        return value.month in AUTUMN_MONTHS

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel / Calc serial date (days since 1899-12-30)
        if 1 <= value <= 100000:
            try:
                parsed = dt.date(1899, 12, 30) + dt.timedelta(days=int(value))
                return parsed.month in AUTUMN_MONTHS
            except OverflowError:
                return False
        return False

    text = str(value).strip()
    if not text:
        return False

    if _AUTUMN_TEXT_RE.search(text):
        return True

    m_iso = _ISO_DATE_RE.match(text)
    if m_iso:
        month = int(m_iso.group(2))
        return month in AUTUMN_MONTHS

    m_dmy = _DMY_DATE_RE.match(text)
    if m_dmy:
        month = int(m_dmy.group(2))
        return month in AUTUMN_MONTHS

    return False


def normalize_wind(value: Any) -> str:
    """Normalize wind direction string (strip, uppercase, fix accidental Latin C/B)."""
    if value is None:
        return ""
    return str(value).strip().upper().translate(_LATIN_TO_CYRILLIC)


def compute_task14(rows: Sequence[Sequence[Any]]) -> Task14Result:
    """Compute Task 14 answers from worksheet rows (0-indexed; row 0 is header)."""
    if len(rows) < 2:
        raise ValueError("Таблица пуста или содержит только заголовок.")

    last_data_row = 1
    autumn_rows: list[int] = []
    autumn_precips: list[float] = []
    north_temps: list[float] = []
    wind_counts: dict[str, int] = {w: 0 for w in PIE_WINDS}
    wind_values_clean = True

    for idx, row in enumerate(rows[1:], start=2):
        date_val = row[0] if len(row) > 0 else None
        temp_val = row[1] if len(row) > 1 else None
        precip_val = row[2] if len(row) > 2 else None
        wind_val = row[4] if len(row) > 4 else None

        # Skip completely empty rows
        if all(v is None or str(v).strip() == "" for v in (date_val, temp_val, precip_val, wind_val)):
            continue

        last_data_row = idx

        temp = parse_float(temp_val)
        precip = parse_float(precip_val)
        raw_wind = "" if wind_val is None else str(wind_val)
        norm_wind = normalize_wind(wind_val)

        if raw_wind != norm_wind and norm_wind in (*PIE_WINDS, NORTH_WIND):
            wind_values_clean = False

        if is_autumn_date(date_val) and precip is not None:
            autumn_rows.append(idx)
            autumn_precips.append(precip)

        if norm_wind == NORTH_WIND and temp is not None:
            north_temps.append(temp)

        if norm_wind in wind_counts:
            wind_counts[norm_wind] += 1

    if not autumn_precips:
        raise ValueError(
            "Не найдены осенние месяцы (сентябрь, октябрь, ноябрь) в столбце A "
            "или числовые осадки в столбце C."
        )
    if not north_temps:
        raise ValueError(
            "Не найдены дни с северным ветром ('С') в столбце E "
            "или числовые температуры в столбце B."
        )

    autumn_is_contiguous = (
        len(autumn_rows) == (autumn_rows[-1] - autumn_rows[0] + 1)
    )

    return Task14Result(
        last_data_row=last_data_row,
        autumn_rows=autumn_rows,
        autumn_is_contiguous=autumn_is_contiguous,
        avg_autumn_precip=sum(autumn_precips) / len(autumn_precips),
        north_count=len(north_temps),
        avg_north_temp=sum(north_temps) / len(north_temps),
        wind_counts=wind_counts,
        wind_values_clean=wind_values_clean,
    )


def format_ru_number(value: float, decimals: int = 2) -> str:
    """Format number with Russian decimal comma for display text."""
    return f"{value:.{decimals}f}".replace(".", ",")
