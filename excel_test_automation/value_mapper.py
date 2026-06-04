"""Value mapper module for converting cell values to API payloads."""

import re
import logging
from dataclasses import dataclass
from typing import Any, Optional, Protocol

logger = logging.getLogger(__name__)


@dataclass
class PreferencePayload:
    payload: dict[str, Any]
    preference_type: str


class PreferenceMapper(Protocol):
    def map(self, cell_value: Any, preference_id: str) -> Optional[PreferencePayload]: ...


class TargetCoverageMapper:
    def map(self, cell_value: Any, preference_id: str) -> Optional[PreferencePayload]:
        if cell_value is None:
            return None
        try:
            numeric_value = float(cell_value)
        except (TypeError, ValueError):
            return None
        if numeric_value < 0 or numeric_value > 100:
            return None
        decimal_value = numeric_value if numeric_value <= 1 else numeric_value / 100
        return PreferencePayload(
            payload={"id": preference_id, "type": "target-strategy", "isDefault": False,
                     "strategyType": "coverage", "value": decimal_value},
            preference_type="target-strategy",
        )


class TermPreferenceMapper:
    def map(self, cell_value: Any, preference_id: str) -> Optional[PreferencePayload]:
        if cell_value is None:
            return None
        value_str = str(cell_value).strip()
        if not value_str:
            return None
        if value_str == "1 year":
            return self._build(preference_id, "one-year", None)
        elif value_str == "3 year":
            return self._build(preference_id, "three-year", None)
        mix_match = re.match(r'(?i)mix\s+(\d+)%?', value_str)
        if mix_match:
            pct = int(mix_match.group(1))
            if 1 <= pct <= 100:
                return self._build(preference_id, "mixed", round(pct / 100, 2))
        return None

    def _build(self, pref_id: str, term: str, flex: Optional[float]) -> PreferencePayload:
        return PreferencePayload(
            payload={"id": pref_id, "type": "term", "isDefault": False, "term": term, "termFlexibility": flex},
            preference_type="term",
        )


class CommitmentCategoryMapper:
    def map(self, cell_value: Any, preference_id: str) -> Optional[PreferencePayload]:
        if cell_value is None:
            return None
        value_str = str(cell_value).strip()
        if not value_str:
            return None
        if value_str.upper() == "RCUDS":
            return self._build(preference_id, "resource", None)
        if value_str.upper() == "SCUDS":
            return self._build(preference_id, "spend", None)
        if value_str.upper() == "FCUDS":
            return self._build(preference_id, "spend", None)
        if "Mix" in value_str:
            after_mix = value_str[value_str.index("Mix") + 3:]
            m = re.search(r'(\d+)', after_mix)
            if m:
                pct = int(m.group(1))
                if 1 <= pct <= 100:
                    return self._build(preference_id, "mixed", round(pct / 100, 2))
            return None
        return None

    def _build(self, pref_id: str, cat: str, flex: Optional[float]) -> PreferencePayload:
        return PreferencePayload(
            payload={"id": pref_id, "type": "commitment-category", "isDefault": False,
                     "commitmentCategory": cat, "commitmentFlexibility": flex},
            preference_type="commitment-category",
        )


class MapperRegistry:
    def __init__(self) -> None:
        self._mappers: list[tuple[str, PreferenceMapper]] = []

    def register(self, preference_type: str, mapper: PreferenceMapper) -> None:
        self._mappers.append((preference_type, mapper))

    def get_mappers(self) -> list[tuple[str, PreferenceMapper]]:
        return list(self._mappers)


class UsageProfileMapper:
    MONTH_MAP = {
        "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
        "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
        "aug": 8, "august": 8, "sep": 9, "september": 9, "oct": 10, "october": 10,
        "nov": 11, "november": 11, "dec": 12, "december": 12,
    }

    def map(self, cell_value: Any, preference_id: str) -> Optional[PreferencePayload]:
        if cell_value is None:
            return None
        value_str = str(cell_value).strip()
        if not value_str:
            return None
        try:
            start_date, end_date = self._parse_date_range(value_str)
        except (ValueError, IndexError):
            logger.warning(f"Cannot parse date range: {value_str!r}")
            return None
        return PreferencePayload(
            payload={"id": preference_id, "type": "usage-profile", "isDefault": False,
                     "startDate": start_date, "endDate": end_date, "profileType": "pinned-lookback"},
            preference_type="usage-profile",
        )

    def _parse_date_range(self, value: str) -> tuple[str, str]:
        import datetime
        parts = value.split(" - ")
        if len(parts) != 2:
            raise ValueError(f"Expected 'date - date' format, got: {value}")
        start_date = self._parse_single_date(parts[0].strip(), parts[1].strip())
        end_date = self._parse_single_date(parts[1].strip(), parts[1].strip())
        return start_date, end_date

    def _parse_single_date(self, date_str: str, reference_str: str) -> str:
        import datetime
        day_match = re.match(r'(\d+)(?:st|nd|rd|th)?', date_str)
        if not day_match:
            raise ValueError(f"Cannot extract day from: {date_str}")
        day = int(day_match.group(1))
        month = self._extract_month(date_str) or self._extract_month(reference_str)
        if month is None:
            raise ValueError(f"Cannot extract month from: {date_str}")
        year = datetime.date.today().year
        return f"{year}-{month:02d}-{day:02d}"

    def _extract_month(self, text: str) -> Optional[int]:
        text_lower = text.lower()
        for name, num in self.MONTH_MAP.items():
            if name in text_lower:
                return num
        return None
