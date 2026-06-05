"""Configuration module for the Excel Test Automation framework."""

from dataclasses import dataclass
from typing import Optional


@dataclass
class FrameworkConfig:
    """Holds all configurable values for the framework."""

    workbook_path: str
    sheet_name: str
    start_row: int
    api_url: str
    global_preference_id: str
    timeout_seconds: int = 30
    hibiki_base_url: Optional[str] = None
    compute_engine_pref_id: Optional[str] = None
    cloud_sql_pref_id: Optional[str] = None
    currency_code: str = "USD"
    locale: str = "en-US"

    def validate(self) -> None:
        """Validate that all required fields are present and non-empty."""
        required_fields = {
            "workbook_path": self.workbook_path,
            "sheet_name": self.sheet_name,
            "start_row": self.start_row,
            "api_url": self.api_url,
            "global_preference_id": self.global_preference_id,
        }

        missing = []
        for field_name, value in required_fields.items():
            if value is None:
                missing.append(field_name)
            elif isinstance(value, str) and not value.strip():
                missing.append(field_name)

        if self.start_row is not None and isinstance(self.start_row, int) and self.start_row < 1:
            raise ValueError(f"start_row must be at least 1, got {self.start_row}")

        if missing:
            raise ValueError(
                f"Missing required configuration values: {', '.join(missing)}"
            )
