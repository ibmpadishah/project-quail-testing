"""HTTP executor module for sending PUT requests to the Preferences API."""

import logging
from dataclasses import dataclass
from typing import Any, Optional

import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger(__name__)


@dataclass
class RequestResult:
    """Result of a single PUT request."""

    preference_type: str
    success: bool
    status_code: Optional[int]
    error_message: Optional[str]


def execute_put(
    api_url: str,
    payload: dict[str, Any],
    timeout_seconds: int,
    preference_type: str = "",
) -> RequestResult:
    """Send an HTTP PUT request with JSON payload."""
    headers = {"Content-Type": "application/json"}

    try:
        response = requests.put(api_url, json=payload, headers=headers, timeout=timeout_seconds, verify=False)
        success = 200 <= response.status_code < 300

        if not success:
            return RequestResult(preference_type=preference_type, success=False,
                                 status_code=response.status_code,
                                 error_message=f"HTTP {response.status_code}: {response.text[:200]}")

        return RequestResult(preference_type=preference_type, success=True,
                             status_code=response.status_code, error_message=None)

    except requests.Timeout:
        return RequestResult(preference_type=preference_type, success=False,
                             status_code=None, error_message=f"Timed out after {timeout_seconds}s")
    except requests.ConnectionError as e:
        return RequestResult(preference_type=preference_type, success=False,
                             status_code=None, error_message=f"Connection error: {e}")
    except requests.RequestException as e:
        return RequestResult(preference_type=preference_type, success=False,
                             status_code=None, error_message=f"Request error: {e}")
