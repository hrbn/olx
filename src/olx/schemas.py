"""Shared Pydantic models and enums for tool parameters."""

from __future__ import annotations

from enum import Enum
from typing import Optional

from pydantic import BaseModel, ConfigDict, Field


class ResponseFormat(str, Enum):
    JSON = "json"
    MARKDOWN = "markdown"


class Importance(str, Enum):
    LOW = "low"
    NORMAL = "normal"
    HIGH = "high"


class SearchScope(str, Enum):
    SUBJECT_BODY = "subject_body"
    SUBJECT = "subject"
    SENDER = "from"
    DASL = "dasl"


class RecurrenceType(str, Enum):
    DAILY = "daily"
    WEEKLY = "weekly"
    MONTHLY = "monthly"
    YEARLY = "yearly"


class MeetingResponse(str, Enum):
    ACCEPT = "accept"
    TENTATIVE = "tentative"
    DECLINE = "decline"


class Recurrence(BaseModel):
    """Recurrence pattern for calendar events.

    ``type`` is the cadence; ``interval`` is the spacing (every N days /
    weeks / months / years). Provide either ``occurrences`` or
    ``end_date`` to bound the series — if both are omitted the pattern
    runs indefinitely.

    ``use_enum_values`` keeps ``type`` a plain ``str`` once validated, so
    the field's public contract is unchanged from the ``Literal`` it
    replaced.
    """

    model_config = ConfigDict(use_enum_values=True)

    type: RecurrenceType = Field(description="Cadence: daily, weekly, monthly, or yearly.")
    interval: int = Field(
        default=1, ge=1, description="Every N units (days/weeks/months/years)."
    )
    occurrences: Optional[int] = Field(
        default=None, ge=1, description="End after N occurrences."
    )
    end_date: Optional[str] = Field(
        default=None,
        description="ISO-8601 date for series end (alternative to occurrences).",
    )
