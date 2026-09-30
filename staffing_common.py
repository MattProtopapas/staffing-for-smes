"""Shared constants and data model for the SME staffing tool.

Used by generate_data.py, validate_data.py, and analyze_staffing.py so all
three scripts agree on what a valid POS / ticket record looks like, where the
files live, and which staffing targets and cost assumptions the analysis uses.
"""

from datetime import datetime, time

from pydantic import BaseModel, Field, model_validator

# Day-of-week labels, Monday = 0 ... Sunday = 6 (matches datetime.weekday()).
DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# Opening hours per weekday as (first open hour, first closed hour).
# Mon-Sat 08:00-20:00, Sun 10:00-18:00. Tickets outside these hours are
# treated as clock / data errors by validate_data.py.
OPENING_HOURS: dict[int, tuple[int, int]] = {
    0: (8, 20),
    1: (8, 20),
    2: (8, 20),
    3: (8, 20),
    4: (8, 20),
    5: (8, 20),
    6: (10, 18),
}

# Kinds of transaction at the counter, with their typical service time in
# seconds (mean, std dev). Used by generate_data.py; the analysis measures
# service time from the data rather than assuming it.
SERVICE_TYPES: dict[str, tuple[float, float]] = {
    "Takeaway": (120, 40),
    "Dine-in order": (210, 70),
    "Order pickup": (75, 25),
    "Return / enquiry": (300, 120),
}

PAYMENT_METHODS = ["Card", "Cash", "Mobile"]

RAW_DATA_PATH = "data/tickets_raw.csv"
VALIDATED_DATA_PATH = "data/tickets_validated.csv"
VALIDATION_REPORT_PATH = "data/validation_report.txt"
ROSTER_PATH = "data/current_roster.csv"
OUTPUT_WORKBOOK_PATH = "output/staffing_analysis.xlsx"
# Hidden true arrival rate per weekday x hour written by generate_data.py
# (optional input to analyze_staffing.py for a truth-vs-estimate comparison).
TRUTH_DATA_PATH = "data/arrival_rates_truth.csv"

CSV_FIELDS = [
    "ticket_id",
    "timestamp",
    "service_type",
    "service_duration_sec",
    "ticket_value",
    "payment_method",
]

ROSTER_FIELDS = ["day_of_week", "hour", "staff_on_shift"]

# Staffing targets and cost assumptions ------------------------------------

# Service-level target: this fraction of customers should start being served
# within TARGET_WAIT_SECONDS of arriving ("80% within 5 minutes").
SERVICE_LEVEL_TARGET = 0.80
TARGET_WAIT_SECONDS = 300
# Alternative targets tabulated on the Cost Comparison sheet so the owner can
# see what tightening or loosening the target costs.
SERVICE_LEVEL_SWEEP = [0.70, 0.80, 0.90, 0.95]
# Customers are assumed to give up and leave if they would have to wait longer
# than this before being served. Drives the "lost customers" estimate.
PATIENCE_SECONDS = 600
# Fully loaded cost of one staff member for one hour (wage + on-costs).
HOURLY_WAGE = 14.0
# Contribution margin on a ticket: what the business actually loses when a
# customer walks out, as a fraction of the average ticket value.
CONTRIBUTION_MARGIN_PCT = 0.65
# Never roster fewer than this many people while open, regardless of demand.
MIN_STAFF_WHEN_OPEN = 1
# Upper bound for the Erlang C search, to guarantee it terminates.
MAX_STAFF = 20
# A service time longer than this is treated as a data error (e.g. a ticket
# left open overnight) rather than a genuinely slow customer.
MAX_SERVICE_DURATION_SEC = 3600


class Ticket(BaseModel):
    """One POS ticket / service event: when the customer arrived and how long they took."""

    ticket_id: str = Field(min_length=1)
    timestamp: datetime
    service_type: str = Field(min_length=1)
    service_duration_sec: int = Field(gt=0, le=MAX_SERVICE_DURATION_SEC)
    ticket_value: float = Field(ge=0)
    payment_method: str = Field(min_length=1)

    class Config:
        extra = "ignore"

    @model_validator(mode="after")
    def known_service_type(self) -> "Ticket":
        if self.service_type not in SERVICE_TYPES:
            raise ValueError(f"unknown service_type '{self.service_type}'")
        return self

    @model_validator(mode="after")
    def within_opening_hours(self) -> "Ticket":
        open_h, close_h = OPENING_HOURS[self.timestamp.weekday()]
        if not (time(open_h) <= self.timestamp.time() < time(close_h)):
            raise ValueError(
                f"timestamp {self.timestamp.isoformat()} is outside opening hours "
                f"({open_h:02d}:00-{close_h:02d}:00 on {DAY_NAMES[self.timestamp.weekday()]})"
            )
        return self


class RosterSlot(BaseModel):
    """How many people the business currently has on shift in one weekday x hour slot."""

    day_of_week: int = Field(ge=0, le=6)
    hour: int = Field(ge=0, le=23)
    staff_on_shift: int = Field(ge=0)

    class Config:
        extra = "ignore"
