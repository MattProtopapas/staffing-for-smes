"""Generate six months of fake POS / ticket timestamps with Faker.

Simulates a small counter-service business (cafe, shop, front desk) whose
customers arrive at a rate that depends on the weekday and hour of day. Every
arrival becomes one ticket row: when the customer arrived, what kind of
transaction it was, how long serving them took, and how much they spent.
The hidden true arrival rate per weekday x hour is written to a separate
truth file so the analysis can be checked against it.

A small percentage of rows are deliberately corrupted (blank or unparseable
timestamps, negative durations, tickets stamped at 3 a.m., unknown service
types, a duplicate ticket id) so validate_data.py has real work to do -
pass --error-rate 0 for a perfectly clean dataset.

Also writes the business's *current* roster - a fixed, habit-based shift
pattern - so analyze_staffing.py can compare it with what the data says
is actually needed.
"""

import argparse
import csv
import math
import os
import random
from datetime import date, datetime, timedelta

from faker import Faker

from staffing_common import (
    CSV_FIELDS,
    DAY_NAMES,
    OPENING_HOURS,
    PAYMENT_METHODS,
    RAW_DATA_PATH,
    ROSTER_FIELDS,
    ROSTER_PATH,
    SERVICE_TYPES,
    TRUTH_DATA_PATH,
)

# Hidden truth: shape of demand through the day, as a multiplier on the base
# arrival rate. Weekdays have a lunch peak and an after-work peak; Saturday is
# busy all afternoon; Sunday opens late and is gentler.
WEEKDAY_PROFILE = {8: 0.55, 9: 0.70, 10: 0.75, 11: 0.85, 12: 1.30, 13: 1.40, 14: 0.90, 15: 0.70, 16: 0.75, 17: 1.10, 18: 1.05, 19: 0.60}
SATURDAY_PROFILE = {8: 0.40, 9: 0.70, 10: 1.10, 11: 1.40, 12: 1.60, 13: 1.60, 14: 1.45, 15: 1.30, 16: 1.20, 17: 1.00, 18: 0.80, 19: 0.50}
SUNDAY_PROFILE = {10: 0.80, 11: 1.10, 12: 1.30, 13: 1.30, 14: 1.10, 15: 0.90, 16: 0.80, 17: 0.60}
HOUR_PROFILES = {0: WEEKDAY_PROFILE, 1: WEEKDAY_PROFILE, 2: WEEKDAY_PROFILE, 3: WEEKDAY_PROFILE, 4: WEEKDAY_PROFILE, 5: SATURDAY_PROFILE, 6: SUNDAY_PROFILE}
# Overall busyness of each weekday relative to a "typical" day.
DAY_FACTORS = {0: 0.85, 1: 0.90, 2: 0.95, 3: 1.00, 4: 1.15, 5: 1.00, 6: 0.80}

# Mix of transaction types and the typical spend for each.
SERVICE_TYPE_WEIGHTS = {"Takeaway": 0.50, "Dine-in order": 0.25, "Order pickup": 0.15, "Return / enquiry": 0.10}
TICKET_VALUE_PARAMS = {"Takeaway": (6.5, 2.0), "Dine-in order": (14.0, 5.0), "Order pickup": (22.0, 8.0), "Return / enquiry": (3.0, 4.0)}
PAYMENT_WEIGHTS = [0.60, 0.20, 0.20]

# The habit-based roster the business runs today: (first hour, last hour + 1, staff).
CURRENT_ROSTER_PATTERN: dict[int, list[tuple[int, int, int]]] = {
    **{d: [(8, 12, 2), (12, 15, 3), (15, 20, 2)] for d in range(5)},
    5: [(8, 20, 3)],
    6: [(10, 18, 2)],
}


def true_arrival_rate(base_rate: float, dow: int, hour: int) -> float:
    """Expected arrivals per hour in a given weekday x hour slot (the hidden truth)."""
    profile = HOUR_PROFILES[dow]
    if hour not in profile:
        return 0.0
    return base_rate * DAY_FACTORS[dow] * profile[hour]


def poisson(lam: float) -> int:
    """Draw a Poisson-distributed count using Knuth's algorithm (fine for lam < ~500)."""
    if lam <= 0:
        return 0
    threshold = math.exp(-lam)
    k, p = 0, 1.0
    while True:
        p *= random.random()
        if p <= threshold:
            return k
        k += 1


def lognormal_seconds(mean: float, sd: float) -> int:
    """Service time in whole seconds from a log-normal with the given mean / sd."""
    sigma2 = math.log(1 + (sd / mean) ** 2)
    mu = math.log(mean) - sigma2 / 2
    return max(15, round(random.lognormvariate(mu, math.sqrt(sigma2))))


def ticket_value(service_type: str) -> float:
    mean, sd = TICKET_VALUE_PARAMS[service_type]
    if service_type == "Return / enquiry" and random.random() < 0.6:
        return 0.0  # most enquiries do not buy anything
    return round(max(0.0, random.gauss(mean, sd)), 2)


def generate_tickets(base_rate: float, start: date, weeks: int) -> list[dict]:
    """Simulate every arrival between start and start + weeks."""
    rows: list[dict] = []
    ticket_no = 0
    types = list(SERVICE_TYPE_WEIGHTS)
    type_weights = list(SERVICE_TYPE_WEIGHTS.values())

    for week in range(weeks):
        # Week-to-week variation (weather, local events) plus a gentle seasonal swing.
        week_factor = max(0.6, random.gauss(1.0, 0.10)) * (1 + 0.10 * math.sin(2 * math.pi * week / 52))
        for day_offset in range(7):
            day = start + timedelta(weeks=week, days=day_offset)
            dow = day.weekday()
            open_h, close_h = OPENING_HOURS[dow]
            day_factor = max(0.5, random.gauss(1.0, 0.12))
            for hour in range(open_h, close_h):
                lam = true_arrival_rate(base_rate, dow, hour) * week_factor * day_factor
                arrivals = sorted(random.randint(0, 3599) for _ in range(poisson(lam)))
                for offset_sec in arrivals:
                    ticket_no += 1
                    service_type = random.choices(types, weights=type_weights, k=1)[0]
                    mean_sec, sd_sec = SERVICE_TYPES[service_type]
                    ts = datetime(day.year, day.month, day.day, hour) + timedelta(seconds=offset_sec)
                    rows.append(
                        {
                            "ticket_id": f"T-{ticket_no:06d}",
                            "timestamp": ts.isoformat(sep=" "),
                            "service_type": service_type,
                            "service_duration_sec": lognormal_seconds(mean_sec, sd_sec),
                            "ticket_value": ticket_value(service_type),
                            "payment_method": random.choices(PAYMENT_METHODS, weights=PAYMENT_WEIGHTS, k=1)[0],
                        }
                    )
    return rows


def corrupt_row(row: dict, fake: Faker) -> dict:
    """Introduce one realistic data-quality issue into a row, in place."""
    issue = random.choice(
        [
            "blank_timestamp",
            "bad_timestamp",
            "out_of_hours",
            "negative_duration",
            "absurd_duration",
            "negative_value",
            "unknown_service_type",
            "blank_service_type",
        ]
    )
    if issue == "blank_timestamp":
        row["timestamp"] = ""
    elif issue == "bad_timestamp":
        row["timestamp"] = fake.date(pattern="%d/%m/%Y") + " 25:61"
    elif issue == "out_of_hours":
        # POS clock error: the ticket lands at 3 a.m.
        ts = datetime.fromisoformat(row["timestamp"])
        row["timestamp"] = ts.replace(hour=3).isoformat(sep=" ")
    elif issue == "negative_duration":
        row["service_duration_sec"] = -abs(int(row["service_duration_sec"]))
    elif issue == "absurd_duration":
        # ticket left open overnight
        row["service_duration_sec"] = random.randint(30_000, 90_000)
    elif issue == "negative_value":
        row["ticket_value"] = -abs(float(row["ticket_value"])) - 1
    elif issue == "unknown_service_type":
        row["service_type"] = "Delivery"
    elif issue == "blank_service_type":
        row["service_type"] = ""
    return row


def generate_dataset(base_rate: float, start: date, weeks: int, error_rate: float, seed: int | None) -> list[dict]:
    if seed is not None:
        random.seed(seed)
        Faker.seed(seed)
    fake = Faker()

    rows = generate_tickets(base_rate, start, weeks)

    n_errors = round(len(rows) * error_rate)
    for row in random.sample(rows, k=min(n_errors, len(rows))):
        corrupt_row(row, fake)

    # Inject a duplicate ticket id to exercise the validator's duplicate check.
    if error_rate > 0 and len(rows) > 1:
        dup = dict(rows[0])
        dup["ticket_id"] = rows[-1]["ticket_id"]
        rows.insert(len(rows) // 2, dup)

    return rows


def build_truth(base_rate: float) -> list[dict]:
    rows = []
    for dow in range(7):
        open_h, close_h = OPENING_HOURS[dow]
        for hour in range(open_h, close_h):
            rows.append(
                {
                    "day_of_week": dow,
                    "day_name": DAY_NAMES[dow],
                    "hour": hour,
                    "true_arrivals_per_hour": round(true_arrival_rate(base_rate, dow, hour), 2),
                }
            )
    return rows


def build_roster() -> list[dict]:
    rows = []
    for dow in range(7):
        open_h, close_h = OPENING_HOURS[dow]
        for hour in range(open_h, close_h):
            staff = next((n for lo, hi, n in CURRENT_ROSTER_PATTERN[dow] if lo <= hour < hi), 0)
            rows.append({"day_of_week": dow, "hour": hour, "staff_on_shift": staff})
    return rows


def write_csv(rows: list[dict], path: str, fieldnames: list[str]) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate fake POS ticket timestamps for the staffing pipeline.")
    parser.add_argument("--weeks", type=int, default=26, help="Weeks of history to simulate (default: 26, about six months)")
    parser.add_argument(
        "--start",
        type=date.fromisoformat,
        default=date(2026, 3, 2),
        help="First day of the history, ISO format (default: 2026-03-02, a Monday)",
    )
    parser.add_argument(
        "--base-rate",
        type=float,
        default=40.0,
        help="Arrivals per hour on a typical day at a normal hour; peaks run about 1.6x this (default: 40)",
    )
    parser.add_argument(
        "--error-rate",
        type=float,
        default=0.02,
        help="Fraction of rows (0-1) to deliberately corrupt, to exercise validate_data.py (default: 0.02)",
    )
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducible output")
    parser.add_argument("--output", type=str, default=RAW_DATA_PATH, help="Path to write the raw ticket CSV to")
    parser.add_argument("--roster-output", type=str, default=ROSTER_PATH, help="Path to write the current roster CSV to")
    parser.add_argument("--truth-output", type=str, default=TRUTH_DATA_PATH, help="Path to write the hidden true arrival rates to")
    args = parser.parse_args()

    rows = generate_dataset(args.base_rate, args.start, args.weeks, args.error_rate, args.seed)
    write_csv(rows, args.output, CSV_FIELDS)
    write_csv(build_roster(), args.roster_output, ROSTER_FIELDS)
    write_csv(build_truth(args.base_rate), args.truth_output, ["day_of_week", "day_name", "hour", "true_arrivals_per_hour"])

    end = args.start + timedelta(weeks=args.weeks) - timedelta(days=1)
    print(f"Generated {len(rows)} tickets from {args.start} to {end} ({round(args.error_rate * 100)}% target error rate) -> {args.output}")
    print(f"Current roster       -> {args.roster_output}")
    print(f"True arrival rates   -> {args.truth_output}")


if __name__ == "__main__":
    main()
