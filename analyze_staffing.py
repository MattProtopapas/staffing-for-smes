"""Turn six months of ticket timestamps into a staffing requirement and a cost comparison.

Reads the validated CSV produced by validate_data.py plus the business's
current roster, works out how busy each weekday x hour slot really is, applies
the Erlang C queueing formula to find the minimum staff that meets the
service-level target in each slot, compares that with the roster, and writes
a brand-new workbook (no template) with these sheets:
  - Input Data        the validated tickets the analysis was run on
  - Arrivals Heatmap  mean customer arrivals per hour, weekday x hour, colour-scaled
  - Required Staff    minimum staff per slot to hit the service-level target
  - Current Roster    what the business rosters today, same grid
  - Staffing Gap      current minus required: red = short-staffed, amber = idle
  - Hourly Detail     every slot as one row with load, wait, service level, lost customers, costs
  - Daily Summary     staff-hours, wage cost, idle cost and lost-customer cost per weekday
  - Cost Comparison   current roster vs. required roster at several service-level targets
  - Service Times     how long each kind of transaction actually takes
  - Method Notes      plain-language explanation of every column

Queueing model (M/M/c, "Erlang C"), per weekday x hour slot:
  - arrival rate     lambda = mean tickets per hour in that slot
  - service rate     mu = 3600 / mean service_duration_sec in that slot
  - offered load     a = lambda / mu  (Erlangs; the average number of busy staff)
  - P(wait > 0)      Erlang C = [a^c/c! * c/(c-a)] / [sum_{k<c} a^k/k! + a^c/c! * c/(c-a)]
  - service level    P(wait <= T) = 1 - ErlangC * exp(-(c*mu - lambda) * T)
  - avg wait (ASA)   ErlangC / (c*mu - lambda)
  - required staff   smallest c with P(wait <= T) >= target
  - lost customers   lambda * P(wait offered > patience) in an M/M/c queue whose customers leave after
                     `patience` (M/M/c+D). Leavers shorten the queue for everyone behind them, so
                     this is far below the Erlang C tail when a slot is close to full
"""

import argparse
import csv
import math
import os
from collections import defaultdict
from datetime import date
from statistics import mean, median, pstdev

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from staffing_common import (
    CONTRIBUTION_MARGIN_PCT,
    CSV_FIELDS,
    DAY_NAMES,
    HOURLY_WAGE,
    MAX_STAFF,
    MIN_STAFF_WHEN_OPEN,
    OPENING_HOURS,
    OUTPUT_WORKBOOK_PATH,
    PATIENCE_SECONDS,
    ROSTER_PATH,
    SERVICE_LEVEL_SWEEP,
    SERVICE_LEVEL_TARGET,
    TARGET_WAIT_SECONDS,
    TRUTH_DATA_PATH,
    VALIDATED_DATA_PATH,
    RosterSlot,
    Ticket,
)

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
CLOSED_FILL = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
SHORT_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
IDLE_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
OK_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
TOTAL_FONT = Font(bold=True)

# Use a cell's own mean service time only when it has at least this many
# tickets; otherwise fall back to the overall mean, which is far less noisy.
MIN_TICKETS_FOR_CELL_SERVICE_TIME = 20

HOURLY_FIELDS = [
    "day_of_week",
    "day",
    "hour",
    "slot",
    "days_observed",
    "mean_arrivals_per_hour",
    "sd_arrivals_per_hour",
    "avg_service_sec",
    "offered_load_erlangs",
    "required_staff",
    "required_staff_busy_day",
    "current_staff",
    "gap",
    "status",
    "utilisation_current_pct",
    "p_wait_current_pct",
    "service_level_current_pct",
    "avg_wait_current_sec",
    "service_level_required_pct",
    "lost_customers_per_week_current",
    "lost_contribution_per_week_current",
    "idle_staff_hours_per_week",
    "idle_cost_per_week",
    "wage_cost_per_week_current",
    "wage_cost_per_week_required",
]

DAILY_FIELDS = [
    "day",
    "open_hours",
    "mean_customers_per_day",
    "peak_hour",
    "peak_arrivals_per_hour",
    "peak_required_staff",
    "current_staff_hours",
    "required_staff_hours",
    "hours_short_staffed",
    "hours_over_staffed",
    "wage_cost_current",
    "wage_cost_required",
    "idle_cost",
    "lost_customers_current",
    "lost_contribution_current",
    "lost_customers_required",
    "lost_contribution_required",
    "service_level_current_pct",
    "service_level_required_pct",
    "total_cost_current",
    "total_cost_required",
]

COST_FIELDS = [
    "scenario",
    "service_level_target_pct",
    "staff_hours_per_week",
    "wage_cost_per_week",
    "hours_over_vs_target_roster",
    "hours_short_vs_target_roster",
    "service_level_achieved_pct",
    "lost_customers_per_week",
    "lost_contribution_per_week",
    "total_cost_per_week",
    "total_cost_per_year",
    "saving_vs_current_per_year",
]

SERVICE_FIELDS = [
    "service_type",
    "tickets",
    "share_pct",
    "mean_service_sec",
    "median_service_sec",
    "sd_service_sec",
    "mean_ticket_value",
]


# Reading inputs ----------------------------------------------------------------


def read_tickets(path: str) -> list[Ticket]:
    with open(path, newline="", encoding="utf-8") as f:
        return [Ticket(**row) for row in csv.DictReader(f)]


def read_roster(path: str) -> dict[tuple[int, int], int]:
    """Current staff per (weekday, hour). Slots missing from the file count as 0 staff."""
    roster: dict[tuple[int, int], int] = {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            slot = RosterSlot(**row)
            roster[(slot.day_of_week, slot.hour)] = slot.staff_on_shift
    return roster


def read_truth(path: str) -> dict[tuple[int, int], float]:
    truth: dict[tuple[int, int], float] = {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            truth[(int(row["day_of_week"]), int(row["hour"]))] = float(row["true_arrivals_per_hour"])
    return truth


def open_slots() -> list[tuple[int, int]]:
    return [(dow, h) for dow in range(7) for h in range(*OPENING_HOURS[dow])]


# Queueing maths ----------------------------------------------------------------


def erlang_c(c: int, a: float) -> float:
    """Probability an arriving customer has to wait, with c servers and offered load a."""
    if c <= 0 or a >= c:
        return 1.0
    if a <= 0:
        return 0.0
    term = 1.0  # a^k / k! for k = 0
    partial_sum = 1.0
    for k in range(1, c):
        term *= a / k
        partial_sum += term
    top = term * (a / c) * (c / (c - a))  # a^c/c! * c/(c-a)
    return top / (partial_sum + top)


def service_level(c: int, lam: float, mu: float, wait_sec: float) -> float:
    """P(wait <= wait_sec). lam and mu are per hour."""
    if lam <= 0:
        return 1.0
    if c <= 0 or c * mu <= lam:
        return 0.0
    return 1.0 - erlang_c(c, lam / mu) * math.exp(-(c * mu - lam) * wait_sec / 3600)


def average_wait_sec(c: int, lam: float, mu: float) -> float | None:
    """Average speed of answer in seconds; None if the queue never clears."""
    if lam <= 0:
        return 0.0
    if c <= 0 or c * mu <= lam:
        return None
    return erlang_c(c, lam / mu) / (c * mu - lam) * 3600


def lost_fraction(c: int, lam: float, mu: float, patience_sec: float) -> float:
    """Share of arrivals that give up when everyone leaves after waiting patience_sec (M/M/c+D queue).

    Valid at any load, including above 100 %. The Erlang C tail must not be used here: it describes a
    queue nobody ever leaves, which near 100 % load would count almost every customer as lost.
    """
    if lam <= 0:
        return 0.0
    if c <= 0:
        return 1.0
    a = lam / mu
    patience = patience_sec / 3600
    drain = c * mu - lam  # negative when overloaded
    term = below_c = 1.0  # a^k / k! and its running sum for k = 0 .. c-1
    for k in range(1, c):
        term *= a / k
        below_c += term
    inflow = lam * term
    waiting = inflow * (patience if abs(drain * patience) < 1e-9 else (1 - math.exp(-drain * patience)) / drain)
    leaving = inflow * math.exp(-drain * patience) / (c * mu)
    return leaving / (below_c + waiting + leaving)


def required_staff(lam: float, mu: float, target: float, wait_sec: float) -> int:
    """Smallest head-count that meets the service-level target (capped at MAX_STAFF)."""
    if lam <= 0:
        return MIN_STAFF_WHEN_OPEN
    for c in range(max(1, MIN_STAFF_WHEN_OPEN), MAX_STAFF + 1):
        if service_level(c, lam, mu, wait_sec) >= target:
            return c
    return MAX_STAFF


# Analysis ----------------------------------------------------------------------


def summarise_slots(tickets: list[Ticket]) -> dict[tuple[int, int], dict]:
    """Per (weekday, hour): mean / sd arrivals per hour and mean service time."""
    dates_by_dow: dict[int, set[date]] = defaultdict(set)
    counts: dict[tuple[int, int], dict[date, int]] = defaultdict(lambda: defaultdict(int))
    durations: dict[tuple[int, int], list[int]] = defaultdict(list)

    for t in tickets:
        d = t.timestamp.date()
        dow = d.weekday()
        dates_by_dow[dow].add(d)
        counts[(dow, t.timestamp.hour)][d] += 1
        durations[(dow, t.timestamp.hour)].append(t.service_duration_sec)

    overall_service = mean(t.service_duration_sec for t in tickets)

    slots: dict[tuple[int, int], dict] = {}
    for dow, hour in open_slots():
        days = sorted(dates_by_dow.get(dow, set()))
        per_day = [counts[(dow, hour)].get(d, 0) for d in days]  # zero-ticket hours count as zero
        n_tickets = len(durations[(dow, hour)])
        slots[(dow, hour)] = {
            "days_observed": len(days),
            "mean_arrivals": mean(per_day) if per_day else 0.0,
            "sd_arrivals": pstdev(per_day) if len(per_day) > 1 else 0.0,
            "avg_service_sec": mean(durations[(dow, hour)]) if n_tickets >= MIN_TICKETS_FOR_CELL_SERVICE_TIME else overall_service,
            "tickets": n_tickets,
        }
    return slots


def analyze_slots(
    slots: dict[tuple[int, int], dict],
    roster: dict[tuple[int, int], int],
    avg_ticket_value: float,
    target: float,
    truth: dict[tuple[int, int], float] | None,
) -> list[dict]:
    lost_value = avg_ticket_value * CONTRIBUTION_MARGIN_PCT
    results = []
    for (dow, hour), s in sorted(slots.items()):
        lam = s["mean_arrivals"]
        mu = 3600 / s["avg_service_sec"]
        load = lam / mu
        req = required_staff(lam, mu, target, TARGET_WAIT_SECONDS)
        req_busy = required_staff(lam + s["sd_arrivals"], mu, target, TARGET_WAIT_SECONDS)
        cur = roster.get((dow, hour), 0)
        gap = cur - req

        lost_cur = lam * lost_fraction(cur, lam, mu, PATIENCE_SECONDS)
        lost_req = lam * lost_fraction(req, lam, mu, PATIENCE_SECONDS)
        asa = average_wait_sec(cur, lam, mu)
        idle_hours = max(0, gap)

        row = {
            "day_of_week": dow,
            "day": DAY_NAMES[dow],
            "hour": hour,
            "slot": f"{DAY_NAMES[dow]} {hour:02d}:00",
            "days_observed": s["days_observed"],
            "mean_arrivals_per_hour": round(lam, 1),
            "sd_arrivals_per_hour": round(s["sd_arrivals"], 1),
            "avg_service_sec": round(s["avg_service_sec"]),
            "offered_load_erlangs": round(load, 2),
            "required_staff": req,
            "required_staff_busy_day": req_busy,
            "current_staff": cur,
            "gap": gap,
            "status": "Short-staffed" if gap < 0 else ("Over-staffed" if gap > 0 else "OK"),
            "utilisation_current_pct": round(load / cur * 100, 1) if cur > 0 else None,
            "p_wait_current_pct": round(erlang_c(cur, load) * 100, 1),
            "service_level_current_pct": round(service_level(cur, lam, mu, TARGET_WAIT_SECONDS) * 100, 1),
            "avg_wait_current_sec": round(asa) if asa is not None else "never clears",
            "service_level_required_pct": round(service_level(req, lam, mu, TARGET_WAIT_SECONDS) * 100, 1),
            "lost_customers_per_week_current": round(lost_cur, 1),
            "lost_contribution_per_week_current": round(lost_cur * lost_value, 2),
            "idle_staff_hours_per_week": idle_hours,
            "idle_cost_per_week": round(idle_hours * HOURLY_WAGE, 2),
            "wage_cost_per_week_current": round(cur * HOURLY_WAGE, 2),
            "wage_cost_per_week_required": round(req * HOURLY_WAGE, 2),
            # kept unrounded for the roll-ups
            "_lam": lam,
            "_mu": mu,
            "_lost_cur": lost_cur,
            "_lost_req": lost_req,
            "_sl_cur": service_level(cur, lam, mu, TARGET_WAIT_SECONDS),
            "_sl_req": service_level(req, lam, mu, TARGET_WAIT_SECONDS),
        }
        if truth is not None:
            true_lam = truth.get((dow, hour))
            row["true_arrivals_per_hour"] = true_lam
            row["required_staff_from_truth"] = (
                required_staff(true_lam, mu, target, TARGET_WAIT_SECONDS) if true_lam is not None else None
            )
        results.append(row)
    return results


def build_daily_summary(results: list[dict], avg_ticket_value: float) -> list[dict]:
    lost_value = avg_ticket_value * CONTRIBUTION_MARGIN_PCT
    summary = []
    for dow in range(7):
        rows = [r for r in results if r["day_of_week"] == dow]
        if not rows:
            continue
        arrivals = sum(r["_lam"] for r in rows) or 1.0
        peak = max(rows, key=lambda r: r["_lam"])
        cur_hours = sum(r["current_staff"] for r in rows)
        req_hours = sum(r["required_staff"] for r in rows)
        lost_cur = sum(r["_lost_cur"] for r in rows)
        lost_req = sum(r["_lost_req"] for r in rows)
        idle_cost = sum(r["idle_staff_hours_per_week"] for r in rows) * HOURLY_WAGE
        summary.append(
            {
                "day": DAY_NAMES[dow],
                "open_hours": len(rows),
                "mean_customers_per_day": round(arrivals),
                "peak_hour": f"{peak['hour']:02d}:00",
                "peak_arrivals_per_hour": peak["mean_arrivals_per_hour"],
                "peak_required_staff": max(r["required_staff"] for r in rows),
                "current_staff_hours": cur_hours,
                "required_staff_hours": req_hours,
                "hours_short_staffed": sum(1 for r in rows if r["gap"] < 0),
                "hours_over_staffed": sum(1 for r in rows if r["gap"] > 0),
                "wage_cost_current": round(cur_hours * HOURLY_WAGE, 2),
                "wage_cost_required": round(req_hours * HOURLY_WAGE, 2),
                "idle_cost": round(idle_cost, 2),
                "lost_customers_current": round(lost_cur, 1),
                "lost_contribution_current": round(lost_cur * lost_value, 2),
                "lost_customers_required": round(lost_req, 1),
                "lost_contribution_required": round(lost_req * lost_value, 2),
                "service_level_current_pct": round(sum(r["_sl_cur"] * r["_lam"] for r in rows) / arrivals * 100, 1),
                "service_level_required_pct": round(sum(r["_sl_req"] * r["_lam"] for r in rows) / arrivals * 100, 1),
                "total_cost_current": round(cur_hours * HOURLY_WAGE + lost_cur * lost_value, 2),
                "total_cost_required": round(req_hours * HOURLY_WAGE + lost_req * lost_value, 2),
            }
        )

    total = {"day": "Week total"}
    for f in DAILY_FIELDS[1:]:
        if f in ("peak_hour",):
            total[f] = ""
        elif f in ("peak_arrivals_per_hour", "peak_required_staff"):
            total[f] = max(d[f] for d in summary)
        elif f.startswith("service_level"):
            weights = [d["mean_customers_per_day"] for d in summary]
            total[f] = round(sum(d[f] * w for d, w in zip(summary, weights)) / (sum(weights) or 1), 1)
        else:
            total[f] = round(sum(d[f] for d in summary), 2)
    summary.append(total)
    return summary


def build_cost_comparison(
    slots: dict[tuple[int, int], dict],
    roster: dict[tuple[int, int], int],
    results: list[dict],
    avg_ticket_value: float,
    chosen_target: float,
) -> list[dict]:
    """Weekly and annual cost of the current roster vs. a right-sized roster at each target."""
    lost_value = avg_ticket_value * CONTRIBUTION_MARGIN_PCT
    target_req = {(r["day_of_week"], r["hour"]): r["required_staff"] for r in results}

    def scenario(name: str, target_pct: float | None, staffing: dict[tuple[int, int], int]) -> dict:
        hours = sum(staffing.get(k, 0) for k in slots)
        wage = hours * HOURLY_WAGE
        lost = 0.0
        sl_weighted = 0.0
        total_lam = 0.0
        for key, s in slots.items():
            lam, mu = s["mean_arrivals"], 3600 / s["avg_service_sec"]
            c = staffing.get(key, 0)
            lost += lam * lost_fraction(c, lam, mu, PATIENCE_SECONDS)
            sl_weighted += lam * service_level(c, lam, mu, TARGET_WAIT_SECONDS)
            total_lam += lam
        total_week = wage + lost * lost_value
        return {
            "scenario": name,
            "service_level_target_pct": target_pct,
            "staff_hours_per_week": hours,
            "wage_cost_per_week": round(wage, 2),
            "hours_over_vs_target_roster": sum(max(0, staffing.get(k, 0) - target_req[k]) for k in slots),
            "hours_short_vs_target_roster": sum(max(0, target_req[k] - staffing.get(k, 0)) for k in slots),
            "service_level_achieved_pct": round(sl_weighted / (total_lam or 1) * 100, 1),
            "lost_customers_per_week": round(lost, 1),
            "lost_contribution_per_week": round(lost * lost_value, 2),
            "total_cost_per_week": round(total_week, 2),
            "total_cost_per_year": round(total_week * 52, 2),
        }

    rows = [scenario("Current roster", None, roster)]
    for target in SERVICE_LEVEL_SWEEP:
        staffing = {
            key: required_staff(s["mean_arrivals"], 3600 / s["avg_service_sec"], target, TARGET_WAIT_SECONDS)
            for key, s in slots.items()
        }
        label = f"Required: {round(target * 100)}% served within {TARGET_WAIT_SECONDS // 60} min"
        if abs(target - chosen_target) < 1e-9:
            label += " (target)"
        rows.append(scenario(label, round(target * 100), staffing))

    current_year = rows[0]["total_cost_per_year"]
    for r in rows:
        r["saving_vs_current_per_year"] = round(current_year - r["total_cost_per_year"], 2)
    return rows


def build_service_times(tickets: list[Ticket]) -> list[dict]:
    by_type: dict[str, list[Ticket]] = defaultdict(list)
    for t in tickets:
        by_type[t.service_type].append(t)
    total = len(tickets) or 1
    rows = []
    for service_type, ts in sorted(by_type.items(), key=lambda kv: -len(kv[1])):
        durations = [t.service_duration_sec for t in ts]
        rows.append(
            {
                "service_type": service_type,
                "tickets": len(ts),
                "share_pct": round(len(ts) / total * 100, 1),
                "mean_service_sec": round(mean(durations)),
                "median_service_sec": round(median(durations)),
                "sd_service_sec": round(pstdev(durations)) if len(durations) > 1 else 0,
                "mean_ticket_value": round(mean(t.ticket_value for t in ts), 2),
            }
        )
    durations = [t.service_duration_sec for t in tickets]
    rows.append(
        {
            "service_type": "All tickets",
            "tickets": len(tickets),
            "share_pct": 100.0,
            "mean_service_sec": round(mean(durations)),
            "median_service_sec": round(median(durations)),
            "sd_service_sec": round(pstdev(durations)) if len(durations) > 1 else 0,
            "mean_ticket_value": round(mean(t.ticket_value for t in tickets), 2),
        }
    )
    return rows


def method_notes(avg_ticket_value: float, n_tickets: int, first: date, last: date, target: float) -> list[tuple[str, str]]:
    return [
        ("Question", "How many staff does this business actually need in each hour of each weekday, and what does the current roster cost in idle wages and walked-out customers?"),
        ("Data", f"{n_tickets:,} validated tickets from {first} to {last}. Each ticket's timestamp is treated as a customer arrival and service_duration_sec as the time one staff member was busy with them."),
        ("Arrivals Heatmap", "Mean tickets per hour for each weekday x hour slot, averaged over every observed day of that weekday (hours with no tickets count as zero). Darker = busier."),
        ("Erlang C", "Standard M/M/c queueing formula for the probability that an arriving customer must wait, given c staff and offered load a = arrivals per hour x mean service time. Assumes Poisson arrivals, exponential service times and infinite patience; real-world results are approximate."),
        ("Offered load (Erlangs)", "Arrivals per hour x mean service time in hours. It is the average number of staff busy serving customers, so it is a hard floor on head-count: below it the queue grows without limit."),
        ("Required Staff", f"Smallest head-count in each slot such that at least {round(target * 100)}% of customers start being served within {TARGET_WAIT_SECONDS // 60} minutes of arriving, never fewer than {MIN_STAFF_WHEN_OPEN} while open."),
        ("required_staff_busy_day", "Same calculation using the mean arrivals plus one standard deviation across days, i.e. what a noticeably busy version of that slot needs. Use it to decide where an on-call or flexible shift is worth having."),
        ("Current Roster", "Read from data/current_roster.csv: staff_on_shift per weekday x hour. Slots missing from the file are treated as unstaffed."),
        ("Staffing Gap", "current_staff minus required_staff. Negative (red) = short-staffed, customers queue or leave. Positive (amber) = idle capacity being paid for. Zero (green) = right-sized."),
        ("Utilisation", "Offered load divided by staff on shift. Above ~85% queues build quickly; the formula is undefined at 100%+ because the queue never clears."),
        ("Service level / avg wait", "P(wait <= target) and the average wait before service (ASA) under the current roster, from the Erlang C formulas. 'never clears' means arrivals exceed what the rostered staff can serve."),
        ("Lost customers", f"Customers are assumed to leave after waiting {PATIENCE_SECONDS // 60} minutes. Expected walk-outs per week = arrivals x P(wait would exceed patience) in a queue that impatient customers really do leave (M/M/c+D). Each one who leaves shortens the wait for those behind, so this is lower than the plain Erlang C tail."),
        ("Lost contribution", f"Lost customers x average ticket value ({avg_ticket_value:.2f}) x contribution margin ({round(CONTRIBUTION_MARGIN_PCT * 100)}%). This is the profit that walks out of the door, not the revenue."),
        ("Idle cost", f"Staff-hours above requirement x fully loaded hourly wage ({HOURLY_WAGE:.2f}). It is wages paid for capacity the demand does not use."),
        ("Total cost", "Wage cost plus lost contribution. Comparing this figure between the current roster and the required roster is the point of the exercise: cutting idle hours saves wages, adding staff at peaks recovers walk-outs."),
        ("Cost Comparison", f"The required roster is recomputed for several service-level targets ({', '.join(f'{round(t * 100)}%' for t in SERVICE_LEVEL_SWEEP)}) so the owner can see the price of a tighter or looser promise to customers. 'saving_vs_current_per_year' is positive when the scenario is cheaper than today's roster all-in."),
        ("Caveats", "Whole-hour slots hide within-hour peaks; multi-skilled staff, breaks, setup and cleaning time are not modelled; the roster grid is a requirement, not a legal shift plan. Use it to decide where to add and remove hours, then build shifts around it."),
    ]


# Workbook ----------------------------------------------------------------------


def autosize_columns(ws) -> None:
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(length + 2, 60)


def style_header(ws, row: int = 1) -> None:
    for cell in ws[row]:
        if cell.value is not None:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_sheet(ws, fieldnames: list[str], rows: list[dict], total_row: bool = False) -> None:
    ws.append(fieldnames)
    style_header(ws)
    for row in rows:
        ws.append([row.get(f, "") for f in fieldnames])
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}{len(rows) + 1}"
        if total_row:
            for cell in ws[len(rows) + 1]:
                cell.font = TOTAL_FONT
    autosize_columns(ws)


def write_grid(ws, results: list[dict], field: str, title: str, decimals: int = 0) -> None:
    """Write a weekday x hour grid of one metric, with one header row and hour labels down column A."""
    ws.append([title] + DAY_NAMES)
    style_header(ws)
    hours = sorted({h for h in range(min(o for o, _ in OPENING_HOURS.values()), max(c for _, c in OPENING_HOURS.values()))})
    lookup = {(r["day_of_week"], r["hour"]): r[field] for r in results}
    for h in hours:
        ws.append([f"{h:02d}:00"] + [lookup.get((dow, h)) for dow in range(7)])
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=8):
        for cell in row_cells:
            if cell.value is None:
                cell.fill = CLOSED_FILL
            else:
                cell.number_format = "0" if decimals == 0 else "0." + "0" * decimals
                cell.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 12
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 9
    ws.freeze_panes = "B2"


def grid_range(ws) -> str:
    return f"B2:H{ws.max_row}"


def add_heat_scale(ws) -> None:
    ws.conditional_formatting.add(
        grid_range(ws),
        ColorScaleRule(start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=50, mid_color="9DC3E6", end_type="max", end_color="1F4E78"),
    )


def add_gap_colours(ws) -> None:
    rng = grid_range(ws)
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], fill=SHORT_FILL))
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], fill=IDLE_FILL))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["0"], fill=OK_FILL))
    ws.append([])
    ws.append(["Legend", "Red = short-staffed", "", "Amber = over-staffed (idle)", "", "Green = right-sized"])


def highlight_hourly_status(ws, fieldnames: list[str]) -> None:
    status_col = fieldnames.index("status")
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
        status = row_cells[status_col].value
        fill = SHORT_FILL if status == "Short-staffed" else IDLE_FILL if status == "Over-staffed" else None
        if fill:
            for cell in row_cells:
                cell.fill = fill


def build_workbook(
    input_rows: list[dict],
    results: list[dict],
    daily: list[dict],
    costs: list[dict],
    service_times: list[dict],
    notes: list[tuple[str, str]],
    has_truth: bool,
) -> Workbook:
    wb = Workbook()

    ws = wb.active
    ws.title = "Input Data"
    write_sheet(ws, CSV_FIELDS, input_rows)

    ws = wb.create_sheet("Arrivals Heatmap")
    write_grid(ws, results, "mean_arrivals_per_hour", "Arrivals / hour", decimals=1)
    add_heat_scale(ws)

    ws = wb.create_sheet("Required Staff")
    write_grid(ws, results, "required_staff", "Staff needed")
    add_heat_scale(ws)

    ws = wb.create_sheet("Current Roster")
    write_grid(ws, results, "current_staff", "Staff rostered")
    add_heat_scale(ws)

    ws = wb.create_sheet("Staffing Gap")
    write_grid(ws, results, "gap", "Current - needed")
    add_gap_colours(ws)

    ws = wb.create_sheet("Hourly Detail")
    fields = HOURLY_FIELDS + (["true_arrivals_per_hour", "required_staff_from_truth"] if has_truth else [])
    write_sheet(ws, fields, results)
    highlight_hourly_status(ws, fields)

    ws = wb.create_sheet("Daily Summary")
    write_sheet(ws, DAILY_FIELDS, daily, total_row=True)

    ws = wb.create_sheet("Cost Comparison")
    write_sheet(ws, COST_FIELDS, costs)

    ws = wb.create_sheet("Service Times")
    write_sheet(ws, SERVICE_FIELDS, service_times, total_row=True)

    ws = wb.create_sheet("Method Notes")
    ws.append(["Item", "Explanation"])
    style_header(ws)
    for item, text in notes:
        ws.append([item, text])
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 120
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row_cells[0].font = TOTAL_FONT
        row_cells[1].alignment = Alignment(wrap_text=True, vertical="top")

    return wb


# Entry point -------------------------------------------------------------------


def main() -> None:
    parser = argparse.ArgumentParser(description="Analyze validated ticket timestamps and write a staffing workbook.")
    parser.add_argument("--input", type=str, default=VALIDATED_DATA_PATH, help="Path to the validated ticket CSV")
    parser.add_argument("--roster", type=str, default=ROSTER_PATH, help="Path to the current roster CSV (day_of_week, hour, staff_on_shift)")
    parser.add_argument("--output", type=str, default=OUTPUT_WORKBOOK_PATH, help="Path to write the Excel workbook to")
    parser.add_argument(
        "--service-level", type=float, default=SERVICE_LEVEL_TARGET, help=f"Fraction of customers to serve within the target wait (default: {SERVICE_LEVEL_TARGET})"
    )
    parser.add_argument(
        "--truth", type=str, default=TRUTH_DATA_PATH, help="Optional true arrival-rate file from generate_data.py; adds comparison columns if present"
    )
    args = parser.parse_args()

    tickets = read_tickets(args.input)
    with open(args.input, newline="", encoding="utf-8") as f:
        input_rows = list(csv.DictReader(f))
    roster = read_roster(args.roster)
    truth = read_truth(args.truth) if os.path.exists(args.truth) else None

    avg_ticket_value = mean(t.ticket_value for t in tickets)
    slots = summarise_slots(tickets)
    results = analyze_slots(slots, roster, avg_ticket_value, args.service_level, truth)
    daily = build_daily_summary(results, avg_ticket_value)
    costs = build_cost_comparison(slots, roster, results, avg_ticket_value, args.service_level)
    service_times = build_service_times(tickets)
    first = min(t.timestamp for t in tickets).date()
    last = max(t.timestamp for t in tickets).date()
    notes = method_notes(avg_ticket_value, len(tickets), first, last, args.service_level)

    wb = build_workbook(input_rows, results, daily, costs, service_times, notes, truth is not None)
    os.makedirs(os.path.dirname(args.output) or ".", exist_ok=True)
    wb.save(args.output)

    week = daily[-1]
    short = sum(1 for r in results if r["gap"] < 0)
    over = sum(1 for r in results if r["gap"] > 0)
    print(f"Analyzed {len(tickets)} tickets across {len(results)} weekday x hour slots -> {args.output}")
    print(f"Current roster: {week['current_staff_hours']} staff-hours/week; required: {week['required_staff_hours']} "
          f"({short} slots short-staffed, {over} slots over-staffed).")
    print(f"Weekly cost (wages + lost contribution): current {week['total_cost_current']:.2f} vs required {week['total_cost_required']:.2f}")
    sat = next((d for d in daily if d["day"] == "Sat"), None)
    if sat:
        print(f"Saturday: rostered {sat['current_staff_hours']} staff-hours, need {sat['required_staff_hours']} "
              f"(peak {sat['peak_required_staff']} staff at {sat['peak_hour']}).")


if __name__ == "__main__":
    main()
