# Staffing for SMEs

*How many staff do you actually need on a Saturday?*

Shops, cafés, call desks and clinics tend to staff by habit: the same three people
every Saturday, two every weekday morning, whatever worked last year. Wages are usually
the biggest cost an SME can actually control, so a roster that is one person too many
on quiet mornings and one too few at the lunchtime peak leaks money twice, as idle
wages and as customers who look at the queue and walk out.

This is a small pipeline that generates six months of fake POS / ticket timestamps,
validates them, works out how busy every weekday × hour slot really is, applies the
**Erlang C** queueing formula to find the minimum staff that hits a service-level target
in each slot, and compares that with the roster the business runs today. Everything is
written into a single Excel workbook:

- an **hourly heatmap** of customer arrivals, weekday × hour
- a **required-staff grid** for the same slots
- the **current roster vs. required**, colour-coded short-staffed / idle / right-sized
- a **cost comparison**: wages for idle capacity vs. contribution lost to walk-outs,
  for the current roster and for right-sized rosters at several service-level targets

## The method

- **Arrival rate by weekday and hour** — every ticket timestamp is a customer arrival.
  For each weekday × hour slot the mean (and standard deviation) of arrivals per hour is
  taken across all observed days of that weekday, counting hours with no tickets as zero.
- **Service time from the data** — `service_duration_sec` on each ticket gives the time
  one staff member was busy; the slot's mean service time sets the service rate `μ`.
- **Offered load** — `a = λ / μ`, arrivals per hour × mean service time in hours. This is
  the average number of staff busy serving, and a hard floor on head-count.
- **Erlang C (M/M/c queue)** — probability an arriving customer must wait, with `c` staff:
  `Ec = [aᶜ/c! · c/(c−a)] / [Σₖ₍₀…c₋₁₎ aᵏ/k! + aᶜ/c! · c/(c−a)]`.
- **Service level** — `P(wait ≤ T) = 1 − Ec · exp(−(c·μ − λ)·T)`; average wait
  (ASA) `= Ec / (c·μ − λ)`.
- **Required staff** — the smallest `c` such that `P(wait ≤ T) ≥ target`, by default
  **80 % of customers served within 5 minutes**, never fewer than one person while open.
  A second figure uses mean + 1 standard deviation of arrivals, i.e. what a *busy* version
  of that slot needs.
- **Cost of idle time** — staff-hours above requirement × fully loaded hourly wage.
- **Cost of lost customers** — customers are assumed to leave after waiting longer
  than their patience (default 10 minutes). Expected walk-outs come from the queue with
  impatient customers (M/M/c+D), which stays valid when a slot is overloaded, × average
  ticket value × contribution margin.
- **Staffing curve** — the required roster is recomputed for 70 / 80 / 90 / 95 % targets,
  so the owner can see what a tighter or looser promise to customers costs per year.

## How it works

Three scripts, run in order, each consuming the previous one's output:

1. **`generate_data.py`** — uses [Faker](https://faker.readthedocs.io/) to simulate 26 weeks
   of a counter-service business. Each weekday has a hidden true arrival profile (weekday
   lunch and after-work peaks, a busy Saturday afternoon, a gentler late-opening Sunday),
   with day-to-day and week-to-week noise. Every arrival becomes one ticket with a
   timestamp, service type, service duration, value and payment method, written to
   `data/tickets_raw.csv`. A small percentage of rows are deliberately corrupted (blank or
   unparseable timestamps, tickets stamped at 3 a.m., negative or day-long durations,
   unknown service types, a duplicate ticket id) so the next step has real errors to catch.
   It also writes the habit-based **current roster** to `data/current_roster.csv` and the
   hidden true arrival rates to `data/arrival_rates_truth.csv`.
2. **`validate_data.py`** — checks every row in `data/tickets_raw.csv` against the schema in
   `staffing_common.py` (via [pydantic](https://docs.pydantic.dev/)), including an
   inside-opening-hours rule and a plausible-service-time rule, drops invalid or duplicate
   rows, and writes:
   - `data/tickets_validated.csv` — the clean rows
   - `data/validation_report.txt` — what was rejected and why
3. **`analyze_staffing.py`** — reads `data/tickets_validated.csv` and `data/current_roster.csv`,
   runs the queueing model per slot, and writes a new `output/staffing_analysis.xlsx`
   workbook with ten sheets:
   - **Input Data** — the validated tickets the analysis ran on
   - **Arrivals Heatmap** — mean arrivals per hour, weekday × hour, colour-scaled
   - **Required Staff** — minimum staff per slot to hit the service-level target
   - **Current Roster** — what the business rosters today, same grid
   - **Staffing Gap** — current minus required; red = short-staffed, amber = idle, green = right
   - **Hourly Detail** — one row per slot: load, utilisation, P(wait), service level, average
     wait, expected walk-outs, idle hours and all costs per week. If
     `data/arrival_rates_truth.csv` exists, the true arrival rate and the staff it implies are
     added for comparison.
   - **Daily Summary** — per weekday: customers, peak hour, staff-hours current vs. required,
     wage cost, idle cost, lost customers and lost contribution, service level achieved
   - **Cost Comparison** — current roster vs. required rosters at each service-level target,
     weekly and annualised, with the saving versus today
   - **Service Times** — how long each kind of transaction really takes and what it is worth
   - **Method Notes** — plain-language explanation of every column, for the business reader

`staffing_common.py` holds the shared data model, file paths, opening hours and the
staffing / cost assumptions used by all three scripts.

> **Example Results** : [sample_results.xlsx](./sample_results.xlsx)
![sample output](example_results.png "Arrivals heatmap and Saturday roster vs. requirement")

## Setup

### 1. Get the code

```powershell
git clone <your-repo-url>
cd staffing-for-smes
```

### 2. Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+. The Erlang C maths is written with the standard library's `math`
and `statistics` modules — no `numpy`, `scipy` or `pandas` needed.

## Usage

Run the three scripts in order from the project root, with the virtual environment
activated:

```powershell
python generate_data.py --weeks 26 --seed 42
python validate_data.py
python analyze_staffing.py
```

Then open `output/staffing_analysis.xlsx`.

### Options

| Script | Flag | Default | Description |
| --- | --- | --- | --- |
| `generate_data.py` | `--weeks` | `26` | Weeks of ticket history to simulate |
| | `--start` | `2026-03-02` | First day of the history (a Monday) |
| | `--base-rate` | `40` | Arrivals per hour at a "normal" hour; peaks run about 1.6× this |
| | `--error-rate` | `0.02` | Fraction of rows to deliberately corrupt (`0` for a perfectly clean dataset) |
| | `--seed` | none | Random seed, for reproducible output |
| | `--output` | `data/tickets_raw.csv` | Where to write the raw tickets |
| | `--roster-output` | `data/current_roster.csv` | Where to write the current roster |
| | `--truth-output` | `data/arrival_rates_truth.csv` | Where to write the hidden true arrival rates |
| `validate_data.py` | `--input` | `data/tickets_raw.csv` | File to validate |
| | `--output` | `data/tickets_validated.csv` | Where to write the cleaned data |
| | `--report` | `data/validation_report.txt` | Where to write the rejection report |
| `analyze_staffing.py` | `--input` | `data/tickets_validated.csv` | File to analyze |
| | `--roster` | `data/current_roster.csv` | Current roster (`day_of_week`, `hour`, `staff_on_shift`) |
| | `--service-level` | `0.80` | Fraction of customers to serve within the target wait |
| | `--output` | `output/staffing_analysis.xlsx` | Where to write the results workbook |
| | `--truth` | `data/arrival_rates_truth.csv` | Optional truth file; adds comparison columns if present |

Every script can also point at a custom input/output path, so you can drop in your own
real POS or ticketing export (one row per ticket, matching the columns in
`staffing_common.py`) plus a CSV of your actual roster, and run them straight through
`validate_data.py` and `analyze_staffing.py`, skipping `generate_data.py`. Opening hours,
the service-level target and wait, customer patience, hourly wage, contribution margin and
the minimum staff while open are constants at the top of `staffing_common.py`.

## Reading the results

- Start on **Staffing Gap**. Red cells are where customers queue or leave; amber cells are
  where you pay for people the demand does not use. A day whose total staff-hours already
  match the requirement can still be badly rostered: the fix is moving hours from the amber
  cells to the red ones, not hiring.
- **Daily Summary** answers the title question per weekday: `peak_required_staff` and
  `required_staff_hours` are the head-count and hours the data supports, and
  `total_cost_current` vs. `total_cost_required` is what the habit roster costs.
- On **Cost Comparison**, the all-in cost (wages + lost contribution) usually falls as the
  service-level target rises from a low level, then climbs again once every extra person is
  buying seconds of waiting time for customers who would have stayed anyway. The cheapest
  row is the target worth planning to.
- Use `required_staff_busy_day` in **Hourly Detail** to see where a flexible or on-call
  shift is worth having rather than a permanent extra person.
- Erlang C assumes random (Poisson) arrivals, exponential service times and infinitely
  patient customers, and whole-hour slots hide within-hour surges. Breaks, set-up, cleaning
  and multi-skilling are not modelled. Treat the grid as a requirement to build shifts
  around, not as a shift plan.

## Project layout

```
staffing-for-smes/
├── staffing_common.py      # shared schema, file paths, opening hours, targets & cost assumptions
├── generate_data.py        # step 1: fake ticket timestamps + current roster + hidden true rates
├── validate_data.py        # step 2: schema validation / cleaning
├── analyze_staffing.py     # step 3: Erlang C staffing grid, gap analysis, cost comparison -> Excel
├── requirements.txt
├── sample_results.xlsx     # example output workbook
├── example_results.png     # preview of the heatmap and the Saturday gap
├── data/                   # generated CSVs + validation report (not committed)
└── output/                 # generated Excel workbook (committed)
```

`data/` is gitignored (apart from a `.gitkeep` placeholder) since its contents are
reproducible by re-running the scripts — as is `.venv/`, so the virtual environment itself
is never pushed to the repo. `output/` is committed, so the latest workbook can be opened
straight from GitHub without running the pipeline.


> **Disclaimer** — This software is provided for educational and demonstration purposes only. See the full [Disclaimer & EULA](./DISCLAIMER.md) for details.
