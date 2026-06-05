# Parish Demographics Generator (Go)

This program reads a parish member Excel export, filters active parishioners, and generates:

- An interactive HTML report with demographic charts
- A 10-year population projection based on Dutch average life expectancy assumptions
- CSV summary files for reuse in reports

## What gets included

A row is included when:

- `Relatiestatus` equals `Parochiaan` (case-insensitive)
- `Geografisch parochienummer` equals `12493`
- `Geografisch locatienaam` is one of:
  - `Goddelijke Verlosser`
  - `De Heer die wederkomt`
  - `H. Andreas`
  - `H. Paulus`
- `Geboortedatum` is present and parseable

Rows with unknown location names are excluded from per-location charts but can still be counted for parish-level validation in logs.

Required columns in the first sheet:

- `Relatiestatus`
- `Geografisch locatienaam`
- `Geografisch parochienummer`
- `Geboortedatum`
- `Geslacht`

## Run

```bash
go run . \
  -input ./ledenadministratie_2026-05.xlsx \
  -out ./output \
  -age-bin 5 \
  -projection-years 10 \
  -life-expectancy 82.0 \
  -life-sd 10.0 \
  -reference-date 2026-06-04 \
  -max-age 100
```

## Output

The program writes files to `-out` (default `./output`):

- `index.html` (interactive report)
- `demographics_summary.csv`
- `projection_summary.csv`

The HTML report includes:

- Leeftijdsverdeling per locatie with 2026/2036 toggle
- Totals per selected location
- 10-year projection (basis and optimistic scenario)
- Hover info popups explaining filter rules and projection logic

## Notes on projection model

The 10-year projection uses a survival curve centered on average life expectancy (default 82 years) and a configurable spread (`-life-sd`, default 10 years). It is probability-based and returns expected counts (not a hard age cutoff and not an exact person-level forecast).

You can update assumptions anytime without code changes by using flags.
