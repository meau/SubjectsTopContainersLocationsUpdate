# README — `SubjectsAgentsTopContainersLocationsUpdate.py`

## Purpose

This script processes one spreadsheet and performs three updates in one run:

1. create/find top containers and link to archival objects  
2. attach locations to top containers  
3. create/find subjects and corporate agents and link them to archival objects  

Designed for production use:
- single spreadsheet pass
- shared caches for speed
- safer writes (fresh GET before append)
- location writes verified after POST

---

## Required Inputs

### Files
- `SubjectsAgentsTopContainersLocationsUpdate.py`
- `input.xlsx`
- `secrets.json`

Optional (recommended):
- `cache_location_lookup.json`

---

## Spreadsheet Requirements

### Core columns
- `EAD ID`
- `Component Unique Identifier`

### Top container step
- `Top Container`

### Location step
- `Top Container`
- `ArchivesSpace Location`

### Subjects (repeatable)
- `Subject (n) Term` *(required)*
- `Subject (n) Type` *(optional)*
- `Subject (n) Source` *(optional)*
- `Subject (n) Authority ID` *(optional)*

### Corporate agents (repeatable)
- `Corporate Agent header string(n)` *(required)*
- `Corporate Agent Role(n)` *(optional — defaults to `subject`)*
- `Corporate Agent (n) Authority ID` *(optional)*

---

## `secrets.json`

```json
{
  "baseurl": ".../staff/api",
  "username": "...",
  "password": "...",
  "repository": 2,
  "verify_ssl": true,
  "vocabulary_uri": "/vocabularies/1"
}
```

---

## What It Does (Short Version)

### Top containers
- find AO by `EAD ID` + `Component ID`
- create/find top container (type = `roll`)
- link if missing

### Locations
- parse `SHELF floor.aisle.unit.shelf`
- resolve location via cache or lookup
- attach if missing
- verify via re-GET

### Subjects & agents
- use spreadsheet values directly (no external reconciliation)
- find by authority ID → else by title
- create if missing
- link if missing

---

## Key Assumptions

- top container type = `roll`
- AO lookup = `EAD ID` + `Component ID`
- location format is strict (`SHELF x.x.X.x`)
- spreadsheet values are already “authorized”
- test-instance URIs are **not reused**
- location URIs **are reusable** (via cache)

---

## Safety Features

- fresh GET before each write
- only append missing refs
- location writes verified after POST
- bad locations reported, not guessed

---

## Outputs

- `*_enriched.xlsx` — updated spreadsheet  
- `*_top_containers.csv` — TC + AO results  
- `*_locations.csv` — location results  
- `*_weird_locations.xlsx` — bad/unmatched locations  
- `*_subjects_agents.csv` — subject/agent results  

---

## How to Run

### 1. Dry run
```bash
python SubjectsAgentsTopContainersLocationsUpdate.py input.xlsx --dry-run --report-prefix prod_dry_run
```

### 2. Review
Focus on:
- weird locations
- failed lookups

### 3. Production run
```bash
python SubjectsAgentsTopContainersLocationsUpdate.py input.xlsx --report-prefix prod_run
```

---

## Useful Flags

Skip steps:
```bash
--skip-top-containers
--skip-locations
--skip-subjects-agents
```

Disable caches:
```bash
--no-persistent-caches
```

Custom location cache:
```bash
--location-cache-path cache_location_lookup.json
```

---

## Reuse

Good for:
- spreadsheet-driven migrations
- bulk cleanup / remediation
- projects where spreadsheet values are authoritative
- environments with stable location records

Needs modification if:
- container types vary
- location format differs
- agent types ≠ corporate
- external authority reconciliation is required
