# BerryBoard Config → HubSpot Stores migration

Source: `BerryBoard Config` › `Berry AI Stores Information` (rows 4+).
Target: the company HubSpot portal: custom objects **Stores** (`2-69802933`) and **Entities** (`2-69802926`), plus Companies and Contacts.
Property mapping: `BB Config-> HubSpot/MUI project` › `HubSpot Property Mapping` (mirrored in `FIELDS` in `audit.py`).

## Data model

```
Company (franchisee group, col G)  ──<  Entity (legal entity, col F)  ──<  Store (one per Berry Acronym, col C)
        └──────────────<  Contact (POC / escalation, cols N–Q)  >──────────────┘
```

- Store key: **Berry Acronym** (col C). `rest_id` = National Store Number (col H) without leading zeros when numeric (`0568` → `568`); `national_store_number` keeps the original.
- A Store Transfer is two rows with two acronyms → two Store records (old one has status Store Transfer).

## HubSpot-only Store properties (never synced with BBC)

These are kept in HubSpot only, as a record. Nothing here imports them from BBC, and no sync may write them back to
BBC (team decision, 29 Dec 2026):

| Property | Internal name |
|---|---|
| Drive-Thru Order Lane Type | `drive_thru_order_lane_type` |
| Drive-Thru Queue Lane Type | `drive_thru_queue_lane_type` |
| Drive-Thru Production Lane Type | `drive_thru_production_lane_type` |

`HUBSPOT_ONLY` in `import_stores.py` lists them; the importer refuses to write them.

## Matching (stop at first hit)

| Object | Order |
|---|---|
| Store | Berry Acronym → (HubSpot store without acronym) same store number + entity → create |
| Entity | exact normalized name (LLC/Inc./punctuation ignored) → ≥90 % similar = flag only → create |
| Company | existing Entity's company → exact company name → owner contact (name in parent label, e.g. "<prefix> - First Last") → company of an existing POC/escalation contact → email domain → loose name → AI web lookup (suggestion; only used when it lands on an existing company, and still flagged) → create |
| Contact | email → create; then associate to Store and Company |

Free-mail domains and franchisor domains (listed in the config file) are never used to match a company.
When col G is empty or a placeholder (the brand's corporate label), companies are matched per entity instead of per group.

## Steps

1. `fetch_hubspot.py` — read-only snapshot of Stores, Entities, Companies, Contacts (by source email), owner contacts.
2. `audit.py` — writes the review workbook: `Audit` (flag columns left, original data right), `Parent Company Mapping`,
   `HubSpot Cleanup`, `Flag Summary`. Uploaded as a new Google Sheet for the team.
3. Team fills the missing values listed in `Team Review` (in BerryBoard Config). Re-run 1–2 until TEAM = 0. Levels: TEAM = needs a value from the team, SKIP = not imported, INFO = handled automatically.
4. HubSpot cleanup (test records, duplicate companies), make `store_acronym` unique.
5. Pilot import (~50 rows), review, then full import in batches of 100 (upsert by acronym, idempotent).
   Every import run is logged so any change can be reverted or adjusted (see *Import log* below).
6. Post-import audit in HubSpot: stores without entity/company, entities with >1 company, new duplicate
   companies, contacts without company, source row count vs HubSpot count.

## Import log (required for every write to HubSpot)

Each run writes `logs/import_<run_id>.jsonl` (one line per HubSpot call) plus a summary CSV, and the logs are kept
(committed or uploaded to Drive) after the run. A line holds:

- `run_id`, `timestamp`, `source_row`, `berry_acronym`
- `object` (store / entity / company / contact / association), `record_id`, `action` (create / update / associate / skip / error)
- `before`: the properties as they were in HubSpot, read right before an update (empty for a create)
- `after`: the properties sent; for associations, the from/to ids and the association type
- `result`: HTTP status and error message, if any

Rules:
- Read `before` first, then write. A failed call is logged, and the run carries on with the next row.
- `revert.py <log>` undoes a run in reverse order: it archives the records the run created, puts the `before` values
  back on updated records, and removes the associations the run added. `--dry-run` only lists what it would do.
- Re-running an import is safe (upsert by acronym), and the new run gets its own log.

## Config file (customer data is NOT in this repo)

Everything customer-specific is in `migration_config.json`, kept in the company Google Drive folder
"HubSpot Migration Logs" (never committed): brand lists, the corporate placeholder, company overrides, row answers,
pending groups, the cleanup actions and the merge map (`merge_survivor`), contact re-association hints, sheet headers
and the HubSpot portal id. Download it and run with:

```bash
export MIGRATION_CONFIG=/path/to/migration_config.json
```

Run outputs (audit workbooks, snapshots, logs) also hold customer data: keep them in that Drive folder, not here.
`.gitignore` blocks the usual file names.

Nothing in this folder writes to HubSpot yet.
