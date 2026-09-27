---
name: appsheet-build
description: Build an AppSheet app from a plain-language description. Designs the schema, creates the backing Google Sheet, walks the user through the one-click "Create app" step, then loads data and runs actions and bots through the AppSheet MCP. Use when the user describes an app they want in AppSheet, or asks to add tables or data to an AppSheet app.
---

# AppSheet: describe → build

The `appsheet` MCP server (`appsheet-mcp-server`) works **only on apps that already exist**. It can find, add,
update and delete rows, list and describe tables, run actions and trigger bots. It cannot create apps, tables,
columns or views, and AppSheet has no public API that can. So the build is split up:

| Step | Who | How |
|---|---|---|
| 1. Schema design | Claude | from the user's description |
| 2. Backing data source | Claude | Google Sheet created through the Google Drive connector |
| 3. Create the app | User | one click in AppSheet |
| 4. API access | User | enable API, store keys as env vars |
| 5. Data, actions, bots | Claude | `appsheet` MCP tools |

## 1. Design the schema

Turn the description into a spec and show it to the user as a compact table before building:

- **Tables**: one per entity (e.g. `Customers`, `Orders`, `Order Items`).
- **Columns**: for each, give a name and an AppSheet type (`Text`, `LongText`, `Number`, `Decimal`, `Price`, `Date`,
  `DateTime`, `Time`, `Yes/No`, `Enum`, `EnumList`, `Ref`, `Email`, `Phone`, `Url`, `Image`, `File`, `Address`, `LatLong`).
  Note Enum values and Ref targets.
- **Key**: first column of every table, `ID` (Text) filled with `UNIQUEID()`. Keep the sample IDs short (e.g. `c1a2b3c4`).
- **Relationships**: a child table holds a `Ref` column named after the parent (e.g. `Orders.Customer` → `Customers`).
  AppSheet then builds the reverse `Related …` list automatically.
- **Views, actions, bots**: suggest these. The user sets them up in the editor.

Ask only about things that change the schema (e.g. "can an order have several products?"). Pick sensible defaults for everything else.

## 2. Create the Google Sheet

- Load the `anthropic-skills:google-workspace` skill first, then use the Google Drive / Sheets tools
  (or the Sheets REST API on `sheets.googleapis.com`, which the proxy authenticates).
- Create one spreadsheet named after the app. Use **one tab per table**, with the tab name = table name.
- Row 1 holds the exact column headers. **Leave rows 2–4 as realistic sample rows** that match the types
  (real-looking dates, numbers, enum values, and valid Ref IDs pointing at rows in the parent tab). AppSheet infers
  column types from these rows.
- No merged cells, formulas in data rows, blank header cells or extra header rows.
- Give the user the Sheet link.

## 3. User creates the app (one click)

Tell the user:
1. Open the Sheet → **Extensions → AppSheet → Create an app**
   (or appsheet.com → **Create → App → Start with existing data → Google Sheets** and pick the Sheet).
2. Then in the editor, open **Data** → each table → **Columns**, and apply this checklist
   (generate it from the schema): column types AppSheet guessed wrong, Enum values, Ref targets,
   `ID` initial value `UNIQUEID()`, the key and label columns.
3. Add any extra tabs later with **Data → Add table** (the Sheet updates automatically when Claude adds a tab).

## 4. API access (first time only)

1. In the app editor: **Settings → Integrations → IN: from cloud services to your app** → enable, then **Create Application Access Key**.
2. Copy the **App ID** and the **Access Key** (starts with `V2-`).
3. Store them as **environment variables** in the Claude Code environment settings: `APPSHEET_APP_ID`, `APPSHEET_API_KEY`
   (plus `APPSHEET_REGION=eu` or `apac` if the account isn't global). **Never ask the user to paste the key into chat.**
4. The environment's network access must allow `www.appsheet.com` (or `eu.appsheet.com` / `asia-southeast.appsheet.com`).
5. Start a new session so the MCP server picks up the variables.

For several apps, point `APPSHEET_CONFIG_PATH` at a JSON file (never committed) shaped like
`{"apps": {"crm": {"appId": "...", "apiKey": "V2-...", "region": "global", "tables": ["Customers"]}}}`,
then pass the app name to the tools.

## 5. Work through the MCP

- Verify: `appsheet_get_app_info`, `appsheet_list_tables`, `appsheet_describe_table`.
- Load data with `appsheet_add_rows`. Batch rows and add parent tables before child tables so Refs resolve.
- Query with `appsheet_find_rows` (AppSheet filter expressions such as `Filter(Orders, [Status] = "Open")`).
- Use `appsheet_update_rows` / `appsheet_delete_rows` by key. Confirm before bulk deletes.
- Use `appsheet_run_action` for custom actions and `appsheet_run_workflow` for bots.

If a tool returns a network error (`403`, `CONNECT tunnel failed`), the environment is blocking the AppSheet host.
Tell the user to allow it (step 4). If it says "No AppSheet configuration found", the env vars aren't set.

## Changing the schema later

Add columns and tabs in the Google Sheet (Claude can do this). Then the user clicks **Data → table → Regenerate
structure** in AppSheet. The MCP cannot change the structure itself.
