# appsheet-mcp-berryai

Describe an app in plain language and Claude Code builds it in Google AppSheet. It uses the
[AppSheet MCP server](https://github.com/IslomIlkhomov/appsheet-mcp-server) plus a build workflow
(`.claude/skills/appsheet-build`).

## How it works

AppSheet has no API for creating apps, so the build is split up:

1. **Claude** turns your description into a schema (tables, column types, keys, relationships).
2. **Claude** creates the backing Google Sheet in your Drive, with one tab per table and sample rows.
3. **You** open the Sheet → Extensions → AppSheet → **Create an app** (one click), then apply a short checklist Claude gives you.
4. **Claude** loads data and runs actions and bots through the MCP server.

## One-time setup (Claude Code on the web)

In the cloud environment settings (the environment menu in the session title bar → Edit):

1. **Network access**: allow `www.appsheet.com`. For EU or APAC accounts, allow `eu.appsheet.com` or
   `asia-southeast.appsheet.com` instead. `registry.npmjs.org` is already reachable.
2. **Environment variables**, added after your first app exists:
   - `APPSHEET_APP_ID`: the App ID from AppSheet → Settings → Integrations
   - `APPSHEET_API_KEY`: the Application Access Key (`V2-…`) from the same page, with "IN: from cloud services" enabled
   - `APPSHEET_REGION`: optional, `global` (default), `eu` or `apac`
3. Start a new session. The `appsheet` MCP server loads from `.mcp.json`.

For several apps, set `APPSHEET_CONFIG_PATH` to a JSON file with an `apps` map instead (see the skill). Never commit that file.

## Local use

```bash
export APPSHEET_APP_ID=... APPSHEET_API_KEY=V2-...
claude   # in this directory; approve the "appsheet" project MCP server
```
