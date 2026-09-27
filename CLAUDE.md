# appsheet-mcp-berryai

Workspace for building Google AppSheet apps from plain-language descriptions.

- The AppSheet MCP server is configured in `.mcp.json` (`appsheet-mcp-server`, npm). It does row CRUD, actions and
  bots on **existing** apps only. It cannot create apps, tables or views.
- To build a new app from a description, follow `.claude/skills/appsheet-build/SKILL.md`: design the schema, create
  the Google Sheet, the user clicks "Create app", then use the MCP for data.
- Credentials come from env vars `APPSHEET_APP_ID` / `APPSHEET_API_KEY` (optionally `APPSHEET_REGION`,
  `APPSHEET_CONFIG_PATH`). Never commit keys or ask for them in chat.
- Network access must allow `www.appsheet.com` (global region).
