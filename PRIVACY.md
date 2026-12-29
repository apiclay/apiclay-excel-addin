# Privacy Policy for ApiClay for Excel

Published by **ApiClay Team** (`https://apiclay.com`, `hello@apiclay.com`).

## Data Handled by This Office Add-in

- **Workbook Access (`ReadWriteDocument`):** Reads only the parameters you pass into `=APICLAY.*` custom functions or cells selected during manual Websets enrichment, and writes results back into your workbook.
- **Outbound Network Requests:** All API, catalog, Websets, account status, pricing, monitor, and MCP requests go solely to `https://api.apiclay.com/` over HTTPS. No third-party analytics or advertising scripts are loaded.

## Upstream API Forwarding

When you run `=APICLAY.CALL`, `=APICLAY.EXTRACT`, `=APICLAY.SEARCH`, `=APICLAY.DESCRIBE`, `=APICLAY.BALANCE`, `=APICLAY.CLIENTAPPS`, native `/v1/websets` bulk enrichment, or `/v1/monitors`, inputs are transmitted to `https://api.apiclay.com/`. For gateway route calls, Webset jobs, and webpage extraction, ApiClay forwards only the public parameters required to execute the request against the target API provider or public webpage.

## Credential Storage and Authentication

- Your personal ApiClay buyer API key is saved locally in `OfficeRuntime.storage` (never written into workbook cells). You can remove it anytime from the ApiClay taskpane or revoke it at [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys).
- If you enter your own proxy credentials in the taskpane, they are stored locally in `OfficeRuntime.storage`, never echoed back to the UI, used by ApiClay only for that extraction call (never saved to your ApiClay proxy list), and may remain encrypted in a background Webset record until that Webset is deleted.
- ApiClay for Excel authenticates using personal buyer API keys (`Authorization: Bearer <api_key>`). ApiClay's OAuth 2.1 sign-in flow serves supported MCP clients such as ChatGPT, Cursor, Claude, Claude Code, and VS Code rather than Excel Office Add-ins.
- In-memory TTL caching (default 5 minutes) reduces repeated credit spend during Excel recalculation and clears when you close the runtime or click Clear Cache.

## Full Policy and Contact

Read the full ApiClay Privacy Policy at [https://apiclay.com/privacy](https://apiclay.com/privacy). Contact [hello@apiclay.com](mailto:hello@apiclay.com) or [https://apiclay.com/contact](https://apiclay.com/contact) with privacy or support questions.
