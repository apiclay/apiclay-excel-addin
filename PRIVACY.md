# Privacy Policy for ApiClay for Excel

Published by **ApiClay Team** (`https://apiclay.com`, `hello@apiclay.com`).

## Data Handled by This Office Add-in

- **Workbook Access (`ReadWriteDocument`):** Reads only the parameters you pass into `=APICLAY.*` custom functions, the header row (to show column names in the panel), and the rows and columns you choose in the panel. It writes results back into your workbook.
- **Job places in the workbook:** For the last 10 bulk jobs, the workbook keeps the job ID, sheet name, row and column numbers, the chosen fields, and a short fingerprint of the input cells. This lets the add-in write the results in the right rows later. It holds no key, password or cell content.
- **Outbound Network Requests:** All API, catalog, Websets, account status, pricing, monitor, and MCP requests go solely to `https://api.apiclay.com/` over HTTPS. No third-party analytics or advertising scripts are loaded.

## Upstream API Forwarding

When you run `=APICLAY.CALL`, `=APICLAY.EXTRACT`, `=APICLAY.SEARCH`, `=APICLAY.DESCRIBE`, `=APICLAY.BALANCE`, `=APICLAY.CLIENTAPPS`, native `/v1/websets` bulk enrichment, or `/v1/monitors`, or use the panel to call an API, read webpages, or create a monitor or Client App, inputs are transmitted to `https://api.apiclay.com/`. For gateway route calls, Webset jobs, and webpage extraction, ApiClay forwards only the public parameters required to execute the request against the target API provider or public webpage. A monitor also sends its results to the webhook address that you enter. Its signing secret is shown once and is not kept by the add-in.

## Credential Storage and Authentication

- Your personal ApiClay buyer API key is saved locally in `OfficeRuntime.storage` (never written into workbook cells). You can remove it anytime from the ApiClay taskpane or revoke it at [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys).
- If you enter your own proxy credentials in the taskpane, they are stored locally in `OfficeRuntime.storage`, never echoed back to the UI, used by ApiClay only for that extraction call (never saved to your ApiClay proxy list), and may remain encrypted in a background Webset record until that Webset is deleted.
- ApiClay for Excel authenticates using personal buyer API keys (`Authorization: Bearer <api_key>`). ApiClay's OAuth 2.1 sign-in flow serves supported MCP clients such as ChatGPT, Cursor, Claude, Claude Code, and VS Code rather than Excel Office Add-ins.
- Answers are cached for 5 minutes to reduce repeated credit spend during Excel recalculation. Answers of `APICLAY.CALL` and `APICLAY.EXTRACT` are also kept in `OfficeRuntime.storage` on your device, are not used after 5 minutes, and are removed when you click Clear Cache or change your key or proxy.

## Full Policy and Contact

Read the full ApiClay Privacy Policy at [https://apiclay.com/privacy](https://apiclay.com/privacy). Contact [hello@apiclay.com](mailto:hello@apiclay.com) or [https://apiclay.com/contact](https://apiclay.com/contact) with privacy or support questions.
