# ApiClay for Microsoft Excel

Call 1,500+ REST APIs, extract live webpages, run native Websets bulk enrichment, check balances, and manage monitors or Client Apps directly inside Excel.

## Features

ApiClay for Excel ships a Shared Runtime Office Add-in (`CustomFunctionsRuntime 1.1` + `SharedRuntime 1.1`) for Excel on Windows, macOS, and the web.

- **Custom Functions (`APICLAY` namespace):**
  - `=APICLAY.CALL(route, paramsJson, fieldPath)` calls `GET /v1/api/<vendor>/<path>` with local TTL caching.
  - `=APICLAY.EXTRACT(url, format, renderMode)` extracts public webpages via `GET /v1/api/apiclay/extract`.
  - `=APICLAY.SEARCH(query, limit)` searches the ApiClay catalog for free via `GET /v1/catalog/search`.
  - `=APICLAY.DESCRIBE(vendor)` lists a vendor's routes, HTTP methods, route names, and per-call pricing via `GET /v1/catalog/<vendor>`.
  - `=APICLAY.BALANCE()` returns your live credit balance via `GET /v1/account/status`.
  - `=APICLAY.CLIENTAPPS(appId)` lists your Client Apps or inspects one `app_...` ID via `POST /v1/mcp`.
- **Native Server-Side Websets Bulk Enrichment (`/v1/websets`):** Enrich selected columns of up to 10,000 rows via `POST /v1/websets`, monitor progress via `GET /v1/websets/<id>`, write results back via `GET /v1/websets/<id>/rows`, export CSV via `/export.csv`, and pause, resume, or cancel jobs.
- **Live Account Status, Pricing & Scheduled Monitors:** Displays live account balance (`GET /v1/account/status`), live proxy/browser fees (`GET /v1/pricing/catalog`), and Scheduled Monitor controls (`/v1/monitors`).

## Hosting and Setup

- Serve the static files from `https://apiclay.com/static/excel-addin/` (or `https://apiclay.com/plugins/excel/` with matching URLs in `manifest.xml`). Hosting on `https://apiclay.com` avoids cross-origin restrictions on `/v1/mcp`, while all `/v1/catalog/*`, `/v1/websets/*`, `/v1/account/status`, `/v1/pricing/catalog`, `/v1/monitors/*`, and `/v1/api/*` REST endpoints accept any browser origin.
- Create a buyer API key at [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys) and save it in the ApiClay taskpane (`OfficeRuntime.storage`, never in workbook cells).

## Testing Locally

```bash
node --test test/functions.test.js
```

## Publisher and Support

- **Author:** ApiClay Team (`https://apiclay.com`)
- **Support:** [hello@apiclay.com](mailto:hello@apiclay.com) | [https://apiclay.com/contact](https://apiclay.com/contact)
- **Privacy Policy:** [PRIVACY.md](PRIVACY.md) | [https://apiclay.com/privacy](https://apiclay.com/privacy)
- **License:** [LICENSE](LICENSE) (MIT)
