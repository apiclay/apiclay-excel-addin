# ApiClay for Microsoft Excel: REST API Connector, JSON Import and Web Scraper

Import REST API data into Excel without VBA or Power Query code. Search for an API, fill its inputs from your cells, and put the answer in the workbook with a formula, a table or a bulk job. You can also scrape web pages into rows, and watch a price or another value for changes. The APIs come from [ApiClay](https://apiclay.com), and one API key works for all of them.

## Features

- **API connector:** search for an API, or paste a cURL command, and choose which values of the JSON answer you want.
- **Excel formulas:** call an API or read a web page from any cell with `=APICLAY.CALL()` and `=APICLAY.EXTRACT()`.
- **Bulk enrichment:** run one API for up to 10,000 rows. The job goes on when you close the panel, and you set the most credits it may use.
- **JSON to Excel table:** write a list from an API answer as an Excel table with a header.
- **Web scraper:** read links from a column as text, Markdown, links, structured data, or product details such as title, price and picture.
- **Price rules:** add a column with new prices, made with a normal Excel formula.
- **Monitors:** call an API on a schedule and send a webhook when its answer changes.
- **Client Apps:** create, pause and list the App IDs that your websites and phone apps use.

## Common uses

- Import JSON from a REST API into Excel
- Enrich a list of companies, products or places with API data
- Collect product prices from a list of links
- Get exchange rates, weather or news into a workbook
- Turn a cURL command into an Excel formula

## Install

The add-in needs a Microsoft 365 version of Excel with shared runtime support: Excel on the web, Windows or Mac.

1. Download [`manifest.xml`](manifest.xml).
2. Add it to Excel. In Excel on the web, open **Home > Add-ins > More Add-ins > My Add-ins > Manage My Add-ins > Upload My Add-in** and choose the file. For Windows and Mac, follow Microsoft's steps to [sideload an Office Add-in](https://learn.microsoft.com/office/dev/add-ins/testing/test-debug-office-add-ins).
3. Click **Open ApiClay** on the **Home** tab.
4. Copy an API key from [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys) and save it in the **Setup** tab.

To test it for free, type `=APICLAY.BALANCE()` in a cell.

## Formulas

| Formula | What it does | Cost |
|---|---|---|
| `=APICLAY.CALL(route, inputs, field)` | Calls an API and shows the answer, or one value of it | The price of the API |
| `=APICLAY.EXTRACT(url, format, render)` | Reads a web page | From 0.0001 credits, plus proxy data |
| `=APICLAY.SEARCH(query, limit)` | Searches for APIs | Free |
| `=APICLAY.DESCRIBE(vendor)` | Lists the routes and prices of an API | Free |
| `=APICLAY.BALANCE()` | Shows your credits | Free |
| `=APICLAY.CLIENTAPPS(app_id)` | Lists your Client Apps, or shows one | Free |

Inputs are written as JSON. The API in these examples is a placeholder:

```text
=APICLAY.CALL("weather/forecast", "{""city"":""London""}", "current.temp_c")
=APICLAY.CALL("users/profile/{id}", "{""id"":""42""}", "name")
=APICLAY.EXTRACT("https://example.com/guide", "markdown", "auto")
```

If a route has a part in braces, such as `{id}`, leave it as it is and give its value as an input. The panel writes these formulas for you. Some countries use `;` between the parts of a formula. The panel's formulas work there too.

## Costs

The add-in is free. API calls use the credits of your ApiClay account, and failed calls are refunded. Excel can calculate a formula again, for example when you open the workbook. The same call within 5 minutes is answered from a cache and costs nothing. For many rows, use a bulk job instead of formulas.

## Security

- Your API key and proxy password are saved in Office storage on your device. They are never written in the workbook, so people who get the file do not get your key.
- A workbook that you share keeps its `APICLAY` formulas. Each person needs the add-in and their own key.
- Requests with your data go only to `https://api.apiclay.com/`. The panel loads Microsoft's Office script and its own files from `apiclay.com`.

[PRIVACY.md](PRIVACY.md) lists the data that is sent. Please report security problems to [hello@apiclay.com](mailto:hello@apiclay.com), not in a public issue.

## Working on the add-in

There is no build step. The tests need Node 18 or newer and use no network:

```bash
node --test test/*.test.js
```

| File | What it holds |
|---|---|
| `manifest.xml` | What Excel needs to load the add-in |
| `src/functions/functions.js`, `functions.json` | Formulas and requests to ApiClay |
| `src/taskpane/cells.js` | Reading and writing cells, tables and jobs |
| `src/taskpane/product.js` | Reading product details from a page |
| `src/taskpane/api-picker.js` | The API search box |
| `src/taskpane/taskpane.html`, `taskpane.js`, `tools.js`, `style.css` | The panel |
| `test/fake-excel.js` | A small Excel for the tests |

Excel loads the files from `https://apiclay.com/static/excel-addin/v1/`. Browsers keep them for a day, so raise the `?v=` number in `taskpane.html` for every file that you change.

## Help

- Questions: [hello@apiclay.com](mailto:hello@apiclay.com) or [apiclay.com/contact](https://apiclay.com/contact)
- Bugs: [GitHub issues](https://github.com/apiclay/apiclay-excel-addin/issues)
- All APIs: [apiclay.com/discover](https://apiclay.com/discover)

## License

MIT, see [LICENSE](LICENSE).
