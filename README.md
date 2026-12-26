# Excel Companion

An AI chat companion that lives inside Excel as a task-pane add-in. Describe what
you want ("trim column A and drop duplicates", "chart sales by month") and it acts
on the workbook for you.

- **Form:** Office JS add-in (task pane) — works in Excel on the web and Excel desktop (2016+)
- **Brain:** any OpenAI-compatible endpoint or Anthropic, configurable at runtime (Settings gear)
- **No build step:** plain HTML/CSS/JS, served from any HTTPS location

## Layout

```
manifest.xml        add-in manifest (__BASE_URL__ is filled by deploy.ps1)
commands.html       function file for ribbon commands
commands/js/…       ribbon handlers
taskpane/
  index.html        chat UI
  styles.css
  js/settings.js    provider + API key settings (localStorage)
  js/ai-client.js   Anthropic / OpenAI-compatible client with tool calls
  js/context.js     workbook context sent to the model each turn
  js/tools.js       core tools (read/write/format/sort/dedupe/transform/sheets)
  js/tools-extras.js CSV import/export, tables, charts
  js/chat.js        chat loop + rendering
assets/             icons (regenerate with assets/make-icons.ps1)
deploy.ps1          copy to host folder + bake base URL into manifest
```

## Deploy

1. Put the folder somewhere served over HTTPS (e.g. your OneDrive):
   ```powershell
   .\deploy.ps1 -Target "$env:USERPROFILE\OneDrive\excel-companion" `
     -BaseUrl "https://<your-tenant>.sharepoint.com/personal/<you>/Documents/excel-companion"
   ```
   The base URL must serve the raw files (SharePoint/OneDrive direct links,
   GitHub Pages, or any static host). Later runs remember both values.

2. Load it in Excel:
   - **Excel on the web:** Insert → Add-ins → upload `manifest.xml` from the deployed folder
     (or add via your Microsoft 365 admin catalog for org-wide install).
   - **Excel desktop:** Home → Add-ins, or trust-center sideload of the manifest.

3. First run: open Settings (gear) and set provider, model, and API key.

## Tools available to the AI

| Tool | Purpose |
|---|---|
| readRange | Read values as TSV text |
| writeValues / writeFormula | Write data / formulas |
| formatRange | Bold, colors, number formats, autofit |
| clearRange | Clear contents/formats |
| sortRange | Sort rows by a column |
| removeDuplicates | Dedupe rows by key columns |
| transformRange | trim / collapseSpaces / upper / lower / proper |
| addSheet / renameSheet / deleteSheet | Sheet management |
| exportCsv / importCsv | CSV in and out |
| createTable / createChart | Tables and charts (bar, column, line, pie, area, scatter, doughnut, stacked) |

## Roadmap

- Pivot tables, conditional formatting rules
- Saved mini-macros ("run this again")
- Multi-workbook / cross-file automation
