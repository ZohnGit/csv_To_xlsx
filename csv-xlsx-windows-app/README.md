# CSV to XLSX Converter

Windows desktop app for converting CSV files into XLSX files while keeping the original row and column layout as text.

## Features

- Convert one CSV file into one XLSX file
- Select multiple CSV files and merge them into one XLSX workbook
- Each CSV becomes its own worksheet when merging
- Auto-detect common delimiters such as `;`, `,`, and tab
- Auto-handle common encodings such as UTF-8 BOM, UTF-8, UTF-16LE, and Latin-1
- Keep original displayed values as text to avoid accidental data changes

## Install

```bash
npm install
```

## Run locally

```bash
npm start
```

## Build Windows installer

```bash
npm run dist
```

The generated installer will be written to `release/`.

## Build on GitHub

1. Push this folder to a GitHub repository.
2. Open `Actions` in GitHub.
3. Run the `Build Windows App` workflow manually, or push a tag like `v1.0.0`.
4. Download the installer from the workflow artifacts.

The workflow file is stored at `.github/workflows/build-windows.yml`.

## How it works

- If you select one CSV file, the app exports one XLSX file.
- If you select multiple CSV files, the app exports one XLSX workbook with multiple worksheets.
- Worksheet names are based on file names and automatically deduplicated.

## Notes

- The app keeps CSV cell values as text by default so order IDs, dates, decimals, and mixed-format strings do not get silently changed by Excel.
- CSV files do not contain rich styles, so the app preserves structure and displayed content rather than trying to invent formatting from missing metadata.
