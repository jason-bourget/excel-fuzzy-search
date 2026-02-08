# Excel Fuzzy Search Add-in

An Excel task pane add-in that finds cells using **fuzzy** and **phonetic** search. Type "Oprating Icom" to find "Operating Income", or search for a contact name with typos or phonetic spelling—the add-in returns a list of possible matches and lets you jump to each one.

## Features

- **Fuzzy matching** – Handles typos and partial words (e.g. "Oprating Icom" → "Operating Income")
- **Phonetic matching** – Finds names that sound alike (e.g. "Smith" / "Schmit") using Soundex
- **Scope** – Search the current sheet only or the entire workbook
- **Navigate** – Click a result to select that cell in Excel

## Prerequisites

- **Node.js** (LTS) – [nodejs.org](https://nodejs.org)
- **Excel** with a Microsoft 365 subscription (or Office on the web)
- **Windows** (for local sideloading with `npm start`)

## Setup

1. **Install dependencies**

   ```bash
   npm install
   ```

2. **Generate icons** (optional; 1×1 placeholder PNGs are already in `assets/`)

   ```bash
   node scripts/generate-icons.js
   ```

3. **Build**

   ```bash
   npm run build
   ```

## Run the add-in

### Option A: Excel desktop (Windows)

From the project root:

```bash
npm start
```

This starts the dev server (HTTPS on port 3000), installs the dev certificate if needed, and opens Excel with the add-in sideloaded. If prompted, allow the Edge WebView loopback exemption.

### Option B: Dev server only

```bash
npm run dev-server
```

Then in Excel: **Insert → Get Add-ins → Upload My Add-in** and select the project’s `manifest.xml`. Set the source URL to `https://localhost:3000/taskpane.html` if required.

### Option C: Excel on the web

1. Run `npm run dev-server`.
2. Open a workbook in [Office on the web](https://www.office.com).
3. **Insert → Office Add-ins → Upload My Add-in** and choose `manifest.xml` from this project.

## Usage

1. Open the **Fuzzy Search** task pane from the **Home** tab (Fuzzy Search button).
2. Type your search term (e.g. a misspelled label or a name).
3. Choose **Current sheet** or **Entire workbook**.
4. Click **Search** (or press Enter).
5. Click a result to go to that cell in Excel.

## Project structure

- `manifest.xml` – Excel add-in manifest
- `src/taskpane/` – Task pane HTML, CSS, and TypeScript
- `src/fuzzySearch.ts` – Fuzzy + phonetic search logic (fuzzball + soundex-code)
- `assets/` – Add-in icons
- `dist/` – Build output (after `npm run build`)

## Tech stack

- **Office.js** (Excel JavaScript API) – Read used ranges, select cells
- **fuzzball** – Token-set ratio and fuzzy scoring
- **soundex-code** – Phonetic boost for names
- **TypeScript**, **Webpack** – Build and bundle

## Stop the add-in

```bash
npm stop
```

This stops the dev server and uninstalls the sideloaded add-in.
