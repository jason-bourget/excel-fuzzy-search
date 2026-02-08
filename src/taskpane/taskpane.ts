/**
 * Excel Fuzzy Search task pane.
 * Reads cells from sheet or workbook, runs fuzzy + phonetic search, and lets user navigate to matches.
 */
/// <reference types="office-js" />
import "./taskpane.css";
import { search, SearchMatch } from "../fuzzySearch";

/* global Excel, Office */

interface CellEntry {
  text: string;
  sheetName: string;
  address: string;
  row: number;
  column: number;
}

function onOfficeReady(): void {
  document.getElementById("search-btn")?.addEventListener("click", runSearch);
  document.getElementById("search-input")?.addEventListener("keydown", (e) => {
    if (e.key === "Enter") runSearch();
  });
}

function getScope(): "sheet" | "workbook" {
  const sheet = document.querySelector<HTMLInputElement>("#scope-sheet");
  return sheet?.checked ? "sheet" : "workbook";
}

async function collectCells(): Promise<CellEntry[]> {
  const scope = getScope();
  const entries: CellEntry[] = [];

  await Excel.run(async (context) => {
    if (scope === "sheet") {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      sheet.load("name");
      const used = sheet.getUsedRangeOrNullObject();
      used.load("values, address, rowIndex, columnIndex");
      await context.sync();

      const name = sheet.name;
      if (!used.isNullObject) {
        const values = used.values as (string | number)[][];
        const rowStart = used.rowIndex;   // 0-based
        const colStart = used.columnIndex; // 0-based
        for (let r = 0; r < values.length; r++) {
          const row = values[r];
          if (!row) continue;
          for (let c = 0; c < row.length; c++) {
            const val = row[c];
            if (val === null || val === undefined) continue;
            const text = String(val).trim();
            if (!text) continue;
            // Convert 0-based indices to 1-based for Excel addresses
            const rowNum = rowStart + r + 1;
            const colNum = colStart + c + 1;
            const colLetter = columnToLetter(colNum);
            entries.push({
              text,
              sheetName: name,
              address: `${colLetter}${rowNum}`,
              row: rowNum,
              column: colNum,
            });
          }
        }
      }
    } else {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      for (const sheet of sheets.items) {
        const used = sheet.getUsedRangeOrNullObject();
        used.load("values, address, rowIndex, columnIndex");
        await context.sync();
        const name = sheet.name;
        if (!used.isNullObject) {
          const values = used.values as (string | number)[][];
          const rowStart = used.rowIndex;   // 0-based
          const colStart = used.columnIndex; // 0-based
          for (let r = 0; r < values.length; r++) {
            const row = values[r];
            if (!row) continue;
            for (let c = 0; c < row.length; c++) {
              const val = row[c];
              if (val === null || val === undefined) continue;
              const text = String(val).trim();
              if (!text) continue;
              const rowNum = rowStart + r + 1;
              const colNum = colStart + c + 1;
              const colLetter = columnToLetter(colNum);
              entries.push({
                text,
                sheetName: name,
                address: `${colLetter}${rowNum}`,
                row: rowNum,
                column: colNum,
              });
            }
          }
        }
      }
    }
  });

  return entries;
}

function columnToLetter(col: number): string {
  let letter = "";
  while (col > 0) {
    const mod = (col - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}

async function runSearch(): Promise<void> {
  const input = document.getElementById("search-input") as HTMLInputElement;
  const query = (input?.value ?? "").trim();
  const listEl = document.getElementById("results-list");
  const countEl = document.getElementById("results-count");
  const emptyEl = document.getElementById("results-empty");
  const loadingEl = document.getElementById("results-loading");

  if (!listEl || !countEl || !emptyEl || !loadingEl) return;

  listEl.innerHTML = "";
  emptyEl.classList.add("hidden");
  listEl.classList.add("hidden");
  loadingEl.classList.remove("hidden");
  countEl.textContent = "Searching...";

  if (!query) {
    loadingEl.classList.add("hidden");
    emptyEl.classList.remove("hidden");
    countEl.textContent = "No results";
    return;
  }

  try {
    const cells = await collectCells();
    loadingEl.classList.add("hidden");

    const matches = search(query, cells, { usePhonetic: true, limit: 50 });

    if (matches.length === 0) {
      countEl.textContent = "No results";
      emptyEl.classList.remove("hidden");
      emptyEl.querySelector("p")!.textContent = `No matches for "${query}". Try a different spelling or term.`;
      return;
    }

    emptyEl.classList.add("hidden");
    listEl.classList.remove("hidden");
    countEl.textContent =
      matches.length === 1 ? "1 result" : `${matches.length} results`;

    for (const m of matches) {
      const li = document.createElement("li");
      li.className = "result-item";
      li.innerHTML = `
        <span class="result-text" title="${escapeHtml(m.text)}">${escapeHtml(m.text)}</span>
        <span class="result-meta">${escapeHtml(m.sheetName)}!${m.address}</span>
        <span class="result-score">${m.score}%</span>
      `;
      li.addEventListener("click", () => goToMatch(m));
      listEl.appendChild(li);
    }
  } catch (err) {
    loadingEl.classList.add("hidden");
    countEl.textContent = "Error";
    emptyEl.classList.remove("hidden");
    emptyEl.querySelector("p")!.textContent =
      err instanceof Error ? err.message : "Search failed. Try again.";
  }
}

function escapeHtml(s: string): string {
  const div = document.createElement("div");
  div.textContent = s;
  return div.innerHTML;
}

async function goToMatch(match: SearchMatch): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(match.sheetName);
      const range = sheet.getRange(match.address);
      range.select();
      await context.sync();
    });
  } catch (err) {
    console.error("Go to match failed:", err);
  }
}

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    onOfficeReady();
  }
});
