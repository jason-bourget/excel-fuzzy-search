/**
 * Sideload the manifest into Excel desktop on Windows.
 * Creates a network share catalog entry pointing to the dist folder,
 * then opens Excel with a temp workbook.
 */
const { execSync } = require("child_process");
const path = require("path");
const fs = require("fs");

const manifestSrc = path.resolve(__dirname, "..", "manifest.xml");
const distDir = path.resolve(__dirname, "..", "dist");
const manifestDest = path.join(distDir, "manifest.xml");

// Ensure dist and manifest exist
if (!fs.existsSync(distDir)) {
  fs.mkdirSync(distDir, { recursive: true });
}
fs.copyFileSync(manifestSrc, manifestDest);

// Create a share catalog folder (use dist folder)
const shareFolder = distDir.replace(/\\/g, "\\\\");

// Register the shared folder in the Windows registry for Excel trusted catalogs
const regPath = "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs";

// Generate a stable catalog ID from the folder path
const catalogId = "FuzzySearchDevCatalog";
const catalogRegPath = `${regPath}\\${catalogId}`;

try {
  // Create the catalog registry key
  execSync(`reg add "${catalogRegPath}" /v Url /t REG_SZ /d "${distDir}" /f`, { stdio: "pipe" });
  execSync(`reg add "${catalogRegPath}" /v Flags /t REG_DWORD /d 1 /f`, { stdio: "pipe" });
  console.log(`Registered shared folder catalog: ${distDir}`);
  console.log("");
  console.log("IMPORTANT: You may need to restart Excel for the catalog to take effect.");
  console.log("");
  console.log("To load the add-in in Excel:");
  console.log("  1. Open Excel");
  console.log(`  2. Go to Insert > Get Add-ins (or My Add-ins)`);
  console.log("  3. Click 'SHARED FOLDER' tab at the top");
  console.log("  4. You should see 'Fuzzy Search' - click Add");
  console.log("");
  console.log("Make sure the dev server is running (npm run start:dev)!");
} catch (err) {
  console.error("Registry approach failed:", err.message);
  console.log("");
  console.log("MANUAL SIDELOAD: You can sideload manually instead:");
  console.log("  1. Open Excel");
  console.log("  2. Go to Insert > Get Add-ins > Upload My Add-in");
  console.log(`  3. Browse to: ${manifestSrc}`);
  console.log("  4. Click Upload");
}
