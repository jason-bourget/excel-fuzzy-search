const fs = require("fs");
const path = require("path");
const png = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  "base64"
);
const assets = path.join(__dirname, "..", "assets");
if (!fs.existsSync(assets)) fs.mkdirSync(assets, { recursive: true });
["16", "32", "64", "80"].forEach((s) =>
  fs.writeFileSync(path.join(assets, `icon-${s}.png`), png)
);
console.log("Icons generated.");
