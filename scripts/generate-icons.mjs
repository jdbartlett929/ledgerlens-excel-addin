import fs from "node:fs/promises";
import { fileURLToPath } from "node:url";
import sharp from "sharp";

const source = await fs.readFile(new URL("../public/ledgerlens-icon.svg", import.meta.url));

await Promise.all(
  [16, 32, 80, 128].map((size) =>
    sharp(source)
      .resize(size, size)
      .png()
      .toFile(fileURLToPath(new URL(`../public/icon-${size}.png`, import.meta.url))),
  ),
);

console.log("LedgerLens icons generated.");
