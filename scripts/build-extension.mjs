import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { build } from "esbuild";

// Pure Node PNG generator for crisp rounded-square indigo icons with white checkmark
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, "ascii");
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function distToSegment(px, py, x1, y1, x2, y2) {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const lenSq = dx * dx + dy * dy;
  let t = lenSq === 0 ? 0 : ((px - x1) * dx + (py - y1) * dy) / lenSq;
  t = Math.max(0, Math.min(1, t));
  const nx = x1 + t * dx;
  const ny = y1 + t * dy;
  return Math.hypot(px - nx, py - ny);
}

function generateIconPng(size) {
  const raw = Buffer.alloc((size * 4 + 1) * size);
  const r = size * 0.22;
  const stroke = Math.max(1.3, size * 0.11);

  for (let y = 0; y < size; y++) {
    const rowStart = y * (size * 4 + 1);
    raw[rowStart] = 0; // filter none
    for (let x = 0; x < size; x++) {
      const idx = rowStart + 1 + x * 4;
      const cx = x + 0.5;
      const cy = y + 0.5;

      // Rounded rect SDF
      const qx = Math.abs(cx - size / 2) - (size / 2 - r - 0.5);
      const qy = Math.abs(cy - size / 2) - (size / 2 - r - 0.5);
      const outsideDist =
        Math.hypot(Math.max(qx, 0), Math.max(qy, 0)) +
        Math.min(Math.max(qx, qy), 0) -
        r;

      if (outsideDist > 0.6) {
        raw[idx] = 0;
        raw[idx + 1] = 0;
        raw[idx + 2] = 0;
        raw[idx + 3] = 0;
        continue;
      }

      const alpha =
        outsideDist <= -0.5
          ? 255
          : Math.max(0, Math.min(255, Math.round((0.6 - outsideDist) * 230)));

      // Indigo gradient background (#4F46E5 -> #3730A3)
      const grad = (x + y) / (2 * size);
      let R = Math.round(79 * (1 - grad) + 55 * grad);
      let G = Math.round(70 * (1 - grad) + 48 * grad);
      let B = Math.round(229 * (1 - grad) + 163 * grad);

      // White checkmark (2 segments)
      const d1 = distToSegment(
        cx,
        cy,
        size * 0.26,
        size * 0.53,
        size * 0.43,
        size * 0.70
      );
      const d2 = distToSegment(
        cx,
        cy,
        size * 0.43,
        size * 0.70,
        size * 0.75,
        size * 0.34
      );
      const checkDist = Math.min(d1, d2);

      if (checkDist < stroke) {
        const blend = Math.max(0, Math.min(1, stroke - checkDist + 0.4));
        R = Math.round(R * (1 - blend) + 255 * blend);
        G = Math.round(G * (1 - blend) + 255 * blend);
        B = Math.round(B * (1 - blend) + 255 * blend);
      }

      raw[idx] = R;
      raw[idx + 1] = G;
      raw[idx + 2] = B;
      raw[idx + 3] = alpha;
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const compressed = zlib.deflateSync(raw, { level: 9 });
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

  return Buffer.concat([
    sig,
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", compressed),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

async function main() {
  const root = process.cwd();
  const iconsDir = path.join(root, "chrome-extension", "icons");
  fs.mkdirSync(iconsDir, { recursive: true });

  for (const size of [16, 32, 48, 128]) {
    const png = generateIconPng(size);
    fs.writeFileSync(path.join(iconsDir, `icon${size}.png`), png);
  }
  console.log("Generated extension icons (16, 32, 48, 128px).");

  const outFile = path.join(
    root,
    "chrome-extension",
    "sidepanel",
    "sidepanel.bundle.js"
  );
  await build({
    entryPoints: [path.join(root, "src", "extension", "sidepanel.ts")],
    bundle: true,
    minify: true,
    format: "iife",
    target: ["chrome116"],
    outfile: outFile,
    sourcemap: false,
  });

  const stat = fs.statSync(outFile);
  console.log(
    `Bundled chrome-extension/sidepanel/sidepanel.bundle.js (${Math.round(stat.size / 1024)} KB).`
  );

  // Copy latest Code.gs into extension so users can 1-click copy from Connect tab
  const codeGsSrc = path.join(root, "apps-script", "Code.gs");
  const codeGsDest = path.join(
    root,
    "chrome-extension",
    "sidepanel",
    "Code.gs.txt"
  );
  fs.copyFileSync(codeGsSrc, codeGsDest);
  console.log("Synced chrome-extension/sidepanel/Code.gs.txt.");
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
