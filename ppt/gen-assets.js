const sharp = require("sharp");
const fs = require("fs");
const path = require("path");

const outDir = path.join(__dirname, "assets");
fs.mkdirSync(outDir, { recursive: true });

const gradients = [
  {
    name: "bg-dark",
    x1: "0%", y1: "0%", x2: "100%", y2: "100%",
    stops: [
      { offset: "0%", color: "#0F2440" },
      { offset: "50%", color: "#1B3A5C" },
      { offset: "100%", color: "#2C5F7C" },
    ],
  },
  {
    name: "bg-ocean",
    x1: "0%", y1: "0%", x2: "0%", y2: "100%",
    stops: [
      { offset: "0%", color: "#0A1F33" },
      { offset: "40%", color: "#153A5C" },
      { offset: "100%", color: "#1F5A7A" },
    ],
  },
  {
    name: "bg-gold-dark",
    x1: "0%", y1: "0%", x2: "100%", y2: "100%",
    stops: [
      { offset: "0%", color: "#1B3A5C" },
      { offset: "100%", color: "#5C3D1A" },
    ],
  },
  {
    name: "bg-cream",
    x1: "0%", y1: "0%", x2: "0%", y2: "100%",
    stops: [
      { offset: "0%", color: "#FFFFFF" },
      { offset: "100%", color: "#F2EFE9" },
    ],
  },
];

async function generate() {
  for (const g of gradients) {
    const stopElements = g.stops
      .map(
        (s) =>
          `<stop offset="${s.offset}" stop-color="${s.color}"/>`
      )
      .join("\n      ");

    const svg = [
      `<svg xmlns="http://www.w3.org/2000/svg" width="1000" height="562">`,
      `  <defs>`,
      `    <linearGradient id="g" x1="${g.x1}" y1="${g.y1}" x2="${g.x2}" y2="${g.y2}">`,
      `      ${stopElements}`,
      `    </linearGradient>`,
      `  </defs>`,
      `  <rect width="1000" height="562" fill="url(#g)"/>`,
      `</svg>`,
    ].join("\n");

    const buf = await sharp(Buffer.from(svg)).png().toBuffer();
    const outPath = path.join(outDir, g.name + ".png");
    fs.writeFileSync(outPath, buf);
    console.log("✓ " + g.name + ".png (" + buf.length + " bytes)");
  }

  // 生成一个纹理遮罩图（半透明网格，用于叠加在渐变背景上增加质感）
  const textureSvg = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="200">`,
    `  <defs>`,
    `    <pattern id="dots" x="0" y="0" width="4" height="4" patternUnits="userSpaceOnUse">`,
    `      <circle cx="2" cy="2" r="0.5" fill="#FFFFFF" opacity="0.06"/>`,
    `    </pattern>`,
    `  </defs>`,
    `  <rect width="200" height="200" fill="url(#dots)"/>`,
    `</svg>`,
  ].join("\n");
  const texBuf = await sharp(Buffer.from(textureSvg)).png().toBuffer();
  fs.writeFileSync(path.join(outDir, "texture-dots.png"), texBuf);
  console.log("✓ texture-dots.png");

  console.log("\n全部素材生成完毕!");
}

generate().catch((e) => {
  console.error("生成失败:", e.message);
  process.exit(1);
});
